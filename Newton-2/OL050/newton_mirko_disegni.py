import fitz  # PyMuPDF
import re
import os
import glob

# ========= PARAMETRI DA ADATTARE =========

# PDF OL050 da cui leggere codici/fasi.
# Puoi usare direttamente OL050.pdf oppure il filtrato (es. quello con le barre/dati aggiunti).
OL050_DISTINTE_PDF = "OL050_selezionate_migliaio_data.pdf"

# Cartella dove tieni i disegni PDF dei codici (uno per codice).
# Esempio: C:\Newton\disegni
DISEGNI_DIR = r"C:\Newton\disegni"

# Cartella di output per i PDF aggregati di Mirko
OUTPUT_DIR = "Output_Mirko_Disegni"

# Fasi di Mirko
MIRKO_FASI = {1, 5, 13, 17}

# Righe dati della tabella in OL050 (stessa logica usata prima: riga che inizia con | numero | ...)
DATA_ROW_REGEX = re.compile(r"^\s*\|?\s*\d+\s*\|")

# Codice articolo: sequenza di 8–12 cifre (adatta se serve)
CODICE_REGEX = re.compile(r"\b(\d{8,12})\b")


# ========= FUNZIONI DI PARSING =========

def estrai_codice_e_fase_da_linea(line: str):
    """
    Dalla riga di tabella di OL050 estrae:
        - codice articolo (prima sequenza numerica 8–12 cifre)
        - fase (ultimo campo numerico "ragionevole" alla fine riga, < 100)

    Ritorna (codice:str, fase:int) oppure (None, None) se non riesce a parsare.
    """
    if not DATA_ROW_REGEX.match(line):
        return None, None

    # 1) codice: prima sequenza numerica 8–12 cifre
    codice_match = CODICE_REGEX.search(line)
    if not codice_match:
        return None, None
    codice = codice_match.group(1)

    # 2) fase: analizziamo le colonne separate da "|"
    parts = [p.strip() for p in line.split("|") if p.strip()]

    fase = None
    # cerco da destra verso sinistra il primo campo che è un intero < 100
    for p in reversed(parts):
        # spesso fase è un numeretto finale (1,5,13,17, ecc.)
        if p.isdigit():
            val = int(p)
            if 0 < val < 100:
                fase = val
                break

    if fase is None:
        return None, None

    return codice, fase


def costruisci_mappa_fase_codici(ol050_path: str):
    """
    Legge l'OL050 (distinte) e costruisce:
        { fase: set([codice1, codice2, ...]) }

    Considera solo le righe dati della prima tabella su ogni pagina
    (usando DATA_ROW_REGEX) e usa estrai_codice_e_fase_da_linea().
    """
    if not os.path.exists(ol050_path):
        print(f"⚠️ File OL050 '{ol050_path}' non trovato.")
        return {}

    doc = fitz.open(ol050_path)
    fase_to_codici = {}

    print(f"⏳ Analisi codici/fasi da '{ol050_path}'...")

    for page_index, page in enumerate(doc):
        text = page.get_text("text") or ""
        lines = text.splitlines()

        for line in lines:
            codice, fase = estrai_codice_e_fase_da_linea(line)
            if codice is None or fase is None:
                continue

            if fase not in fase_to_codici:
                fase_to_codici[fase] = set()
            fase_to_codici[fase].add(codice)

    doc.close()

    print("✅ Mappa fase → codici costruita.")
    for fase, codici in sorted(fase_to_codici.items()):
        print(f"  Fase {fase}: {len(codici)} codici")

    return fase_to_codici


# ========= FUNZIONI DI GESTIONE DISEGNI =========

def trova_pdf_disegno(codice: str) -> str | None:
    """
    Cerca nella cartella DISEGNI_DIR un PDF che contenga il codice nel nome.
    Esempio: *2496022502*.pdf

    Ritorna il percorso completo del primo match, oppure None se non trovato.
    """
    pattern = os.path.join(DISEGNI_DIR, f"*{codice}*.pdf")
    matches = glob.glob(pattern)
    return matches[0] if matches else None


def aggrega_disegni_per_fase(fase_to_codici: dict, fasi_target: set[int], output_dir: str):
    """
    Per ogni fase in fasi_target:
      - prende la lista di codici associati
      - per ciascun codice cerca il PDF disegno in DISEGNI_DIR
      - li aggrega in un unico PDF per fase: MIRKO_FASE_<fase>.pdf
    """
    os.makedirs(output_dir, exist_ok=True)

    for fase in sorted(fasi_target):
        codici = fase_to_codici.get(fase, set())
        if not codici:
            print(f"⚠️ Nessun codice trovato per fase {fase}, salto.")
            continue

        out_doc = fitz.open()
        aggiunti = 0

        print(f"\n⏳ Aggrego disegni per FASE {fase} ({len(codici)} codici trovati)...")

        for codice in sorted(codici):
            pdf_path = trova_pdf_disegno(codice)
            if not pdf_path:
                print(f"  ⚠️ Disegno non trovato per codice {codice} in '{DISEGNI_DIR}'")
                continue

            try:
                src = fitz.open(pdf_path)
                out_doc.insert_pdf(src)
                src.close()
                aggiunti += 1
                print(f"  ✓ Aggiunto disegno {os.path.basename(pdf_path)} (codice {codice})")
            except Exception as e:
                print(f"  ⚠️ Errore aprendo '{pdf_path}': {e}")

        if aggiunti == 0:
            print(f"⚠️ Nessun disegno aggregato per fase {fase}, non creo il PDF.")
            out_doc.close()
            continue

        out_path = os.path.join(output_dir, f"MIRKO_FASE_{fase}.pdf")
        out_doc.save(out_path)
        out_doc.close()
        print(f"✅ Creato PDF fase {fase}: {out_path}")


# ========= MAIN =========

def main():
    # 1) Mappa fase → codici dall'OL050
    fase_to_codici = costruisci_mappa_fase_codici(OL050_DISTINTE_PDF)

    if not fase_to_codici:
        print("❌ Nessun codice/fase trovato, controllo OL050 e parser.")
        return

    # 2) Aggrega solo le fasi di Mirko
    aggrega_disegni_per_fase(fase_to_codici, MIRKO_FASI, OUTPUT_DIR)


if __name__ == "__main__":
    main()
