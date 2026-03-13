import os
import re
from collections import defaultdict
from PyPDF2 import PdfReader, PdfMerger

# ---------------------------------------------------------
# CONFIG
# ---------------------------------------------------------

OL050_FILE = "OL050_selezionate_migliaio_data.pdf"
DISEGNI_DIR = "disegni"
OUT_DIR = "output_disegni"

os.makedirs(OUT_DIR, exist_ok=True)

# Fasi da ignorare completamente (non genero i PDF relativi)
FASI_DA_IGNORARE = {"2", "3", "33"}

# ---------------------------------------------------------
# LETTURA PDF → RIGHE TESTO
# ---------------------------------------------------------

def estrai_righe(pdf_path):
    righe = []
    reader = PdfReader(pdf_path)
    for page in reader.pages:
        text = page.extract_text() or ""
        for line in text.splitlines():
            line = line.strip()
            if line:
                righe.append(line)
    return righe


# ---------------------------------------------------------
# PARSING OL050 → mapping[barra][fase] = {codici}
# (usa buffer, come nel test che ha funzionato)
# ---------------------------------------------------------

def parse_ol050(pdf_path):
    righe = estrai_righe(pdf_path)

    mapping = defaultdict(lambda: defaultdict(set))

    # riga tabellare: | Seq.| Codice | Descrizione Articolo | ...
    re_riga = re.compile(r"^\|\s*\d+\s*\|\s*([^|]+)\|\s*([^|]+)\|")
    # fasi nella descrizione: (2-56), (3-17-5), ...
    re_fasi = re.compile(r"\(([\d\-]+)\)")
    # riga barra: "Data consegna barra 4000: ..."
    re_barra = re.compile(r"barra\s+(\d+)", re.IGNORECASE)

    buffer_righe = []   # lista di tuple (codice, [fasi])

    for r in righe:
        # 1) riga tabellare → accumulo nel buffer
        m = re_riga.match(r)
        if m:
            codice_raw = m.group(1)
            descrizione = m.group(2).strip()

            # pulizia codice: tengo solo lettere, numeri, - e _
            codice = "".join(ch for ch in codice_raw.strip()
                             if ch.isalnum() or ch in "-_")
            codice = codice.upper()

            m_fasi = re_fasi.search(descrizione)
            if m_fasi:
                raw_fasi = m_fasi.group(1)   # es. "2-56"
                lista_fasi = raw_fasi.split("-")
                buffer_righe.append((codice, lista_fasi))
            continue

        # 2) riga "Data consegna barra XXXX" → assegno la barra al buffer
        m_bar = re_barra.search(r)
        if m_bar:
            barra = m_bar.group(1)
            for codice, lista_fasi in buffer_righe:
                for f in lista_fasi:
                    mapping[barra][f].add(codice)
            buffer_righe = []   # reset per il blocco successivo
            continue

    return mapping


# ---------------------------------------------------------
# MATCH CODICE ↔ FILE DISEGNO
# ---------------------------------------------------------

def genera_varianti_codice(codice: str):
    """
    Genera varianti del codice per gestire differenze MINIME
    tipo 2496022502P01 <-> 2496022502IP01.
    """
    varianti = set()
    c = codice.upper()
    varianti.add(c)

    if "IP" in c:
        varianti.add(c.replace("IP", "P", 1))

    if "P" in c and "IP" not in c:
        varianti.add(c.replace("P", "IP", 1))

    return varianti


def normalize_name(s: str) -> str:
    """Normalizza stringhe per confronto: maiuscolo, solo alfanumerico."""
    return "".join(ch for ch in s.upper() if ch.isalnum())


def prepara_lista_file_disegni():
    if not os.path.isdir(DISEGNI_DIR):
        print(f"[ERROR] Cartella disegni NON trovata: {DISEGNI_DIR}")
        return []

    files = []
    for f in os.listdir(DISEGNI_DIR):
        if f.lower().endswith(".pdf"):
            base = os.path.splitext(f)[0]
            files.append((f, base.upper(), normalize_name(base)))
    return files


def trova_disegno(codice, files_index):
    """
    Cerca il PDF del disegno usando:
      1) match esatto nome file
      2) match normalizzato (senza spazi, -, _)
    """
    varianti = genera_varianti_codice(codice)
    varianti_upper = {v.upper() for v in varianti}
    varianti_norm = {normalize_name(v) for v in varianti}

    # 1) match esatto sul nome base (case-insensitive)
    for fname, base_upper, _ in files_index:
        if base_upper in varianti_upper:
            return os.path.join(DISEGNI_DIR, fname)

    # 2) match normalizzato
    for fname, _, base_norm in files_index:
        if base_norm in varianti_norm or any(vn in base_norm for vn in varianti_norm):
            return os.path.join(DISEGNI_DIR, fname)

    return None


# ---------------------------------------------------------
# AGGREGAZIONE PDF PER (BARRA, FASE)
# ---------------------------------------------------------

def crea_pdf_aggregati(mapping):
    files_index = prepara_lista_file_disegni()
    if not files_index:
        return

    for barra in sorted(mapping.keys(), key=lambda x: int(x)):
        fasi = mapping[barra]
        for fase in sorted(fasi.keys(), key=lambda x: int(x)):

            # SKIP FASI NON INTERESSANTI
            if fase in FASI_DA_IGNORARE:
                print(f"BAR {barra} - FASE {fase} SKIPPATA (non interessa)")
                continue

            codici = sorted(fasi[fase])

            print(f"BAR {barra} - FASE {fase} - {len(codici)} codici")

            merger = PdfMerger()
            almeno_uno = False

            for codice in codici:
                pdf_path = trova_disegno(codice, files_index)
                if not pdf_path:
                    print(f"  WARNING: disegno non trovato per {codice}")
                    continue
                try:
                    merger.append(pdf_path)
                    almeno_uno = True
                except Exception as e:
                    print(f"  ERROR: impossibile aggiungere {pdf_path}: {e}")

            if almeno_uno:
                out_name = f"barra{barra}_fase{fase}.pdf"
                out_path = os.path.join(OUT_DIR, out_name)
                try:
                    with open(out_path, "wb") as f_out:
                        merger.write(f_out)
                    print(f"  -> CREATO: {out_path}")
                except Exception as e:
                    print(f"  ERROR: impossibile salvare {out_path}: {e}")
            else:
                print(f"  -> NESSUN PDF valido per BAR {barra} - FASE {fase}")

            merger.close()

# ---------------------------------------------------------
# MAIN
# ---------------------------------------------------------

def main():
    if not os.path.isfile(OL050_FILE):
        print(f"[ERROR] File OL050 non trovato: {OL050_FILE}")
        return

    print(f"[INFO] Parsing OL050: {OL050_FILE}")
    mapping = parse_ol050(OL050_FILE)

    print(f"[INFO] Trovate {len(mapping)} barre:")
    for barra, fasi in mapping.items():
        print(f"  - BARRA {barra}: {len(fasi)} fasi")

    crea_pdf_aggregati(mapping)


if __name__ == "__main__":
    main()
