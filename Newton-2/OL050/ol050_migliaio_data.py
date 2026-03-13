import fitz  # PyMuPDF
import re
import os

# === FILE DI LAVORO ===
OL050_PDF  = "OL050.pdf"   # il tuo OL050
OL4G0_PDF  = "OL4G0.pdf"   # rinomina il file OL4G0 reale con questo nome oppure cambia qui
OUTPUT_PDF = "OL050_selezionate_migliaio_data.pdf"

# --- Regex varie ---
# Ordine di lavoro in OL050: es. "Ordine di lavoro Numero : 005004"
ORDINE_HEADER_REGEX = re.compile(
    r"ORDINE\s+DI\s+LAVORO[^\d]*([0-9]{4,6})",
    re.IGNORECASE
)

# Date in OL4G0 / OL050: gg/mm/aa oppure gg/mm/aaaa
DATE_REGEX = re.compile(r"\b\d{2}/\d{2}/\d{2}(?:\d{2})?\b")

# Barra in OL4G0:
# pattern tipo "25/31/000196-005000 510271 MAST FISSO"
# catturo l'ULTIMO blocco di 6 cifre dopo il trattino, es. "005000"
BARRA_REGEX = re.compile(r"\d{2}/\d{2}/\d{6}-\s*(\d{6})")

# --- Mappa fasi -> responsabile PREPARAZIONE ---
# 13 esclusa, 19 inserita
RESP = {
    1:  "MIRKO",    # Seghetto
    2:  "HELENIO",  # Fiamma
    3:  "HELENIO",  # HD
    4:  "DANILO",   # Foratura
    5:  "MIRKO",    # Piegatura
    17: "MIRKO",    # Smussatura
    19: "MIRKO",    # fase preparazione aggiunta
    21: "DANILO",   # Tornitura
    33: "HELENIO",  # Taglio HT
    56: "DANILO",   # Centrino
}

# Fasi di preparazione rilevanti (Mirko + altri centri preparazione)
FASI_PREPARAZIONE = set(RESP.keys())

# Fasi tra parentesi, es:
# "(2-17)", "(3-17-5)", "(33-4)", "(7,8)" ecc.
PARENTESI_REGEX = re.compile(r"\(([^)]*)\)")


def build_barra_to_data_map(ol4g0_path: str):
    """
    Legge OL4G0.pdf e costruisce:
        { barra (5000, 6000, ...) : data_consegna }
    """
    mapping = {}

    if not os.path.exists(ol4g0_path):
        print(f"⚠️ File '{ol4g0_path}' non trovato nella cartella: {os.getcwd()}")
        return mapping

    doc = fitz.open(ol4g0_path)

    print("==========================================")
    print(f"⏳ Lettura barre da '{ol4g0_path}'...")

    for page in doc:
        text = page.get_text("text") or ""
        lines = text.splitlines()

        i = 0
        while i < len(lines):
            line = lines[i]
            barra_match = BARRA_REGEX.search(line)
            if not barra_match:
                i += 1
                continue

            barra_str = barra_match.group(1)  # es. "005000", "006000"
            try:
                barra_val = int(barra_str)     # 5000, 6000, ...
            except ValueError:
                i += 1
                continue

            # cerca la prima riga successiva che contiene almeno una data
            data_consegna = None
            j = i + 1
            while j < len(lines):
                dates = DATE_REGEX.findall(lines[j])
                if dates:
                    data_consegna = dates[-1]  # ultima data sulla riga
                    break
                j += 1

            if data_consegna and barra_val not in mapping:
                mapping[barra_val] = data_consegna
                print(f"  → trovata barra {barra_val} con data {data_consegna}")

            i = j if j > i else i + 1

    doc.close()
    print(f"✅ Mappa BARRA→DATA caricata da '{ol4g0_path}' ({len(mapping)} barre trovate).")
    print("==========================================")
    return mapping


def estrai_fasi_prima_tabella(text: str):
    """
    Estrae le fasi tra parentesi SOLO nella PRIMA TABELLA (Distinta articoli),
    cioè nel blocco compreso tra:
      - il primo 'Seq.' (tabella Codice / Descrizione Articolo)
      - il secondo 'Seq.' (tabella Centro Costo / Fase, quadro lavorazioni)
    """
    lines = text.splitlines()

    # trova tutte le righe con 'Seq.'
    idx_seq = [i for i, l in enumerate(lines) if "Seq." in l]
    if not idx_seq:
        return []

    first = idx_seq[0]
    second = idx_seq[1] if len(idx_seq) > 1 else len(lines)

    # blocco = prima tabella (Distinta)
    block = "\n".join(lines[first:second])

    phases = []
    for raw in PARENTESI_REGEX.findall(block):
        for token in re.split(r"[,\s\-]+", raw):
            token = token.strip()
            if token.isdigit():
                phases.append(int(token))

    return phases


def page_has_preparazione(text: str) -> bool:
    """
    True se, nella PRIMA TABELLA (Distinta),
    esiste almeno una fase di PREPARAZIONE (Mirko + altri).
    """
    phases = estrai_fasi_prima_tabella(text)
    return any(p in FASI_PREPARAZIONE for p in phases)


def find_migliaio_from_page(text: str):
    """
    Legge da OL050 l'intestazione "Ordine di lavoro Numero : 005004",
    converte a intero 5004 e calcola il migliaio: 5004 -> 5000.
    """
    m = ORDINE_HEADER_REGEX.search(text)
    if not m:
        return None

    ordine_str = m.group(1)  # es. "005004"
    try:
        ordine_val = int(ordine_str)
    except ValueError:
        return None

    migliaio = (ordine_val // 1000) * 1000
    return migliaio


def main():
    print("========================================")
    print("  OL050 – Pagine + data consegna barra")
    print("==========================================\n")

    if not os.path.exists(OL050_PDF):
        print(f"⚠️ File '{OL050_PDF}' non trovato nella cartella: {os.getcwd()}")
        return

    # 1) Mappa barra (5000, 6000, ...) → data consegna da OL4G0
    barra_to_data = build_barra_to_data_map(OL4G0_PDF)

    # 2) Seleziona pagine da OL050 in base alle fasi di PREPARAZIONE nella prima tabella
    doc_ol050 = fitz.open(OL050_PDF)
    out = fitz.open()
    selected_pages = []

    for page_index in range(len(doc_ol050)):
        page = doc_ol050[page_index]
        text = page.get_text("text") or ""

        # filtro chiave: la pagina deve avere almeno una fase di preparazione nella PRIMA tabella
        if not page_has_preparazione(text):
            continue

        page_num = page_index + 1
        selected_pages.append(page_num)

        # copia la pagina nel PDF di output
        out.insert_pdf(doc_ol050, from_page=page_index, to_page=page_index)
        new_page = out[-1]

        # 3) trova il migliaio dalla pagina OL050
        migliaio = find_migliaio_from_page(text)
        if migliaio is None:
            print(f"Pagina {page_num}: NON ho trovato 'Ordine di lavoro Numero : ....'.")
            continue

        data_consegna = barra_to_data.get(migliaio)
        if not data_consegna:
            print(f"Pagina {page_num}: barra {migliaio} NON presente in OL4G0.")
            continue

        # 4) scrivi label centrata a 4 cm dal bordo inferiore, grande, maiuscola, bold
        label = f"DATA CONSEGNA BARRA {migliaio}: {data_consegna}".upper()
        rect = new_page.rect

        # 4 cm dal fondo in punti PDF
        margin_pt = 4.0 / 2.54 * 72.0

        y_center = rect.y1 - margin_pt
        box_height = 40  # spazio verticale per il testo
        box = fitz.Rect(
            rect.x0,
            y_center - box_height / 2,
            rect.x1,
            y_center + box_height / 2
        )

        # doppia passata per effetto "bold"
        new_page.insert_textbox(
            box,
            label,
            fontsize=16,
            fontname="helv",
            align=1
        )
        new_page.insert_textbox(
            box,
            label,
            fontsize=16,
            fontname="helv",
            align=1
        )

        # log di controllo: quali fasi ha trovato nella prima tabella
        phases = estrai_fasi_prima_tabella(text)
        print(f"Pagina {page_num}: {label}  (fasi_prima_tabella={phases})")

    if not selected_pages:
        print("Nessuna pagina selezionata (controlla struttura OL050 / fasi). Nessun PDF generato.")
        out.close()
        doc_ol050.close()
        return

    out.save(OUTPUT_PDF)
    out.close()
    doc_ol050.close()

    print(f"\n✅ Creato file: {OUTPUT_PDF}")
    print("Pagine incluse:", selected_pages)


if __name__ == "__main__":
    main()
