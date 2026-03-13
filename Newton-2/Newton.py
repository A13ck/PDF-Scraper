import fitz
import re
import os
import time

# =========================
# CONFIGURAZIONE
# =========================

INPUT_PDF = "PL040.pdf"
BASE_OUT  = "PL040_Output"
PREP_DIR  = os.path.join(BASE_OUT, "PREPARAZIONE")
ALTRE_DIR = os.path.join(BASE_OUT, "ALTRE_FASI")

ENABLE_PRINT = True

COPIES_PER_RESP = {
    "MIRKO":   2,
    "HELENIO": 1,
    "DANILO":  1,
}

# Override opzionale per singola fase
# es: {13: 3}
COPIES_PER_PHASE = {
    # 13: 3,
}

PRINT_DELAY_SEC = 3  # pausa tra una stampa e l'altra (secondi)

# =========================
# PATTERN TESTO
# =========================

RX_FASE   = re.compile(r"FASE\s*:\s*0*(\d+)", re.IGNORECASE)
RX_CENTRO = re.compile(r"CENTRO\s*:\s*0*(\d+)", re.IGNORECASE)

# =========================
# MAPPE FASI
# =========================

# Mappa fasi -> responsabile (per decidere se va in PREPARAZIONE)
RESP = {
    1:  "MIRKO",
    2:  "HELENIO",
    3:  "HELENIO",
    4:  "DANILO",
    5:  "MIRKO",
    13: "MIRKO",
    17: "MIRKO",
    21: "DANILO",
    33: "HELENIO",
    56: "DANILO",
}

# Mappa fasi -> etichetta lavorazione (per naming file)
PHASE_LABEL = {
    1:  "SEGHETTO",
    2:  "TAGLIO_FIAMMA",
    3:  "TAGLIO_HD",
    4:  "FORATURA",
    5:  "PIEGATURA",
    7:  "IMBASTITURA",
    8:  "SALDATURA",
    9:  "MOLATURA",
    12: "PIAZZAMENTO",
    13: "RADDRIZZATURA",
    14: "MONTAGGIO",
    15: "CONTROLLO_CAPO_REPARTO",
    17: "SMUSSATURA",
    20: "SORALUCE",
    21: "TORNITURA",
    22: "PROGRAMMI",
    25: "CONTROLLO_QUALITA",
    30: "NON_CONFORMITA",
    33: "TAGLIO_HT",
    56: "CENTRINO",
    57: "ARCO_SOMMERSO",
}

# =========================
# FUNZIONI DI SERVIZIO
# =========================

def stampa(pdf_path, copie=1):
    """Invia il PDF alla stampante predefinita, 'copie' volte."""
    for _ in range(copie):
        print(f"Stampo: {pdf_path} (copie {copie})")
        os.startfile(pdf_path, "print")
        time.sleep(PRINT_DELAY_SEC)

def get_copies_for(fase, resp):
    """Determina quante copie stampare per una certa fase."""
    if fase in COPIES_PER_PHASE:
        return COPIES_PER_PHASE[fase]
    return COPIES_PER_RESP.get(resp, 1)

def build_filename(fase, is_prep):
    """
    Genera un nome file user-friendly:
    - PL040_FASE_013_RADDRIZZATURA.pdf
    - PL040_FASE_008_SALDATURA.pdf
    - PL040_FASE_008_ALTRE.pdf (se la fase non è mappata)
    """
    label = PHASE_LABEL.get(fase, "ALTRE")
    return f"PL040_FASE_{fase:03d}_{label}.pdf"

# =========================
# MAIN
# =========================

def main():
    os.makedirs(BASE_OUT, exist_ok=True)
    os.makedirs(PREP_DIR, exist_ok=True)
    os.makedirs(ALTRE_DIR, exist_ok=True)

    doc = fitz.open(INPUT_PDF)

    # =============================================
    # 1) SCANSIONE PAGINE
    #    - Trigger SKIP se FASE = 16 o CENTRO = 16
    #    - In SKIP: scarta tutto (anche pagine senza fase) finché non appare FASE diversa
    # =============================================
    valid_pages = []  # (page_index, fase)
    skip = False
    skip_fase = None

    for i, page in enumerate(doc):
        text_up = (page.get_text("text") or "").upper()

        m_f = RX_FASE.search(text_up)
        m_c = RX_CENTRO.search(text_up)

        fase   = int(m_f.group(1)) if m_f else None
        centro = int(m_c.group(1)) if m_c else None

        # Se siamo in SKIP
        if skip:
            if fase is not None and fase != skip_fase:
                # Fase diversa → esco dallo skip, valuto normalmente la pagina sotto
                skip = False
                skip_fase = None
            else:
                # stessa fase o nessuna fase → continuo a skippare
                continue

        # Trigger SKIP: fase 16 o centro 16
        if fase == 16 or centro == 16:
            skip = True
            skip_fase = fase if fase is not None else skip_fase
            continue

        # Pagine valide con FASE numerica
        if fase is not None:
            valid_pages.append((i, fase))

    # =============================================
    # 2) COSTRUZIONE BLOCCHI CONTIGUI PER FASE
    # =============================================
    blocks = []
    if valid_pages:
        cur_fase, start_idx = valid_pages[0][1], valid_pages[0][0]
        prev_idx = start_idx

        for (p_idx, fase) in valid_pages[1:]:
            if fase != cur_fase or p_idx != prev_idx + 1:
                blocks.append((cur_fase, start_idx, prev_idx))
                cur_fase, start_idx = fase, p_idx
            prev_idx = p_idx

        blocks.append((cur_fase, start_idx, prev_idx))

    # =============================================
    # 3) CREAZIONE PDF PER OGNI FASE
    # =============================================
    fase_docs = {}

    for fase, start, end in blocks:
        if fase not in fase_docs:
            fase_docs[fase] = fitz.open()

        temp = fitz.open()
        temp.insert_pdf(doc, from_page=start, to_page=end)
        fase_docs[fase].insert_pdf(temp)
        temp.close()

    doc.close()

    # =============================================
    # 4) SALVATAGGIO + CLASSIFICAZIONE
    # =============================================
    prep_files = {"MIRKO": [], "HELENIO": [], "DANILO": []}
    altre_files = []

    for fase, odoc in sorted(fase_docs.items(), key=lambda x: x[0]):
        if odoc.page_count == 0:
            odoc.close()
            continue

        is_prep = fase in RESP
        if is_prep:
            resp = RESP[fase]
            file_name = build_filename(fase, is_prep=True)
            out_path = os.path.join(PREP_DIR, file_name)
            prep_files[resp].append((fase, out_path))
        else:
            file_name = build_filename(fase, is_prep=False)
            out_path = os.path.join(ALTRE_DIR, file_name)
            altre_files.append((fase, out_path))

        odoc.save(out_path)
        odoc.close()
        print(f"Salvato Fase {fase:3d} -> {out_path}")

    # =============================================
    # 5) STAMPA ORDINATA (SE ABILITATA)
    # =============================================
    if not ENABLE_PRINT:
        print("[INFO] Stampa disabilitata (ENABLE_PRINT=False)")
        return

    print("\n=== RIEPILOGO STAMPA ===\n")

    print("MIRKO:")
    for fase, path in prep_files["MIRKO"]:
        print(f"  Fase {fase:3d}: {get_copies_for(fase, 'MIRKO')} copie -> {os.path.basename(path)}")

    print("\nHELENIO:")
    for fase, path in prep_files["HELENIO"]:
        print(f"  Fase {fase:3d}: {get_copies_for(fase, 'HELENIO')} copie -> {os.path.basename(path)}")

    print("\nDANILO:")
    for fase, path in prep_files["DANILO"]:
        print(f"  Fase {fase:3d}: {get_copies_for(fase, 'DANILO')} copie -> {os.path.basename(path)}")

    print("\nALTRE FASI (non stampate da questo script):")
    for fase, path in altre_files:
        print(f"  Fase {fase:3d}: {os.path.basename(path)}")

    input("\nPremi INVIO per avviare la stampa...")

    print("\nINIZIO STAMPA...\n")

    # Ordine: MIRKO → HELENIO → DANILO
    for fase, path in prep_files["MIRKO"]:
        stampa(path, copie=get_copies_for(fase, "MIRKO"))

    for fase, path in prep_files["HELENIO"]:
        stampa(path, copie=get_copies_for(fase, "HELENIO"))

    for fase, path in prep_files["DANILO"]:
        stampa(path, copie=get_copies_for(fase, "DANILO"))

    print("\nStampa completata.")

if __name__ == "__main__":
    main()
