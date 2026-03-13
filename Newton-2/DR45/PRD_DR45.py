import re
import os
import datetime
import win32com.client as win32
from docx import Document
from docx.shared import Pt, Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import fitz  # PyMuPDF


# ============================================================
# CONFIGURAZIONE
# ============================================================
OL4G0_PDF = "OL4G0.pdf"

TEMPLATE_SALD        = "PRD_DR 45 - SALDATURA.docx"
TEMPLATE_PREP        = "PRD_DR 45 - PREPARAZIONE.docx"
TEMPLATE_IMB         = "PRD_DR 45 - IMBASTITURA.docx"
TEMPLATE_LAV_MECC    = "PRD_DR 45 - LAVORAZIONE MECCANICA.docx"
TEMPLATE_PRELAV      = "PRD_DR 45 - PRELAVORAZIONI.docx"
TEMPLATE_VISIVO_33   = "PRD_DR 33.docx"
TEMPLATE_CHECK_39    = "PRD_DR 39.docx"

OUTPUT_ROOT = "OUTPUT_DR"
TMP_DIR     = os.path.join(OUTPUT_ROOT, "_tmp")


# ============================================================
# REGEX – CORRETTE PER LAYOUT OL4G0 REALE
# ============================================================
ROW_REGEX = re.compile(
    r"\|\s*(\d{2}/\d{2}/\d{6}-\d{6})\s+([A-Z0-9\.]+)\s+(.*?)\s+NR\s+([\d,]+)\s+[\d,]+\s+\d{2}/\d{2}/\d{2}\s+\d{2}/\d{2}/\d{2}\s*\|",
    re.IGNORECASE
)

COMMESSA_REGEX = re.compile(
    r"COMMESSA\s*(?:[:\-]|\s)\s*(\d+)",
    re.IGNORECASE
)

COMMESSA_INPUT_REGEX = re.compile(r"^\s*(\d{1,6})\s*/\s*(\d{2})\s*$")


# ============================================================
# UTILITY
# ============================================================
def ensure_dir(path: str) -> None:
    os.makedirs(path, exist_ok=True)


def generate_progressive(qty_str: str) -> str:
    qty = int(float(qty_str.replace(",", ".")))
    return "-".join(str(i) for i in range(1, qty + 1))


def merge_pdfs(pdf_list, output_pdf):
    final = fitz.open()
    for path in pdf_list:
        doc = fitz.open(path)
        final.insert_pdf(doc)
        doc.close()
    final.save(output_pdf)
    final.close()


def cleanup_files(files):
    for f in files:
        try:
            os.remove(f)
        except:
            pass


def ask_commessa(default_display: str = ""):
    """
    Input richiesto: NNN/YY (es. 201/25)
    Ritorna:
      - commessa_display: '201/25'
      - commessa_numeric: '201'
      - anno2:            '25'
    """
    prompt = f"Inserisci COMMESSA (es. 201/25){' ['+default_display+']' if default_display else ''}: "
    s = input(prompt).strip()

    if not s and default_display:
        s = default_display

    m = COMMESSA_INPUT_REGEX.match(s)
    if not m:
        raise ValueError("Formato commessa non valido. Usa NNN/YY (es. 201/25).")

    commessa_numeric = m.group(1).lstrip("0") or "0"
    anno2 = m.group(2)
    commessa_display = f"{commessa_numeric}/{anno2}"
    return commessa_display, commessa_numeric, anno2


# ============================================================
# FORMATTAZIONE AVANZATA WORD:
# - sostituzione placeholder
# - centratura verticale OOXML
# - shift sinistro cella 0,3 cm
# - auto-shrink font
# ============================================================
def smart_replace_format(doc: Document, placeholder: str, value: str,
                         bold: bool = False,
                         shrink_for_long: bool = False,
                         base_pt: int = 10,
                         min_pt: int = 7):

    def compute_font_size(text_len: int) -> Pt:
        if text_len <= 40:
            size = base_pt
        elif text_len <= 80:
            size = base_pt - 1
        elif text_len <= 120:
            size = base_pt - 2
        else:
            size = min_pt
        if size < min_pt:
            size = min_pt
        return Pt(size)

    SHIFT = Cm(0.3)

    # --- Paragrafi ---
    for p in doc.paragraphs:
        for run in p.runs:
            if placeholder in run.text:
                run.text = run.text.replace(placeholder, value)
                if bold:
                    run.font.bold = True
                if shrink_for_long:
                    run.font.size = compute_font_size(len(value))

    # --- Tabelle ---
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:

                # Centratura verticale OOXML
                tc = cell._tc
                tcPr = tc.get_or_add_tcPr()

                vAlign = OxmlElement('w:vAlign')
                vAlign.set(qn('w:val'), 'center')
                tcPr.append(vAlign)

                # Shift sinistro cella
                tcMar = OxmlElement('w:tcMar')
                left = OxmlElement('w:left')
                left.set(qn('w:w'), str(int(SHIFT.cm * 567)))  # twips
                left.set(qn('w:type'), 'dxa')
                tcMar.append(left)
                tcPr.append(tcMar)

                for p in cell.paragraphs:
                    for run in p.runs:
                        if placeholder in run.text:
                            run.text = run.text.replace(placeholder, value)
                            if bold:
                                run.font.bold = True
                            if shrink_for_long:
                                run.font.size = compute_font_size(len(value))


# ============================================================
# PARSING OL4G0
# ============================================================
print("\n=======================================")
print("  🔍 LETTURA OL4G0")
print("=======================================\n")

rows = []
commessa_raw = ""

with fitz.open(OL4G0_PDF) as doc_pdf:
    full_text = ""
    for page in doc_pdf:
        text = page.get_text()
        full_text += text + "\n"

        matches = ROW_REGEX.findall(text)
        for ol, code, desc, qty in matches:
            desc = desc.strip()
            progressive = generate_progressive(qty)
            rows.append((code, desc, qty, progressive))

    m_comm = COMMESSA_REGEX.search(full_text)
    if m_comm:
        commessa_raw = m_comm.group(1).strip()

if not rows:
    print("❌ Nessuna riga trovata nell'OL4G0.")
    raise SystemExit(1)

# Default suggerito (se dal PDF ho solo il numero, ci attacco anno corrente solo come suggerimento)
default_from_pdf = ""
if commessa_raw and commessa_raw.isdigit():
    default_from_pdf = f"{commessa_raw}/{str(datetime.datetime.now().year)[-2:]}"

# Richiesta input utente (qui decidi tu l'anno: 25, 26, ecc.)
commessa_display, commessa_numeric, anno2 = ask_commessa(default_from_pdf)

print(f"✔ Trovate {len(rows)} righe.")
print(f"✔ Commessa impostata: {commessa_display}\n")


# ============================================================
# CREAZIONE CARTELLE
# ============================================================
ensure_dir(OUTPUT_ROOT)
ensure_dir(TMP_DIR)


# ============================================================
# AVVIO WORD
# ============================================================
word = win32.DispatchEx("Word.Application")
word.Visible = False
word.DisplayAlerts = 0  # niente popup


# ============================================================
# GENERATORE GENERALE PDF
# ============================================================
def process_template(template, name_prefix, placeholders):
    pdf_list = []
    docx_list = []

    for index, (code, desc, qty, prog) in enumerate(rows, start=1):

        doc = Document(template)

        for ph, fn, is_bold, shrink in placeholders:
            smart_replace_format(
                doc,
                ph,
                fn(code, desc, qty, prog),
                bold=is_bold,
                shrink_for_long=shrink
            )

        out_docx = os.path.join(TMP_DIR, f"{name_prefix}_{index}_{code}.docx")
        out_pdf  = os.path.join(TMP_DIR, f"{name_prefix}_{index}_{code}.pdf")

        doc.save(out_docx)
        wdoc = word.Documents.Open(os.path.abspath(out_docx), ReadOnly=True, AddToRecentFiles=False)
        wdoc.SaveAs(os.path.abspath(out_pdf), FileFormat=17)
        wdoc.Close(False)

        docx_list.append(out_docx)
        pdf_list.append(out_pdf)

    return pdf_list, docx_list


# ============================================================
# GENERAZIONE DOCUMENTI
# ============================================================
print("📄 Generazione documenti...\n")

try:
    # ---------------- SALDATURA ----------------
    pdf_sald, docx_sald = process_template(
        TEMPLATE_SALD,
        "SALD",
        [
            ("«Commessa»",     lambda c,d,q,p: commessa_display, True, False),
            ("«CODICE»",       lambda c,d,q,p: c, True, False),
            ("«DESCRIZIONE»",  lambda c,d,q,p: d, True, True),
            ("«PROGRESSIVO»",  lambda c,d,q,p: p, False, False),
        ]
    )
    final_sald = os.path.join(OUTPUT_ROOT, f"DR45 - SALDATURA - COMM {commessa_numeric}_{anno2}.pdf")
    merge_pdfs(pdf_sald, final_sald)
    cleanup_files(docx_sald + pdf_sald)
    print("✔ Creato:", final_sald)

    # ---------------- PREPARAZIONE ----------------
    pdf_prep, docx_prep = process_template(
        TEMPLATE_PREP,
        "PREP",
        [
            ("«Commessa»",     lambda c,d,q,p: commessa_display, True, False),
            ("«CODICE»",       lambda c,d,q,p: c, True, False),
            ("«DESCRIZIONE»",  lambda c,d,q,p: d, True, True),
            ("«N_PEZZI»",      lambda c,d,q,p: q, False, False),
        ]
    )
    final_prep = os.path.join(OUTPUT_ROOT, f"DR45 - PREPARAZIONE - COMM {commessa_numeric}_{anno2}.pdf")
    merge_pdfs(pdf_prep, final_prep)
    cleanup_files(docx_prep + pdf_prep)
    print("✔ Creato:", final_prep)

    # ---------------- IMBASTITURA ----------------
    pdf_imb, docx_imb = process_template(
        TEMPLATE_IMB,
        "IMB",
        [
            ("«Commessa»",     lambda c,d,q,p: commessa_display, True, False),
            ("«CODICE»",       lambda c,d,q,p: c, True, False),
            ("«DESCRIZIONE»",  lambda c,d,q,p: d, True, True),
            ("«PROGRESSIVO»",  lambda c,d,q,p: p, False, False),
        ]
    )
    final_imb = os.path.join(OUTPUT_ROOT, f"DR45 - IMBASTITURA - COMM {commessa_numeric}_{anno2}.pdf")
    merge_pdfs(pdf_imb, final_imb)
    cleanup_files(docx_imb + pdf_imb)
    print("✔ Creato:", final_imb)

    # ---------------- LAV. MECCANICA ----------------
    pdf_lav, docx_lav = process_template(
        TEMPLATE_LAV_MECC,
        "LAV",
        [
            ("«Commessa»",     lambda c,d,q,p: commessa_display, True, False),
            ("«CODICE»",       lambda c,d,q,p: c, True, False),
            ("«DESCRIZIONE»",  lambda c,d,q,p: d, True, True),
            ("«PROGRESSIVO»",  lambda c,d,q,p: p, False, False),
        ]
    )
    final_lav = os.path.join(OUTPUT_ROOT, f"DR45 - LAVORAZIONE MECCANICA - COMM {commessa_numeric}_{anno2}.pdf")
    merge_pdfs(pdf_lav, final_lav)
    cleanup_files(docx_lav + pdf_lav)
    print("✔ Creato:", final_lav)

    # ---------------- PRELAVORAZIONI ----------------
    pdf_prelav, docx_prelav = process_template(
        TEMPLATE_PRELAV,
        "PRELAV",
        [
            ("«Commessa»",     lambda c,d,q,p: commessa_display, True, False),
            ("«CODICE»",       lambda c,d,q,p: c, True, False),
            ("«DESCRIZIONE»",  lambda c,d,q,p: d, True, True),
            ("«N_PEZZI»",      lambda c,d,q,p: q, False, False),
        ]
    )
    final_prelav = os.path.join(OUTPUT_ROOT, f"DR45 - PRELAVORAZIONI - COMM {commessa_numeric}_{anno2}.pdf")
    merge_pdfs(pdf_prelav, final_prelav)
    cleanup_files(docx_prelav + pdf_prelav)
    print("✔ Creato:", final_prelav)

    # ---------------- PRD_DR33 VISIVO ----------------
    pdf_33, docx_33 = process_template(
        TEMPLATE_VISIVO_33,
        "DR33",
        [
            ("«RIGA_OL4G0»",   lambda c,d,q,p: "", False, False),
            ("«Commessa»",     lambda c,d,q,p: commessa_display, True, False),
            ("«CODICE»",       lambda c,d,q,p: c, True, False),
            ("«PROGRESSIVO»",  lambda c,d,q,p: p, False, False),
        ]
    )
    final_33 = os.path.join(OUTPUT_ROOT, f"PRD_DR 33 - VISIVO SALDATURE - COMM {commessa_numeric}_{anno2}.pdf")
    merge_pdfs(pdf_33, final_33)
    cleanup_files(docx_33 + pdf_33)
    print("✔ Creato:", final_33)

    # ---------------- COM_DR39 (UNO SOLO PER COMMESSA) — OPZIONE B ----------------
    doc = Document(TEMPLATE_CHECK_39)

    placeholders_39 = [
        ("«Cliente»",      lambda: "", False, False),
        ("«Commessa»",     lambda: commessa_display, True, False),
        ("«DESCRIZIONE»",  lambda: f"Checklist commessa {commessa_display}", True, True),
        ("«NOTE»",         lambda: "", False, False),
    ]

    for ph, fn, is_bold, shrink in placeholders_39:
        smart_replace_format(
            doc,
            ph,
            fn(),
            bold=is_bold,
            shrink_for_long=shrink
        )

    out_docx_39 = os.path.join(TMP_DIR, f"DR39_COMM_{commessa_numeric}_{anno2}.docx")
    final_39    = os.path.join(OUTPUT_ROOT, f"COM_DR 39 - CHECKLIST - COMM {commessa_numeric}_{anno2}.pdf")

    doc.save(out_docx_39)
    wdoc = word.Documents.Open(os.path.abspath(out_docx_39), ReadOnly=True, AddToRecentFiles=False)
    wdoc.SaveAs(os.path.abspath(final_39), FileFormat=17)
    wdoc.Close(False)

    cleanup_files([out_docx_39])
    print("✔ Creato:", final_39)

finally:
    # ============================================================
    # CHIUSURA WORD + PULIZIA
    # ============================================================
    try:
        word.Quit()
    except:
        pass

    try:
        os.rmdir(TMP_DIR)
    except:
        pass

print("\n=======================================")
print("  ✅ PIPELINE NEWTON-DR COMPLETATA")
print("=======================================\n")
