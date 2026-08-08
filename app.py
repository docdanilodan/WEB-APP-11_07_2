# FinancePlus / Web App 11_07 - Streamlit Cloud Ready
# Archivio intelligente IA, IDP/OCR light, ricerca azienda, catalogo documentale e report PDF

from __future__ import annotations

import base64
import csv
import io
import os
import re
import shutil
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable, List, Optional, Tuple

import pandas as pd
import streamlit as st

try:
    from pypdf import PdfReader
except Exception:  # pragma: no cover
    PdfReader = None

try:
    from docx import Document
except Exception:  # pragma: no cover
    Document = None

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
except Exception:  # pragma: no cover
    colors = None
    landscape = None
    A4 = None
    getSampleStyleSheet = None
    cm = None
    Paragraph = None
    SimpleDocTemplate = None
    Spacer = None
    Table = None
    TableStyle = None

APP_NAME = "FinancePlus APP 11_07"
BASE_DIR = Path(__file__).parent.resolve()
DATA_DIR = BASE_DIR / "data"
UPLOAD_DIR = DATA_DIR / "upload"
ARCHIVE_DIR = DATA_DIR / "archivio"
CLIENTI_DIR = DATA_DIR / "clienti"
EMAIL_DIR = DATA_DIR / "email"
REPORT_DIR = DATA_DIR / "report"
DOCS_DIR = BASE_DIR / "docs"
CATALOGO_CSV = DATA_DIR / "catalogo_documenti.csv"
DEMO_CSV = DATA_DIR / "catalogo_demo.csv"
GUIDA_PDF = DOCS_DIR / "Sintesi_Illustrativa_APP_11_07_Confronto_Voti.pdf"

BRONZE = "#B87333"
BLUE = "#0B1F3A"
LIGHT = "#F7F9FC"
CARD = "#FFFFFF"
MUTED = "#637083"

TIPI_DOCUMENTO = {
    "Visura": ["visura", "camera", "camerale", "rea", "cciaa"],
    "Bilancio": ["bilancio", "cee", "stato patrimoniale", "conto economico", "nota integrativa"],
    "Centrale Rischi": ["centrale rischi", "cr", "banca d'italia", "accordato", "utilizzato", "sconfino"],
    "Business Plan": ["business plan", "previsionale", "dscr", "investimento", "cash flow", "piano finanziario"],
    "Mandato": ["mandato", "incarico", "privacy", "antiriciclaggio"],
    "Report": ["report", "analisi", "rating", "phantom", "mcc", "merito creditizio"],
    "Contratto": ["contratto", "fornitura", "ordine", "preventivo", "accordo"],
    "Email": ["email", "mail", "pec", "messaggio", "inviato", "ricevuto"],
    "Documento Identita": ["carta ident", "patente", "passaporto", "documento identita"],
    "Altro": [],
}

AZIENDE_NOTE = [
    "PEL COM S.R.L.",
    "PELCOM S.R.L.",
    "BEL GARDEN EUROPE S.R.L.",
    "ETS GROUP S.R.L.",
    "FRANCESCO RUSSO S.R.L.",
    "HASHCOM S.R.L.",
    "STC S.R.L.",
    "AFM",
]


@dataclass
class Classificazione:
    azienda: str
    tipo_documento: str
    score: int
    sintesi: str
    testo: str


def init_storage() -> None:
    for directory in [DATA_DIR, UPLOAD_DIR, ARCHIVE_DIR, CLIENTI_DIR, EMAIL_DIR, REPORT_DIR, DOCS_DIR]:
        directory.mkdir(parents=True, exist_ok=True)
    if not CATALOGO_CSV.exists():
        if DEMO_CSV.exists():
            shutil.copyfile(DEMO_CSV, CATALOGO_CSV)
        else:
            pd.DataFrame(columns=["data", "azienda", "tipo_documento", "nome_file", "percorso", "score", "note"]).to_csv(
                CATALOGO_CSV, index=False
            )


def safe_text(value: object) -> str:
    text = "" if value is None else str(value)
    text = text.replace("\x00", " ")
    return re.sub(r"\s+", " ", text).strip()


def slug(value: str, max_len: int = 90) -> str:
    value = safe_text(value).upper()
    replacements = {
        "À": "A", "È": "E", "É": "E", "Ì": "I", "Ò": "O", "Ù": "U",
        "’": "_", "'": "_", "&": "E", "/": "_", "\\": "_", ":": "_",
    }
    for old, new in replacements.items():
        value = value.replace(old, new)
    value = re.sub(r"[^A-Z0-9._ -]+", "_", value)
    value = re.sub(r"\s+", "_", value)
    value = re.sub(r"_+", "_", value).strip("._-")
    return value[:max_len] or "DOCUMENTO"


def clean_pdf_text(value: object) -> str:
    # ReportLab base fonts prefer Latin-1. Convert unsupported symbols to simple equivalents.
    text = safe_text(value)
    text = text.replace("–", "-").replace("—", "-").replace("•", "-").replace("€", "EUR")
    return text.encode("latin-1", errors="replace").decode("latin-1")


def load_catalogo() -> pd.DataFrame:
    init_storage()
    try:
        df = pd.read_csv(CATALOGO_CSV)
    except Exception:
        df = pd.DataFrame(columns=["data", "azienda", "tipo_documento", "nome_file", "percorso", "score", "note"])
    for col in ["data", "azienda", "tipo_documento", "nome_file", "percorso", "score", "note"]:
        if col not in df.columns:
            df[col] = ""
    return df


def save_catalogo(df: pd.DataFrame) -> None:
    df.to_csv(CATALOGO_CSV, index=False, quoting=csv.QUOTE_MINIMAL)


def estrai_testo_pdf(file_bytes: bytes) -> str:
    if PdfReader is None:
        return ""
    try:
        reader = PdfReader(io.BytesIO(file_bytes))
        chunks: List[str] = []
        for page in reader.pages[:8]:
            chunks.append(page.extract_text() or "")
        return safe_text(" ".join(chunks))
    except Exception:
        return ""


def estrai_testo_docx(file_bytes: bytes) -> str:
    if Document is None:
        return ""
    try:
        doc = Document(io.BytesIO(file_bytes))
        return safe_text(" ".join(p.text for p in doc.paragraphs))
    except Exception:
        return ""


def estrai_testo_generico(nome_file: str, file_bytes: bytes) -> str:
    lower = nome_file.lower()
    if lower.endswith(".pdf"):
        return estrai_testo_pdf(file_bytes)
    if lower.endswith(".docx"):
        return estrai_testo_docx(file_bytes)
    if lower.endswith((".txt", ".csv", ".eml")):
        for encoding in ["utf-8", "latin-1", "cp1252"]:
            try:
                return safe_text(file_bytes.decode(encoding, errors="ignore"))
            except Exception:
                pass
    return ""


def riconosci_azienda(nome_file: str, testo: str, manuale: str = "") -> Tuple[str, int]:
    if manuale.strip():
        return manuale.strip().upper(), 96

    haystack = f"{nome_file} {testo}".upper()
    best = "DA CLASSIFICARE"
    score = 45
    for azienda in AZIENDE_NOTE:
        cleaned = azienda.upper().replace(".", "")
        variants = {azienda.upper(), cleaned, cleaned.replace(" SRL", ""), cleaned.replace(" S R L", "")}
        for variant in variants:
            if variant and variant in haystack.replace(".", ""):
                return azienda.upper(), 90

    # Cerca ragioni sociali semplici nel testo o nel nome file.
    match = re.search(r"([A-Z0-9][A-Z0-9 &'._-]{2,60}\s+(?:S\.?R\.?L\.?|SRL|S\.?P\.?A\.?|SPA))", haystack)
    if match:
        best = safe_text(match.group(1).replace("_", " ")).upper()
        score = 78
    else:
        # Fallback: prime parole del file come nome cliente provvisorio.
        candidate = Path(nome_file).stem.replace("_", " ").replace("-", " ")
        candidate = re.sub(r"\b\d{1,4}\b", "", candidate).strip()
        if candidate:
            best = candidate[:45].upper()
            score = 58
    return best, score


def classifica_tipo(nome_file: str, testo: str) -> Tuple[str, int]:
    haystack = f"{nome_file} {testo}".lower()
    best_tipo = "Altro"
    best_hits = 0
    for tipo, keywords in TIPI_DOCUMENTO.items():
        hits = sum(1 for kw in keywords if kw in haystack)
        if hits > best_hits:
            best_tipo = tipo
            best_hits = hits
    score = min(95, 55 + best_hits * 12) if best_hits else 50
    return best_tipo, score


def crea_sintesi(testo: str, nome_file: str, tipo: str) -> str:
    if not testo:
        return f"Documento {tipo.lower()} classificato dal nome file: {nome_file}. Testo non estraibile automaticamente."
    frasi = re.split(r"(?<=[.!?])\s+", testo)
    frasi = [safe_text(f) for f in frasi if len(safe_text(f)) > 35]
    if not frasi:
        return safe_text(testo[:260])
    return safe_text(" ".join(frasi[:2])[:420])


def classifica_documento(nome_file: str, file_bytes: bytes, azienda_manuale: str = "") -> Classificazione:
    testo = estrai_testo_generico(nome_file, file_bytes)
    azienda, score_az = riconosci_azienda(nome_file, testo, azienda_manuale)
    tipo, score_tipo = classifica_tipo(nome_file, testo)
    score = int(round((score_az + score_tipo) / 2))
    sintesi = crea_sintesi(testo, nome_file, tipo)
    return Classificazione(azienda=azienda, tipo_documento=tipo, score=score, sintesi=sintesi, testo=testo)


def crea_nome_archivio(azienda: str, tipo: str, nome_originale: str, data_doc: datetime) -> str:
    ext = Path(nome_originale).suffix.lower() or ".bin"
    return f"{slug(azienda, 55)}_{slug(tipo, 35)}_{data_doc.strftime('%d-%m-%Y')}{ext}"


def salva_file_archivio(file_bytes: bytes, nome_originale: str, classificazione: Classificazione, data_doc: datetime) -> Path:
    mese = data_doc.strftime("%m-%Y")
    dest_dir = ARCHIVE_DIR / slug(classificazione.azienda, 80) / mese / slug(classificazione.tipo_documento, 50)
    dest_dir.mkdir(parents=True, exist_ok=True)
    nome_archivio = crea_nome_archivio(classificazione.azienda, classificazione.tipo_documento, nome_originale, data_doc)
    dest = dest_dir / nome_archivio

    counter = 2
    while dest.exists():
        dest = dest_dir / f"{dest.stem}_{counter}{dest.suffix}"
        counter += 1

    dest.write_bytes(file_bytes)
    return dest


def aggiungi_catalogo(classificazione: Classificazione, dest: Path, note: str = "") -> None:
    df = load_catalogo()
    row = {
        "data": datetime.now().strftime("%d-%m-%Y"),
        "azienda": classificazione.azienda,
        "tipo_documento": classificazione.tipo_documento,
        "nome_file": dest.name,
        "percorso": str(dest.relative_to(BASE_DIR)) if dest.is_relative_to(BASE_DIR) else str(dest),
        "score": classificazione.score,
        "note": note or classificazione.sintesi,
    }
    df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    save_catalogo(df)


def file_to_download_bytes(path: Path) -> bytes:
    return path.read_bytes()


def crea_zip_da_percorsi(paths: Iterable[Path]) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as zipf:
        for path in paths:
            if path.exists() and path.is_file():
                try:
                    arcname = path.relative_to(BASE_DIR)
                except Exception:
                    arcname = path.name
                zipf.write(path, arcname=str(arcname))
    buffer.seek(0)
    return buffer.read()


def cerca_file_azienda(query: str, df: pd.DataFrame) -> pd.DataFrame:
    if not query.strip():
        return df.iloc[0:0]
    q = query.strip().lower()
    mask = (
        df["azienda"].astype(str).str.lower().str.contains(re.escape(q), na=False)
        | df["nome_file"].astype(str).str.lower().str.contains(re.escape(q), na=False)
        | df["note"].astype(str).str.lower().str.contains(re.escape(q), na=False)
    )
    return df[mask].copy()


def genera_report_pdf(df: pd.DataFrame, titolo: str = "Report Archivio APP 11_07") -> Optional[bytes]:
    if SimpleDocTemplate is None:
        return None
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), rightMargin=1 * cm, leftMargin=1 * cm, topMargin=1 * cm, bottomMargin=1 * cm)
    styles = getSampleStyleSheet()
    story = []
    story.append(Paragraph(clean_pdf_text(titolo), styles["Title"]))
    story.append(Paragraph(clean_pdf_text(f"Generato il {datetime.now().strftime('%d-%m-%Y %H:%M')} - FinancePlus APP 11_07"), styles["Normal"]))
    story.append(Spacer(1, 0.35 * cm))

    if df.empty:
        story.append(Paragraph("Nessun documento presente nel catalogo.", styles["Normal"]))
    else:
        compact = df[["data", "azienda", "tipo_documento", "nome_file", "score"]].tail(30).copy()
        data = [[clean_pdf_text(c) for c in compact.columns.tolist()]]
        for _, row in compact.iterrows():
            data.append([clean_pdf_text(row.get(c, "")) for c in compact.columns])
        table = Table(data, colWidths=[2.2 * cm, 5.4 * cm, 4.0 * cm, 10.0 * cm, 1.5 * cm])
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(BLUE)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D5DCE8")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F3F6FA")]),
        ]))
        story.append(table)
    doc.build(story)
    buffer.seek(0)
    return buffer.read()


def render_header() -> None:
    st.markdown(
        f"""
        <div class="hero">
            <div>
                <div class="eyebrow">WEB APP 11_07 - STREAMLIT CLOUD READY</div>
                <h1>{APP_NAME}</h1>
                <p>Archivio intelligente IA per documenti, email, allegati, clienti, report e ricerca azienda.</p>
            </div>
            <div class="hero-score">
                <span>Voto progetto</span>
                <strong>8,6/10</strong>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def apply_css() -> None:
    st.markdown(
        f"""
        <style>
        .stApp {{ background: {LIGHT}; }}
        section[data-testid="stSidebar"] {{ background: linear-gradient(180deg, {BLUE}, #102E55); }}
        section[data-testid="stSidebar"] * {{ color: #FFFFFF !important; }}
        .hero {{
            display:flex; justify-content:space-between; align-items:center; gap:20px;
            background: linear-gradient(135deg, {BLUE}, #123966 72%, {BRONZE});
            color:white; padding:26px 30px; border-radius:24px; margin-bottom:22px;
            box-shadow:0 14px 35px rgba(11,31,58,0.18);
        }}
        .hero h1 {{ margin:0; font-size:2.2rem; letter-spacing:-0.03em; }}
        .hero p {{ margin:8px 0 0; color:#E7EDF7; font-size:1rem; }}
        .eyebrow {{ font-size:.78rem; font-weight:800; letter-spacing:.12em; color:#F3C99C; }}
        .hero-score {{ background:rgba(255,255,255,.12); border:1px solid rgba(255,255,255,.24); padding:18px 22px; border-radius:18px; min-width:170px; text-align:center; }}
        .hero-score span {{ display:block; font-size:.78rem; color:#E7EDF7; }}
        .hero-score strong {{ display:block; font-size:2rem; color:#FFFFFF; }}
        .metric-card {{
            background:{CARD}; border:1px solid #E3E8F0; border-radius:20px; padding:18px 18px;
            box-shadow:0 10px 28px rgba(11,31,58,.08); min-height:118px;
        }}
        .metric-card .label {{ color:{MUTED}; font-size:.82rem; font-weight:700; text-transform:uppercase; letter-spacing:.05em; }}
        .metric-card .value {{ color:{BLUE}; font-size:2rem; font-weight:900; margin-top:6px; }}
        .metric-card .caption {{ color:{MUTED}; font-size:.84rem; margin-top:3px; }}
        .block-title {{ color:{BLUE}; border-left:5px solid {BRONZE}; padding-left:12px; margin-top:18px; }}
        .pill {{ display:inline-block; padding:6px 10px; border-radius:999px; background:#EEF3FA; color:{BLUE}; margin:3px; font-size:.82rem; font-weight:700; }}
        .okbox {{ background:#FFFFFF; border-left:5px solid {BRONZE}; padding:14px 16px; border-radius:14px; border-top:1px solid #E3E8F0; border-right:1px solid #E3E8F0; border-bottom:1px solid #E3E8F0; }}
        div[data-testid="stMetricValue"] {{ color:{BLUE}; }}
        .stButton>button, .stDownloadButton>button {{ border-radius:12px; font-weight:800; border:1px solid {BRONZE}; }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def metric_card(label: str, value: str, caption: str) -> None:
    st.markdown(
        f"""
        <div class="metric-card">
            <div class="label">{label}</div>
            <div class="value">{value}</div>
            <div class="caption">{caption}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def pagina_dashboard() -> None:
    render_header()
    df = load_catalogo()
    total = len(df)
    aziende = df["azienda"].nunique() if not df.empty else 0
    tipi = df["tipo_documento"].nunique() if not df.empty else 0
    avg_score = round(pd.to_numeric(df["score"], errors="coerce").fillna(0).mean(), 1) if total else 0

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        metric_card("Documenti", str(total), "File nel catalogo operativo")
    with c2:
        metric_card("Aziende", str(aziende), "Clienti / mittenti riconosciuti")
    with c3:
        metric_card("Tipologie", str(tipi), "Classi documentali")
    with c4:
        metric_card("Score medio", str(avg_score), "Qualita classificazione")

    st.markdown("### Moduli principali")
    m1, m2, m3 = st.columns(3)
    with m1:
        st.markdown("**1. Archivio IA**")
        st.write("Carica PDF, DOCX, TXT, CSV, EML e archivia per azienda, mese e tipologia.")
    with m2:
        st.markdown("**2. Cerca Azienda**")
        st.write("Trova tutti i documenti collegati a un cliente e scaricali in ZIP.")
    with m3:
        st.markdown("**3. Report PDF**")
        st.write("Genera un riepilogo operativo del catalogo e delle valutazioni.")

    st.markdown("### Confronto funzionalita APP 11_07")
    confronto = pd.DataFrame([
        ["Dashboard", "KPI, moduli, stato archivio", 9, 8, 9],
        ["Caricamento documenti", "Upload multiplo e classificazione light", 8, 8, 8],
        ["Archivio intelligente", "Cartella azienda > mese > tipologia", 9, 9, 8],
        ["Ricerca azienda", "Vedi tutto / scarica tutto", 9, 8, 8],
        ["Catalogo IA", "CSV consultabile e filtrabile", 8, 8, 8],
        ["Report PDF", "Esportazione riepilogo", 8, 8, 8],
        ["Grafica", "Blu/rame FinancePlus", 8, 8, 9],
    ], columns=["Modulo", "Funzione", "Voto funzionalita", "Voto completezza", "Voto grafica"])
    st.dataframe(confronto, use_container_width=True, hide_index=True)

    st.markdown("### Ultimi documenti catalogati")
    st.dataframe(df.tail(10), use_container_width=True, hide_index=True)


def pagina_carica() -> None:
    st.markdown("## Carica e classifica documenti")
    st.info("Il sistema archivia i file in: `data/archivio/AZIENDA/MM-AAAA/TIPOLOGIA/NOME_TIPO_DATA.ext`.")

    azienda_manuale = st.text_input("Azienda/mittente manuale opzionale", placeholder="Es. BEL GARDEN EUROPE S.R.L.")
    data_doc = st.date_input("Data documento", value=datetime.now().date(), format="DD/MM/YYYY")
    uploaded_files = st.file_uploader(
        "Seleziona PDF, DOCX, TXT, CSV, EML o immagini da archiviare",
        type=["pdf", "docx", "txt", "csv", "eml", "png", "jpg", "jpeg"],
        accept_multiple_files=True,
    )

    if uploaded_files:
        st.markdown("### Anteprima classificazione")
        rows = []
        classificazioni = []
        for f in uploaded_files:
            data = f.getvalue()
            c = classifica_documento(f.name, data, azienda_manuale)
            classificazioni.append((f.name, data, c))
            rows.append({
                "file": f.name,
                "azienda": c.azienda,
                "tipo": c.tipo_documento,
                "score": c.score,
                "sintesi": c.sintesi,
            })
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

        if st.button("Archivia documenti", type="primary"):
            salvati = []
            for nome, data, c in classificazioni:
                dest = salva_file_archivio(data, nome, c, datetime.combine(data_doc, datetime.min.time()))
                aggiungi_catalogo(c, dest)
                salvati.append(str(dest.relative_to(BASE_DIR)))
            st.success(f"Archiviati {len(salvati)} file.")
            st.code("\n".join(salvati), language="text")


def pagina_cerca_azienda() -> None:
    st.markdown("## Cerca azienda")
    df = load_catalogo()
    query = st.text_input("Scrivi nome azienda, cliente, mittente, oggetto o parola chiave", placeholder="Es. BEL GARDEN")
    risultati = cerca_file_azienda(query, df) if query else pd.DataFrame(columns=df.columns)

    c1, c2, c3 = st.columns(3)
    c1.metric("Risultati", len(risultati))
    c2.metric("Aziende trovate", risultati["azienda"].nunique() if not risultati.empty else 0)
    c3.metric("Tipologie", risultati["tipo_documento"].nunique() if not risultati.empty else 0)

    if query:
        st.markdown("### Vedi tutto")
        st.dataframe(risultati, use_container_width=True, hide_index=True)

        percorsi = []
        for _, row in risultati.iterrows():
            path = BASE_DIR / str(row.get("percorso", ""))
            if path.exists():
                percorsi.append(path)

        if percorsi:
            zip_bytes = crea_zip_da_percorsi(percorsi)
            st.download_button(
                "Scarica tutto in ZIP",
                data=zip_bytes,
                file_name=f"{slug(query)}_documenti_APP_11_07.zip",
                mime="application/zip",
                type="primary",
            )
        elif not risultati.empty:
            st.warning("Il catalogo contiene risultati, ma i file fisici non sono presenti nella cartella locale.")


def pagina_catalogo() -> None:
    st.markdown("## Catalogo IA")
    df = load_catalogo()
    col1, col2, col3 = st.columns(3)
    with col1:
        aziende = ["Tutte"] + sorted([a for a in df["azienda"].dropna().astype(str).unique()])
        azienda = st.selectbox("Azienda", aziende)
    with col2:
        tipi = ["Tutti"] + sorted([t for t in df["tipo_documento"].dropna().astype(str).unique()])
        tipo = st.selectbox("Tipo documento", tipi)
    with col3:
        min_score = st.slider("Score minimo", 0, 100, 0)

    filtered = df.copy()
    if azienda != "Tutte":
        filtered = filtered[filtered["azienda"] == azienda]
    if tipo != "Tutti":
        filtered = filtered[filtered["tipo_documento"] == tipo]
    filtered = filtered[pd.to_numeric(filtered["score"], errors="coerce").fillna(0) >= min_score]

    st.dataframe(filtered, use_container_width=True, hide_index=True)
    csv_bytes = filtered.to_csv(index=False).encode("utf-8")
    st.download_button("Scarica catalogo filtrato CSV", csv_bytes, "catalogo_APP_11_07.csv", "text/csv")


def pagina_report() -> None:
    st.markdown("## Report e PDF")
    df = load_catalogo()
    st.write("Genera un report PDF operativo con gli ultimi documenti censiti nel catalogo.")
    titolo = st.text_input("Titolo report", value="Report Archivio APP 11_07")
    report_bytes = genera_report_pdf(df, titolo)
    if report_bytes:
        filename = f"Report_APP_11_07_{datetime.now().strftime('%d-%m-%Y')}.pdf"
        st.download_button("Genera e scarica report PDF", report_bytes, filename, "application/pdf", type="primary")
    else:
        st.error("ReportLab non risulta installato. Controlla requirements.txt.")

    st.markdown("### Guida illustrativa APP 11_07")
    if GUIDA_PDF.exists():
        st.download_button(
            "Scarica guida PDF APP 11_07",
            GUIDA_PDF.read_bytes(),
            "Sintesi_Illustrativa_APP_11_07_Confronto_Voti.pdf",
            "application/pdf",
        )
    else:
        st.warning("La guida PDF non e presente nella cartella docs.")


def pagina_struttura() -> None:
    st.markdown("## Struttura cartelle Streamlit")
    st.code(
        """
stream_APP_11_07/
  app.py
  requirements.txt
  README.md
  .streamlit/
    config.toml
  data/
    archivio/
      AZIENDA/
        MM-AAAA/
          TIPOLOGIA/
    clienti/
    email/
    report/
    upload/
    catalogo_documenti.csv
  docs/
    Sintesi_Illustrativa_APP_11_07_Confronto_Voti.pdf
        """.strip(),
        language="text",
    )
    st.markdown("### Regola naming file")
    st.markdown("`AZIENDA_TIPO_DOCUMENTO_GG-MM-AAAA.estensione`")
    st.markdown("### Logica operativa")
    st.markdown(
        """
        <div class="okbox">
        <b>Flusso:</b> upload documento -> estrazione testo light -> riconoscimento azienda -> classificazione tipologia -> salvataggio ordinato -> aggiornamento catalogo -> ricerca/scarico/report.
        </div>
        """,
        unsafe_allow_html=True,
    )


def pagina_guida() -> None:
    st.markdown("## Guida rapida")
    st.markdown(
        """
        ### Avvio locale
        1. Apri il terminale nella cartella del progetto.
        2. Installa le librerie: `pip install -r requirements.txt`.
        3. Avvia: `streamlit run app.py`.

        ### Pubblicazione su Streamlit Cloud
        1. Carica tutta la cartella su GitHub.
        2. Su Streamlit Cloud scegli il repository.
        3. Imposta come main file: `app.py`.
        4. Avvia la web app.

        ### Funzioni operative
        - **Carica e classifica**: inserisci file e archivia automaticamente.
        - **Cerca azienda**: scrivi il nome cliente e usa `Scarica tutto in ZIP`.
        - **Catalogo IA**: controlla score, tipologia, percorso e note.
        - **Report PDF**: genera un report interno del catalogo.
        """
    )


def require_access_password() -> bool:
    try:
        expected = st.secrets.get("ACCESS_PASSWORD", "")
    except Exception:
        expected = ""
    if not expected:
        return True
    if st.session_state.get("_access_ok"):
        return True
    st.title("🔒 Accesso protetto")
    pwd = st.text_input("Password di accesso", type="password")
    if st.button("Entra"):
        if pwd == expected:
            st.session_state["_access_ok"] = True
            st.rerun()
        else:
            st.error("Password errata.")
    return False


def main() -> None:
    st.set_page_config(page_title=APP_NAME, page_icon="📁", layout="wide")
    if not require_access_password():
        return
    init_storage()
    apply_css()

    with st.sidebar:
        st.markdown("# FinancePlus")
        st.markdown("APP 11_07")
        page = st.radio(
            "Menu",
            [
                "Dashboard",
                "Carica e classifica",
                "Cerca azienda",
                "Catalogo IA",
                "Report e PDF",
                "Struttura cartelle",
                "Guida rapida",
            ],
        )
        st.markdown("---")
        st.caption("Versione Streamlit pronta per GitHub/Cloud")

    if page == "Dashboard":
        pagina_dashboard()
    elif page == "Carica e classifica":
        pagina_carica()
    elif page == "Cerca azienda":
        pagina_cerca_azienda()
    elif page == "Catalogo IA":
        pagina_catalogo()
    elif page == "Report e PDF":
        pagina_report()
    elif page == "Struttura cartelle":
        pagina_struttura()
    else:
        pagina_guida()


if __name__ == "__main__":
    main()
