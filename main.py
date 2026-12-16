"""
Obras Sociais — Entrega de Cestas (Dez/2026)
Mobile-first Streamlit app. Reads and writes the sheet "Obras Sociais" of
cadastro.xlsx, hosted on Google Drive.

Derived from the Pastoral Social app: same Drive read/write structure and the
same safeguards against lost updates, but a single delivery (Dez/26), no
children, no extra baskets, no admin mode and a single (general) search.

Secrets (same names as the reference app):
  GITHUB_RAW_URL          download URL of cadastro.xlsx
  GDRIVE_FILE_ID          Drive file id of cadastro.xlsx
  GDRIVE_SA_CREDENTIALS   service-account JSON (as a string)
"""

import html as _html
import json
import re as _re
import threading
import unicodedata as _ud
from datetime import datetime
from io import BytesIO

import pandas as pd
import requests
import streamlit as st

# ──────────────────────────────────────────────────────────────
#  CONFIG
# ──────────────────────────────────────────────────────────────
try:
    GITHUB_RAW_URL = st.secrets["GITHUB_RAW_URL"]
except Exception:
    GITHUB_RAW_URL = (
        "https://github.com/kauemelo01/Cadastro-PS-PSB/raw/refs/heads/main/cadastro.xlsx"
    )

SHEET_NAME = "Obras Sociais"

# Columns, identified by HEADER NAME (row 1) — never by position.
COL_ALUNO   = "NOME DO ALUNO"
COL_RESP    = "RESPONSÁVEL PELA RETIRADA"
COL_CPF     = "CPF RESPONSÁVEL"
COL_UNIDADE = "Unidade"
COL_ENTREGA = "Cesta Entregue"

REQUIRED_COLS = [COL_ALUNO, COL_RESP, COL_CPF, COL_UNIDADE, COL_ENTREGA]
SEARCH_COLS   = [COL_ALUNO, COL_RESP, COL_CPF]      # general search
KEY_COLS      = [COL_ALUNO, COL_RESP, COL_CPF]      # identify a record on write
CPF_COLS      = {COL_CPF}

HEADER_ROW      = 1
DELIVERY_LABEL  = "Dez/26"
DELIVERED_VALUE = "OK"

# Optional audit columns: filled only if the header exists in the sheet.
TS_APP_COL_NAMES   = ["Salvo no App"]
TS_SHEET_COL_NAMES = ["Gravado na Planilha"]
TS_FORMAT = "%d/%m/%Y %H:%M:%S"

# ──────────────────────────────────────────────────────────────
#  PAGE CONFIG
# ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Obras Sociais",
    page_icon="🧺",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ──────────────────────────────────────────────────────────────
#  MOBILE-FIRST CSS
# ──────────────────────────────────────────────────────────────
st.markdown(
    """
<style>
  /* ── Layout ── */
  .main .block-container {
    padding: 0.75rem 0.75rem 2rem;
    max-width: 500px;
    margin: auto;
  }

  /* ── Header ── */
  .ps-header {
    background: linear-gradient(135deg, #1b5e20 0%, #388e3c 100%);
    border-radius: 14px;
    padding: 1rem 1.25rem 0.75rem;
    color: #fff;
    margin-bottom: 1rem;
  }
  .ps-header h1 { margin: 0; font-size: 1.35rem; color: #fff; }
  .ps-header p  { margin: 0.15rem 0 0; font-size: 0.82rem; opacity: 0.85; }

  /* ── Search box — light mode ── */
  .stTextInput > div > div > input {
    font-size: 16px !important;
    border-radius: 12px !important;
    border: 2px solid #c8e6c9 !important;
    padding: 0.65rem 1rem !important;
    background: #f9fbe7 !important;
    color: #212121 !important;
  }
  .stTextInput > div > div > input:focus {
    border-color: #388e3c !important;
    box-shadow: 0 0 0 3px rgba(56,142,60,.15) !important;
  }
  /* ── Search box — dark mode ── */
  @media (prefers-color-scheme: dark) {
    .stTextInput > div > div > input {
      background: #1a2e1a !important;
      color: #e8f5e9 !important;
      border-color: #4caf50 !important;
    }
    .stTextInput > div > div > input::placeholder {
      color: #81c784 !important;
      opacity: 0.7;
    }
    .card { background: #1e2b1e !important; }
    .info-value { color: #e0e0e0 !important; }
    .card-name  { color: #a5d6a7 !important; }
    .card-num   { color: #9e9e9e !important; }
    .sec-title  { color: #9e9e9e !important; }
    .info-grid  { border-top-color: #2e3e2e !important; }
    .info-row   { border-bottom-color: #2a3a2a !important; }
    .b-pend     { background: #2a352a !important; color: #bdbdbd !important; }
  }

  /* ── Result card ── */
  .card {
    background: #fff;
    border-radius: 14px;
    padding: 1rem 1.1rem;
    margin-bottom: 0.85rem;
    box-shadow: 0 2px 10px rgba(0,0,0,.08);
    border-left: 5px solid #388e3c;
  }
  .card-name {
    font-size: 1.05rem;
    font-weight: 700;
    color: #1b5e20;
    margin-bottom: 5px;
  }
  .card-num {
    font-size: 0.78rem;
    color: #757575;
    margin-bottom: 8px;
  }

  /* ── Badges ── */
  .badge {
    display: inline-block;
    padding: 3px 11px;
    border-radius: 20px;
    font-size: 0.77rem;
    font-weight: 700;
    margin: 2px 3px 2px 0;
  }
  .b-tipo { background: #e3f2fd; color: #1565c0; }
  .b-ok   { background: #e8f5e9; color: #2e7d32; }
  .b-pend { background: #eeeeee; color: #616161; }
  .b-note { background: #fff8e1; color: #6d4c41; }

  /* ── Section titles inside card ── */
  .sec-title {
    font-size: 0.78rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.04em;
    color: #616161;
    margin: 10px 0 5px;
  }

  /* ── Info grid (labeled rows) ── */
  .info-grid {
    margin-top: 10px;
    border-top: 1px solid #f0f0f0;
    padding-top: 8px;
  }
  .info-row {
    display: flex;
    align-items: flex-start;
    padding: 5px 0;
    border-bottom: 1px solid #f9f9f9;
    gap: 8px;
  }
  .info-label {
    font-size: 0.75rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.03em;
    color: #9e9e9e;
    min-width: 80px;
    flex-shrink: 0;
    padding-top: 3px;
  }
  .info-value {
    font-size: 0.9rem;
    color: #212121;
    flex: 1;
  }
  .info-empty { color: #bdbdbd; font-style: italic; }

  /* ── Search highlight ── */
  mark.hl {
    background: #fff176;
    color: #212121;
    border-radius: 3px;
    padding: 0 2px;
    font-weight: 700;
  }

  /* ── Empty state ── */
  .empty-state {
    text-align: center;
    padding: 3rem 1rem;
    color: #9e9e9e;
  }
  .empty-state .icon { font-size: 2.8rem; }
  .empty-state p { margin: 0.5rem 0 0; font-size: 0.95rem; }

  /* ── Result count ── */
  .result-count {
    font-size: 0.82rem;
    color: #757575;
    margin-bottom: 0.6rem;
    padding-left: 2px;
  }

  /* ── Hide Streamlit chrome ── */
  #MainMenu { visibility: hidden; }
  footer    { visibility: hidden; }
  header    { visibility: hidden; }
</style>
""",
    unsafe_allow_html=True,
)


# ──────────────────────────────────────────────────────────────
#  TEXT HELPERS
# ──────────────────────────────────────────────────────────────
def _normalize(s: str) -> str:
    """Lowercase + strip all combining diacritical marks."""
    return "".join(
        c for c in _ud.normalize("NFD", s) if _ud.category(c) != "Mn"
    ).lower()


def _strip_cpf(s: str) -> str:
    """Remove dots and dashes so raw and formatted CPFs compare equal."""
    return s.replace(".", "").replace("-", "")


def _cell_text(value: object) -> str:
    """
    Cell value → text. openpyxl hands back ints/floats for CPFs typed without
    punctuation, so 12345678901 and "12345678901" must read the same.
    """
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def _norm_header(value: object) -> str:
    """Header text, accent/case/whitespace-insensitive."""
    return " ".join(_normalize(_cell_text(value)).split())


def _record_key(aluno: object, resp: object, cpf: object) -> tuple[str, str, str]:
    """
    Identity of a record. The sheet has no ID column, so a record is the
    combination of the three identifying columns, compared tolerantly
    (accents, case, spacing, CPF punctuation) so cosmetic differences between
    the cached copy and the live file never cause a false "not found".
    """
    return (
        " ".join(_normalize(_cell_text(aluno)).split()),
        " ".join(_normalize(_cell_text(resp)).split()),
        "".join(ch for ch in _cell_text(cpf) if ch.isdigit()),
    )


def _is_delivered(value: object) -> bool:
    return _norm_header(value) == _norm_header(DELIVERED_VALUE)


# ──────────────────────────────────────────────────────────────
#  DATA LOADING
# ──────────────────────────────────────────────────────────────
def _fetch_gdrive(url: str) -> bytes:
    """
    Download a file from a Google Drive 'uc?export=download' URL.
    Handles the virus-scan confirmation redirect that Drive adds for larger files.
    """
    session = requests.Session()
    resp = session.get(url, timeout=15)
    resp.raise_for_status()

    if "text/html" in resp.headers.get("Content-Type", ""):
        match = _re.search(r"confirm=([0-9A-Za-z_\-]+)", resp.text)
        token = match.group(1) if match else "t"
        confirmed_url = url + f"&confirm={token}"
        resp = session.get(confirmed_url, timeout=30)
        resp.raise_for_status()

    return resp.content


@st.cache_data(ttl=300, show_spinner=False)
def load_data(url: str):
    """Returns (df, error_msg). df has the canonical column names."""
    try:
        content = _fetch_gdrive(url)
    except Exception as exc:
        return None, str(exc)

    try:
        raw = pd.read_excel(
            BytesIO(content), sheet_name=SHEET_NAME, header=None, dtype=str
        )
    except ValueError as exc:
        return None, f"Aba '{SHEET_NAME}' não encontrada ou ilegível: {exc}"
    except Exception as exc:
        return None, str(exc)

    if raw.shape[0] < HEADER_ROW + 1:
        return None, "Aba sem dados suficientes."

    # Map whatever the header says to the canonical names, by header text.
    found: dict[str, list[int]] = {}
    for idx, value in enumerate(raw.iloc[HEADER_ROW - 1].tolist()):
        found.setdefault(_norm_header(value if pd.notna(value) else ""), []).append(idx)

    positions: dict[str, int] = {}
    for col in REQUIRED_COLS:
        hits = found.get(_norm_header(col), [])
        if len(hits) != 1:
            why = "não encontrada" if not hits else "duplicada"
            return None, f"Coluna '{col}' {why} na aba '{SHEET_NAME}'."
        positions[col] = hits[0]

    df = raw.iloc[HEADER_ROW:, [positions[c] for c in REQUIRED_COLS]].copy()
    df.columns = REQUIRED_COLS
    df = df.fillna("")
    for col in REQUIRED_COLS:
        df[col] = df[col].astype(str).str.strip()
    # Drop rows with nothing in the identifying columns (blank spreadsheet rows)
    df = df[(df[KEY_COLS] != "").any(axis=1)].reset_index(drop=True)
    return df, None


# ──────────────────────────────────────────────────────────────
#  LOAD DATA
# ──────────────────────────────────────────────────────────────
with st.spinner("Carregando cadastro…"):
    df, load_error = load_data(GITHUB_RAW_URL)


# ──────────────────────────────────────────────────────────────
#  SESSION STATE — in-memory edits overlay
# ──────────────────────────────────────────────────────────────
if "edits" not in st.session_state:
    st.session_state.edits = {}  # {record_key: DELIVERED_VALUE}


def apply_edits(row: pd.Series) -> pd.Series:
    """
    Return a copy of row with any in-session edits applied.

    Keyed by the record's identity, never by row position: the frame is
    reloaded whenever the cache expires, and a row inserted or removed in the
    spreadsheet shifts every position below it — the overlay would then paint
    one person's delivery onto whoever moved into that slot.
    """
    key = _record_key(row.get(COL_ALUNO), row.get(COL_RESP), row.get(COL_CPF))
    if key in st.session_state.edits:
        row = row.copy()
        row[COL_ENTREGA] = st.session_state.edits[key]
    return row


# ──────────────────────────────────────────────────────────────
#  GOOGLE DRIVE WRITE-BACK
# ──────────────────────────────────────────────────────────────
def _gdrive_write_enabled() -> bool:
    """True when both Drive secrets are configured."""
    try:
        return (
            "GDRIVE_FILE_ID" in st.secrets
            and "GDRIVE_SA_CREDENTIALS" in st.secrets
        )
    except Exception:
        return False


def _build_drive_service(sa_info: dict):
    from google.oauth2.service_account import Credentials
    from googleapiclient.discovery import build
    creds = Credentials.from_service_account_info(
        sa_info,
        scopes=["https://www.googleapis.com/auth/drive"],
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def _get_drive_service():
    if not _gdrive_write_enabled():
        raise RuntimeError("Credenciais do Google Drive não configuradas.")
    return _build_drive_service(json.loads(st.secrets["GDRIVE_SA_CREDENTIALS"]))


@st.cache_resource(show_spinner=False)
def get_drive_lock():
    """
    Process-wide lock held for the whole download → modify → upload cycle.

    Every writer overwrites the ENTIRE file, so two cycles running at once
    means the slower upload silently reverts the faster one: a delivery just
    disappears. Serialising them is what makes concurrent use by several
    operators safe.
    """
    return threading.RLock()


def _download_workbook(service, file_id):
    """Download the xlsx from Drive and open it with openpyxl."""
    from googleapiclient.http import MediaIoBaseDownload
    import openpyxl
    req = service.files().get_media(fileId=file_id)
    buf = BytesIO()
    downloader = MediaIoBaseDownload(buf, req)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    buf.seek(0)
    return openpyxl.load_workbook(buf)


def _upload_workbook(service, file_id, wb) -> None:
    """Serialise the workbook and overwrite the Drive file."""
    from googleapiclient.http import MediaIoBaseUpload
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    media = MediaIoBaseUpload(
        buf,
        mimetype=(
            "application/vnd.openxmlformats-officedocument"
            ".spreadsheetml.sheet"
        ),
        resumable=False,
    )
    service.files().update(fileId=file_id, media_body=media).execute()


def _header_columns(ws) -> dict[str, list[int]]:
    """{normalised header: [columns]} read from the live header row."""
    out: dict[str, list[int]] = {}
    for c in ws[HEADER_ROW]:
        name = _norm_header(c.value)
        if name:
            out.setdefault(name, []).append(c.column)
    return out


def _find_col_by_header(ws, names: list[str]) -> int | None:
    """Optional column whose header matches any of `names`, in order."""
    headers = _header_columns(ws)
    for name in names:
        hits = headers.get(_norm_header(name), [])
        if hits:
            return hits[0]
    return None


def _stamp_timestamps(ws, row: int, clicked_at: datetime) -> None:
    """
    Record both moments for a change: when the user saved in the app, and when
    the spreadsheet was actually written. Missing columns are skipped — a
    timestamp must never block the real save.
    """
    for names, moment in ((TS_APP_COL_NAMES, clicked_at),
                          (TS_SHEET_COL_NAMES, datetime.now())):
        col = _find_col_by_header(ws, names)
        if col is not None:
            ws.cell(row=row, column=col, value=moment.strftime(TS_FORMAT))


def save_delivery_to_drive(key: tuple[str, str, str]) -> str | None:
    """
    Mark one record as delivered. Returns None on success, or an error string.

    Everything is decided from the freshly downloaded file, inside the lock:
      • the sheet is found by NAME and the columns by HEADER, never by the
        cached position (the cached frame can be 5 minutes old, and a row
        inserted or removed meanwhile would shift every record below it);
      • the row is found by the record's identity (aluno + responsável + CPF);
        zero or several matches abort the save with nothing changed;
      • a cell that already holds something is never overwritten — if it is
        already "OK" (someone else got there first) the job is simply done.
    """
    if not _gdrive_write_enabled():
        return "Credenciais do Google Drive não configuradas. Nada foi salvo."
    if not key[0]:
        return "Registro sem nome do aluno; alteração não salva."

    clicked_at = datetime.now()     # before the lock and the network
    try:
        file_id = st.secrets["GDRIVE_FILE_ID"]
        service = _get_drive_service()

        with get_drive_lock():
            wb = _download_workbook(service, file_id)
            try:
                if SHEET_NAME not in wb.sheetnames:
                    return f"Aba '{SHEET_NAME}' não encontrada. Nada foi alterado."
                ws = wb[SHEET_NAME]

                headers = _header_columns(ws)
                cols: dict[str, int] = {}
                for name in [COL_ALUNO, COL_RESP, COL_CPF, COL_ENTREGA]:
                    hits = headers.get(_norm_header(name), [])
                    if len(hits) != 1:
                        why = "não encontrada" if not hits else "duplicada"
                        return (f"Coluna '{name}' {why} na planilha. "
                                "Nada foi alterado.")
                    cols[name] = hits[0]

                hits_rows = []
                for r in range(HEADER_ROW + 1, ws.max_row + 1):
                    k = _record_key(
                        ws.cell(row=r, column=cols[COL_ALUNO]).value,
                        ws.cell(row=r, column=cols[COL_RESP]).value,
                        ws.cell(row=r, column=cols[COL_CPF]).value,
                    )
                    if k == key:
                        hits_rows.append(r)

                if not hits_rows:
                    return ("Cadastro não encontrado no arquivo atual "
                            "(pode ter sido alterado na planilha). "
                            "Nada foi alterado.")
                if len(hits_rows) > 1:
                    return ("Há mais de um cadastro idêntico na planilha. "
                            "Nada foi alterado.")
                target_row = hits_rows[0]

                target = ws.cell(row=target_row, column=cols[COL_ENTREGA])
                current = _cell_text(target.value)
                changed = False
                if _is_delivered(current):
                    pass        # already marked by someone else: nothing to write
                elif current:
                    return (f"A célula '{COL_ENTREGA}' já contém "
                            f"\"{current}\". Nada foi alterado.")
                else:
                    target.value = DELIVERED_VALUE
                    _stamp_timestamps(ws, target_row, clicked_at)
                    changed = True

                if changed:
                    _upload_workbook(service, file_id, wb)
            finally:
                wb.close()

        load_data.clear()
        return None

    except Exception as exc:
        return str(exc)


# ──────────────────────────────────────────────────────────────
#  CONFIRM DIALOG
# ──────────────────────────────────────────────────────────────
@st.dialog("Confirmar entrega")
def confirm_delivery_dialog(key: tuple[str, str, str], aluno: str,
                            resp: str, unidade: str) -> None:
    st.markdown(
        f"Confirmar entrega de **{DELIVERY_LABEL}** para:<br>"
        f"<b>{_html.escape(aluno)}</b><br>"
        f"Retirada por {_html.escape(resp) or '—'}"
        f"{' &nbsp;·&nbsp; ' + _html.escape(unidade) if unidade else ''}",
        unsafe_allow_html=True,
    )
    st.write("")
    col1, col2 = st.columns(2)
    if col1.button("✅ Confirmar", use_container_width=True, type="primary"):
        # Persist first: the overlay must not claim a save that did not happen.
        with st.spinner("Salvando no Google Drive…"):
            err = save_delivery_to_drive(key)
        if err:
            st.error(f"Erro ao salvar: {err}")
            st.stop()
        st.session_state.edits[key] = DELIVERED_VALUE
        st.rerun()
    if col2.button("❌ Cancelar", use_container_width=True):
        st.rerun()


# ──────────────────────────────────────────────────────────────
#  SEARCH
# ──────────────────────────────────────────────────────────────
# Map each base vowel/ç/ñ (and its accented variants) to a regex char-class
# so that searching "Antonio" also matches "Antônio" and vice-versa.
_ACCENT_CLASS: dict[str, str] = {}
for _base, _variants in [
    ("a", "aàáâãäå"), ("e", "eèéêë"), ("i", "iìíîï"),
    ("o", "oòóôõö"), ("u", "uùúûü"), ("c", "cç"),  ("n", "nñ"),
]:
    _cls = f"[{_variants}]"
    for _ch in _variants:
        _ACCENT_CLASS[_ch] = _cls


def search_df(query: str) -> pd.DataFrame:
    """
    General search over NOME DO ALUNO, RESPONSÁVEL PELA RETIRADA and
    CPF RESPONSÁVEL: partial (substring), accent/case-insensitive, and the CPF
    matches with or without dots and dash.
    """
    q_norm = _normalize(query.strip())
    if not q_norm or df is None:
        return pd.DataFrame()
    q_cpf = _strip_cpf(q_norm)
    mask = pd.Series([False] * len(df), index=df.index)
    for col in SEARCH_COLS:
        if col not in df.columns:
            continue
        if col in CPF_COLS:
            # A query made only of "." / "-" strips to "" and would match
            # every row; it can't be a CPF fragment, so skip the CPF column.
            if not q_cpf:
                continue
            mask |= (
                df[col].fillna("").apply(lambda v: _strip_cpf(_normalize(v)))
                .str.contains(q_cpf, regex=False)
            )
        else:
            mask |= (
                df[col].fillna("").apply(_normalize)
                .str.contains(q_norm, regex=False)
            )
    return df[mask].copy()


def cell(row: pd.Series, col: str) -> str:
    v = str(row.get(col, "")).strip()
    return "" if v in ("nan", "None", "") else v


def _query_to_pattern(query: str) -> str:
    """Build a regex pattern from query that matches accented variants."""
    parts = []
    for ch in query.lower():
        if ch in _ACCENT_CLASS:
            parts.append(_ACCENT_CLASS[ch])
        else:
            parts.append(_re.escape(ch))
    return "".join(parts)


def highlight(text: str, query: str) -> str:
    """HTML-escape `text`, wrapping accent-insensitive matches of query in <mark>."""
    if not text:
        return ""
    esc = _html.escape
    query = query.strip()
    if not query:
        return esc(text)
    try:
        pattern = _re.compile(_query_to_pattern(query), _re.IGNORECASE)
    except _re.error:
        return esc(text)
    out, last = [], 0
    for m in pattern.finditer(text):
        if m.end() == m.start():
            continue
        out.append(esc(text[last:m.start()]))
        out.append(f'<mark class="hl">{esc(m.group(0))}</mark>')
        last = m.end()
    out.append(esc(text[last:]))
    return "".join(out)


def highlight_cpf(text: str, query: str) -> str:
    """Highlight a CPF field, matching regardless of dots/dashes formatting."""
    if not query or not text:
        return _html.escape(text or "")
    result = highlight(text, query)
    if "<mark" in result:
        return result
    q_cpf = _strip_cpf(_normalize(query.strip()))
    if q_cpf and q_cpf in _strip_cpf(_normalize(text)):
        return f'<mark class="hl">{_html.escape(text)}</mark>'
    return result


def sort_results(results: pd.DataFrame, query: str) -> pd.DataFrame:
    """Push rows where the student's name or the CPF match to the top."""
    if results.empty or not query:
        return results
    q_norm = _normalize(query.strip())
    q_cpf  = _strip_cpf(q_norm)

    def priority(row: pd.Series) -> int:
        if q_norm in _normalize(str(row.get(COL_ALUNO, ""))):
            return 0
        if q_cpf and q_cpf in _strip_cpf(_normalize(str(row.get(COL_CPF, "")))):
            return 0
        return 1

    results = results.copy()
    results["_pri"] = results.apply(priority, axis=1)
    return results.sort_values("_pri", kind="stable").drop(columns=["_pri"])


# ──────────────────────────────────────────────────────────────
#  RENDER RECORD
# ──────────────────────────────────────────────────────────────
def render_record(row: pd.Series, query: str = "") -> None:
    row = apply_edits(row)
    row_idx = row.name
    q = query.strip().lower()

    aluno   = cell(row, COL_ALUNO)
    resp    = cell(row, COL_RESP)
    cpf     = cell(row, COL_CPF)
    unidade = cell(row, COL_UNIDADE)
    entrega = cell(row, COL_ENTREGA)

    delivered = _is_delivered(entrega)
    other_val = bool(entrega) and not delivered     # filled with something else

    empty = '<span class="info-empty">—</span>'
    if delivered:
        status_html = f'<span class="badge b-ok">✓ {DELIVERY_LABEL} entregue</span>'
    elif other_val:
        status_html = (f'<span class="badge b-note">{_html.escape(entrega)}</span>')
    else:
        status_html = f'<span class="badge b-pend">{DELIVERY_LABEL} pendente</span>'

    html = f"""
    <div class="card">
      <div class="card-name">{highlight(aluno, q) or "—"}</div>
      <div class="info-grid">
        <div class="info-row">
          <span class="info-label">Retirada</span>
          <span class="info-value">{highlight(resp, q) or empty}</span>
        </div>
        <div class="info-row">
          <span class="info-label">CPF</span>
          <span class="info-value">{highlight_cpf(cpf, q) if cpf else empty}</span>
        </div>
        <div class="info-row">
          <span class="info-label">Unidade</span>
          <span class="info-value">{_html.escape(unidade) if unidade else empty}</span>
        </div>
      </div>
      <div class="sec-title">📦 Entrega</div>
      {status_html}
    </div>
    """
    st.markdown(html, unsafe_allow_html=True)

    # ── Action button: the only one
    if delivered:
        st.button(f"✅ {DELIVERY_LABEL} OK", key=f"flag_{row_idx}",
                  use_container_width=True, disabled=True)
    elif other_val:
        st.button("✅ Já preenchido na planilha", key=f"flag_{row_idx}",
                  use_container_width=True, disabled=True)
    else:
        if st.button(f"📦 Marcar {DELIVERY_LABEL}", key=f"flag_{row_idx}",
                     use_container_width=True):
            confirm_delivery_dialog(
                _record_key(aluno, resp, cpf), aluno, resp, unidade
            )


def show_results(results: pd.DataFrame, query: str) -> None:
    if results.empty:
        st.markdown(
            """
<div class="empty-state">
  <div class="icon">🔎</div>
  <p>Nenhum registro encontrado.<br>
  Tente outro nome ou CPF.</p>
</div>
""",
            unsafe_allow_html=True,
        )
        return

    # Preserve original df order; sort within that by NOME/CPF priority
    combined = sort_results(results, query)
    count = len(combined)
    st.markdown(
        f'<div class="result-count">{count} registro{"s" if count > 1 else ""} '
        f'encontrado{"s" if count > 1 else ""}</div>',
        unsafe_allow_html=True,
    )
    for _, row in combined.iterrows():
        render_record(row, query=query)


# >>> UI BELOW (everything above is importable for tests) <<<
# ──────────────────────────────────────────────────────────────
#  UI — HEADER
# ──────────────────────────────────────────────────────────────
st.markdown(
    f"""
<div class="ps-header">
  <h1>🧺 Obras Sociais</h1>
  <p>Entrega de cestas · {DELIVERY_LABEL}</p>
</div>
""",
    unsafe_allow_html=True,
)

if not _gdrive_write_enabled():
    st.warning(
        "⚠️ Salvamento automático desativado. "
        "Configure `GDRIVE_FILE_ID` e `GDRIVE_SA_CREDENTIALS` nos Secrets para habilitar. "
        "Enquanto isso, não é possível marcar entregas.",
        icon="🔒",
    )

if load_error or df is None:
    st.error("❌ Não foi possível carregar o arquivo.")
    st.markdown(
        """
**Possíveis causas:**
- A URL do arquivo (`GITHUB_RAW_URL`) não está configurada.
- O arquivo não existe / é privado.
- A aba **Obras Sociais** foi renomeada ou suas colunas foram alteradas.
- Problema de rede.
"""
    )
    if load_error:
        with st.expander("Detalhes do erro"):
            st.code(load_error)
    st.stop()

# ──────────────────────────────────────────────────────────────
#  UI — SEARCH + RESULTS
# ──────────────────────────────────────────────────────────────
query_gen = st.text_input(
    "Buscar",
    placeholder="🔍  Aluno, responsável ou CPF…",
    label_visibility="collapsed",
    key="q_gen",
)

if query_gen.strip():
    show_results(search_df(query_gen), query_gen)
else:
    done = sum(
        1 for _, r in df.iterrows() if _is_delivered(cell(apply_edits(r), COL_ENTREGA))
    )
    st.markdown(
        f"""
<div class="empty-state">
  <div class="icon">🔍</div>
  <p>Busque por aluno, responsável<br>ou CPF.</p>
  <p style="margin-top:1.5rem;font-size:0.8rem;color:#bdbdbd">
    {len(df)} alunos · {done} cestas entregues em {DELIVERY_LABEL}
  </p>
</div>
""",
        unsafe_allow_html=True,
    )
