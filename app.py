import hmac
import io
import importlib.util
import sys
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

ROOT = Path(__file__).resolve().parent


def check_password() -> bool:
    """Simple auth gate for hosted deployments.

    Secrets supported (Streamlit Cloud / .streamlit/secrets.toml):
      - APP_USERNAME + APP_PASSWORD  -> username & password login
      - APP_PASSWORD only            -> legacy password-only login
      - neither set                  -> no auth (local convenience)
    """
    configured_pw = ""
    configured_user = ""
    try:
        configured_pw = str(st.secrets.get("APP_PASSWORD", "")).strip()
        configured_user = str(st.secrets.get("APP_USERNAME", "")).strip()
    except Exception:
        configured_pw = ""
        configured_user = ""

    if not configured_pw:
        with st.sidebar:
            st.warning(
                "APP_PASSWORD belum diset. App berjalan tanpa login. "
                "Untuk deploy, set APP_PASSWORD (dan opsional APP_USERNAME) di Secrets.",
                icon="⚠️",
            )
        return True

    if st.session_state.get("auth_ok"):
        with st.sidebar:
            user_label = st.session_state.get("auth_user", "")
            if user_label:
                st.caption(f"Login sebagai: **{user_label}**")
            if st.button("Logout", use_container_width=True):
                st.session_state.auth_ok = False
                st.session_state.auth_user = ""
                st.rerun()
        return True

    st.title("🔒 Invoice PDF Extractor")
    st.caption("Masukkan kredensial untuk lanjut.")
    with st.form("login_form", clear_on_submit=False):
        username = ""
        if configured_user:
            username = st.text_input("Username")
        pw = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login", type="primary")

    if submitted:
        pw_ok = hmac.compare_digest(pw, configured_pw)
        user_ok = hmac.compare_digest(username, configured_user) if configured_user else True
        if pw_ok and user_ok:
            st.session_state.auth_ok = True
            st.session_state.auth_user = username or "user"
            st.rerun()
        else:
            st.error("Username atau password salah." if configured_user else "Password salah.")
    st.stop()



# Publisher registry: display name -> (module file path, module name)
PUBLISHERS = {
    "DEMO": {
        "path": ROOT / "extractor-pdf-demo" / "extract_demo_invoice.py",
        "module": "extract_demo_invoice",
        "label": "DEMO — fictional invoice (try it)",
    },
    "AIS": {
        "path": ROOT / "extractor-pdf-ais" / "extract_ais.py",
        "module": "extract_ais",
        "label": "AIS (Sage / PO invoice)",
    },
    "LWW US": {
        "path": ROOT / "extractor-pdf-lwwus" / "extract_lwwus.py",
        "module": "extract_lwwus",
        "label": "LWW US (Wolters Kluwer)",
    },
    "TNF UK": {
        "path": ROOT / "extractor-pdf-tnfuk" / "extract_tnfuk.py",
        "module": "extract_tnfuk",
        "label": "TNF UK (Taylor & Francis UK)",
    },
    "TNF US": {
        "path": ROOT / "extractor-pdf-tnfus" / "extract_tnfus.py",
        "module": "extract_tnfus",
        "label": "TNF US (Taylor & Francis US)",
    },
    "Wiley UK": {
        "path": ROOT / "extractor-pdf-wileyuk" / "extract_wileyuk.py",
        "module": "extract_wileyuk",
        "label": "Wiley UK (John Wiley & Sons UK)",
    },
    "PRN UK": {
        "path": ROOT / "extractor-pdf-prnuk" / "extract_prnuk.py",
        "module": "extract_prnuk",
        "label": "PRN UK (Pearson Education UK)",
    },
}


@st.cache_resource(show_spinner=False)
def load_extractor(module_name: str, file_path: Path):
    """Load an extractor module from a file path (cached per process)."""
    if not file_path.exists():
        raise FileNotFoundError(f"Script tidak ditemukan: {file_path}")
    spec = importlib.util.spec_from_file_location(module_name, str(file_path))
    if spec is None or spec.loader is None:
        raise ImportError(f"Tidak bisa load module: {file_path}")
    mod = importlib.util.module_from_spec(spec)
    # Some scripts do `from pypdf import PdfReader` at top-level; ensure deps present.
    sys.modules[module_name] = mod
    spec.loader.exec_module(mod)
    return mod


def rows_to_dataframe(rows):
    if not rows:
        return pd.DataFrame()
    df = pd.DataFrame(rows)
    # Normalize column order to be stable/readable; keep any extra cols at end.
    preferred = [
        "order_ref", "order_reference", "po", "invoice", "qty", "qty_ord", "qty_shp",
        "isbn", "binding", "st", "title", "description", "country",
        "price", "list_price", "discount", "discount_percent", "unit_price",
        "net_price", "discount_sgd", "nett_amount", "tax", "amount", "total", "line_total",
        "source_pdf",
    ]
    cols = [c for c in preferred if c in df.columns] + [c for c in df.columns if c not in preferred]
    df = df[cols]
    # helper-only column (nama file temp saat dipanggil dari app)
    if "source_pdf" in df.columns:
        df = df.drop(columns=["source_pdf"])
    return df


def df_to_xlsx_bytes(df: pd.DataFrame, sheet_name: str = "Extracted") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
        ws = writer.sheets[sheet_name[:31]]
        # Basic formatting: freeze header, auto width cap
        ws.freeze_panes = "A2"
        for i, col in enumerate(df.columns, 1):
            max_len = max([len(str(col))] + [len(str(v)) for v in df[col].head(200).tolist()])
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(max(10, max_len + 2), 40)
    return buf.getvalue()


def df_to_csv_bytes(df: pd.DataFrame) -> bytes:
    return df.to_csv(index=False).encode("utf-8-sig")


def _first_numeric_total(df: pd.DataFrame, candidates: list[str]):
    """Return (column_name, total) for the first matching numeric column."""
    for col in candidates:
        if col not in df.columns:
            continue
        series = pd.to_numeric(
            df[col].astype(str).str.replace(r"[^0-9.\-]", "", regex=True),
            errors="coerce",
        )
        if series.notna().any():
            return col, float(series.fillna(0).sum())
    return None, None


st.set_page_config(page_title="Invoice PDF Extractor", page_icon="📄", layout="wide")
check_password()

st.title("📄 Invoice PDF Extractor")
st.caption("Upload PDF invoice, pilih publisher, lalu extract ke tabel / XLSX / CSV.")

publisher = st.selectbox(
    "Publisher / Format",
    options=list(PUBLISHERS.keys()),
    format_func=lambda k: PUBLISHERS[k]["label"],
)

pub = PUBLISHERS[publisher]
script_path: Path = pub["path"]

uploaded = st.file_uploader("Upload PDF invoice", type=["pdf"], accept_multiple_files=False)
if script_path.exists():
    st.caption(f"Script: `{script_path.relative_to(ROOT)}` · PDF diproses sementara dan tidak disimpan permanen oleh app.")
else:
    st.error(f"Script tidak ditemukan: `{script_path.relative_to(ROOT)}`", icon="❌")

extract_clicked = st.button("Extract", type="primary", disabled=uploaded is None or not script_path.exists())

if extract_clicked and uploaded is not None:
    with st.spinner(f"Extracting {uploaded.name} dengan {publisher}..."):
        # Write upload to a temp file because extractors expect a file path.
        suffix = Path(uploaded.name).suffix or ".pdf"
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
            tmp.write(uploaded.getbuffer())
            tmp_path = Path(tmp.name)
        try:
            mod = load_extractor(pub["module"], script_path)
            if not hasattr(mod, "extract_rows_from_pdf"):
                st.error(f"Script {script_path.name} tidak punya fungsi `extract_rows_from_pdf(pdf_path)`.")
                st.stop()
            rows = mod.extract_rows_from_pdf(tmp_path)
        except Exception as e:
            st.exception(e)
            st.stop()
        finally:
            try:
                tmp_path.unlink(missing_ok=True)
            except Exception:
                pass

    if not rows:
        st.warning("Tidak ada baris ter-extract. Cek apakah PDF sesuai publisher/format yang dipilih.")
        st.stop()

    df = rows_to_dataframe(rows)
    st.success(f"Berhasil extract **{len(df)}** baris dari `{uploaded.name}` ({publisher}).")

    qty_col, qty_total = _first_numeric_total(df, ["qty", "qty_shp", "qty_ord"])
    amt_col, amt_total = _first_numeric_total(
        df, ["line_total", "nett_amount", "amount", "total", "unit_price", "price", "list_price"]
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Rows", len(df))
    m2.metric("Columns", len(df.columns))
    m3.metric(f"Total Qty{f' ({qty_col})' if qty_col else ''}", f"{qty_total:,.0f}" if qty_total is not None else "—")
    m4.metric(f"Total Amount{f' ({amt_col})' if amt_col else ''}", f"{amt_total:,.2f}" if amt_total is not None else "—")

    st.dataframe(df, use_container_width=True, hide_index=True)

    # Downloads
    base_name = Path(uploaded.name).stem
    xlsx_bytes = df_to_xlsx_bytes(df, sheet_name=publisher.replace(" ", ""))
    csv_bytes = df_to_csv_bytes(df)

    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            "⬇️ Download XLSX",
            data=xlsx_bytes,
            file_name=f"{base_name}_{publisher.replace(' ', '_').lower()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with d2:
        st.download_button(
            "⬇️ Download CSV",
            data=csv_bytes,
            file_name=f"{base_name}_{publisher.replace(' ', '_').lower()}.csv",
            mime="text/csv",
            use_container_width=True,
        )

elif uploaded is None:
    st.info("Upload satu PDF invoice untuk mulai.")
