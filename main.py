import os
import re
import pandas as pd
import streamlit as st
from io import BytesIO
from dotenv import load_dotenv

# =========================
# App Config
# =========================
st.set_page_config(page_title="Asisten Data Order", page_icon="📊", layout="wide")

# Load environment variables
load_dotenv()

# =========================
# Constants & Helpers
# =========================
EXCEL_BASENAME = "data_order_final_project"
AM_LIST = [
    "Amalia Fadilla", "Anggi Anggraeni", "Anshari Nevin Ramadhan", "Ardiansyah",
    "Asma Hanifah", "Cynthia Dewi Imelia", "Frisha Zanzetta", "Galih Octavianto",
    "Irma Alinda Kusnandi", "Kasriyadi Nur", "Macha", "Maria Magdalena",
    "Regina Lenggogeni", "Salman Alfarisi H", "Saphira Diella Varianty",
    "Susilo Irawan", "Veta Dewi Shinta Nawang Sari", "Wilda Herlina Nur Sahid",
    "Yanuar Ega Ariska", "Yasmin Zahra Qisthi",
]
SUMBER_LIST = ["ALL", "AO", "EDK", "SODOMORO"]

EXPECTED_COLUMNS = [
    "Nama AM", "Sumber Data", "Nama CC", "SID", "Order ID",
    "Jenis Order", "Nama Produk", "Nama Kontrak", "Milestone Order", "Progress Order"
]

ORDER_KEYWORDS = ["order", "am", "sid", "produk", "kontrak", "milestone", "progress"]

# =========================
# Load Gemini (google-generativeai)
# =========================
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
try:
    import google.generativeai as genai
    genai.configure(api_key=GEMINI_API_KEY)
    GEMINI_MODEL = genai.GenerativeModel("gemini-1.5-flash")
except Exception:
    GEMINI_MODEL = None

def llm_reply(prompt: str) -> str:
    sys_instr = (
        "Kamu adalah asisten ramah yang membantu user menanyakan data order. "
        "Jika pertanyaan terkait data tidak jelas, minta format contoh. "
        "Gunakan bahasa Indonesia natural dan singkat."
    )
    if GEMINI_MODEL is None:
        return (
            "Halo! Aku siap bantu. Untuk menampilkan data, coba ketik seperti: "
            "*Tampilkan Order AO milik Cynthia Dewi Imelia* atau gunakan filter di sidebar."
        )
    try:
        res = GEMINI_MODEL.generate_content([
            {"role": "user", "parts": prompt},
            {"role": "model", "parts": sys_instr},
        ])
        return (res.text or "Baik, ada yang bisa kubantu?").strip()
    except Exception as e:
        return f"(LLM tidak tersedia: {e})"

# =========================
# Data Loading
# =========================
@st.cache_data(show_spinner=True)
def load_orders() -> pd.DataFrame:
    candidates = [
        f"{EXCEL_BASENAME}.xlsx",
        f"{EXCEL_BASENAME}.xls",
        f"{EXCEL_BASENAME}.csv",
    ]
    filepath = None
    for p in candidates:
        if os.path.exists(p):
            filepath = p
            break
    if filepath is None:
        raise FileNotFoundError(
            "File tidak ditemukan. Pastikan file 'data_order_final_project.xlsx' (atau .xls/.csv) ada di folder yang sama dengan main.py"
        )
    if filepath.endswith(".csv"):
        df = pd.read_csv(filepath)
    else:
        df = pd.read_excel(filepath, engine="openpyxl")
    df.columns = [c.strip() for c in df.columns]
    missing = [c for c in EXPECTED_COLUMNS if c not in df.columns]
    if missing:
        st.warning(
            "Kolom tidak lengkap di file. Ditemukan kolom: " + ", ".join(df.columns)
        )
    for col in ["Nama AM", "Sumber Data"]:
        if col in df.columns:
            df[col] = df[col].astype(str)
    return df

# =========================
# Query Parsing
# =========================
ALIAS_SUMBER = {
    "ao": "AO",
    "edk": "EDK",
    "sodomoro": "SODOMORO",
}

def parse_user_query(text: str):
    t = text.lower()
    sumber = None
    for key, val in ALIAS_SUMBER.items():
        if re.search(rf"\b{re.escape(key)}\b", t):
            sumber = val
            break
    found_am = None
    for am in AM_LIST:
        if am.lower() in t:
            found_am = am
            break
    return found_am, sumber

def is_order_question(text: str) -> bool:
    t = text.lower()
    return any(k in t for k in ORDER_KEYWORDS)

# =========================
# Filtering Logic
# =========================
def filter_df(df: pd.DataFrame, am: str | None, sumber: str | None) -> pd.DataFrame:
    out = df.copy()
    if am and "Nama AM" in out.columns:
        out = out[out["Nama AM"].str.lower() == am.lower()]
    if sumber and sumber != "ALL" and "Sumber Data" in out.columns:
        out = out[out["Sumber Data"].str.strip().str.upper() == sumber.upper()]
    return out

def df_to_excel_bytes(df: pd.DataFrame) -> bytes:
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Hasil Query")
    bio.seek(0)
    return bio.read()

# =========================
# UI State
# =========================
if "messages" not in st.session_state:
    st.session_state.messages = []
    st.session_state.messages.append({
        "role": "assistant",
        "type": "text",
        "content": (
            "👋 Halo! Saya asisten data order.\n\n"
            "Kamu bisa:\n"
            "- Mengetik pertanyaan di sini, misalnya: *'Tampilkan data order AM Andi dari sumber internal'*\n"
            "- Atau gunakan **filter di sidebar** (Nama AM, Sumber Data), lalu klik tombol **Search** untuk menampilkan data\n"
            "- Setelah data muncul, kamu bisa klik tombol ⬇️ **Download** untuk menyimpan hasil query ke Excel."
        )
    })

try:
    df_orders = load_orders()
except Exception as e:
    st.error(str(e))
    st.stop()

# =========================
# Sidebar Filters
# =========================
st.sidebar.header("🔎 Filter Data")
sel_am = st.sidebar.selectbox("Nama AM", options=["(Semua)"] + AM_LIST, index=0)
sel_sumber = st.sidebar.selectbox("Sumber Data", options=SUMBER_LIST, index=0)
search_clicked = st.sidebar.button("Search", use_container_width=True)

if search_clicked:
    am_val = None if sel_am == "(Semua)" else sel_am
    sumber_val = None if sel_sumber == "ALL" else sel_sumber
    result = filter_df(df_orders, am_val, sumber_val)
    if result.empty:
        st.session_state.messages.append({
            "role": "assistant",
            "type": "text",
            "content": llm_reply(
                f"Tidak ditemukan data untuk AM={am_val or 'Semua'}, Sumber={sumber_val or 'ALL'}."
            ),
        })
    else:
        st.session_state.messages.append({
            "role": "assistant",
            "type": "table",
            "content": {
                "title": f"Hasil: {len(result)} baris",
                "data": result.to_dict(orient="records"),
            },
        })
    st.rerun()

# =========================
# Chat Area
# =========================
st.title("📊 Asisten Data Order — DPS FWS")

prompt = st.chat_input("Ketik pertanyaanmu… contoh: Tampilkan Order AO milik Cynthia Dewi Imelia")
if prompt:
    st.session_state.messages.append({"role": "user", "type": "text", "content": prompt})
    if is_order_question(prompt):
        am, sumber = parse_user_query(prompt)
        if am or sumber:
            result = filter_df(df_orders, am, sumber)
            if not result.empty:
                st.session_state.messages.append({
                    "role": "assistant",
                    "type": "table",
                    "content": {
                        "title": f"Hasil untuk AM={am or 'Semua'}, Sumber={sumber or 'ALL'} — {len(result)} baris",
                        "data": result.to_dict(orient="records"),
                    },
                })
            else:
                st.session_state.messages.append({
                    "role": "assistant",
                    "type": "text",
                    "content": llm_reply(
                        f"Tidak ada data untuk AM={am or 'Semua'}, Sumber={sumber or 'ALL'}."
                    ),
                })
        else:
            reply = llm_reply(prompt)
            st.session_state.messages.append({"role": "assistant", "type": "text", "content": reply})
    else:
        st.session_state.messages.append({
            "role": "assistant",
            "type": "text",
            "content": "Maaf, saya hanya bisa membantu pertanyaan terkait data order.",
        })
    st.rerun()

for i, msg in enumerate(st.session_state.messages):
    with st.chat_message(msg.get("role", "assistant"), avatar="🤖" if msg.get("role")=="assistant" else None):
        if msg.get("type") == "table":
            payload = msg["content"]
            df_show = pd.DataFrame(payload["data"]) if payload else pd.DataFrame()
            st.markdown(f"**{payload.get('title', 'Hasil')}**")
            st.dataframe(df_show, use_container_width=True, height=320)
            if not df_show.empty:
                xbytes = df_to_excel_bytes(df_show)
                st.download_button(
                    label="⬇️ Download hasil ke Excel",
                    data=xbytes,
                    file_name="hasil_query.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"dl_{i}",
                )
        else:
            st.markdown(msg.get("content", ""))

st.caption(
    "Tip: Kamu bisa memakai sidebar untuk filter cepat, atau ketik seperti 'Tampilkan Order AO milik Cynthia Dewi Imelia'."
)