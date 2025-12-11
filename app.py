import streamlit as st
import pandas as pd
import re
import html
import math
from bs4 import BeautifulSoup
from io import BytesIO
from typing import Any

# ===================== 🎨 THEME (BRANCO + LARANJA) =====================
st.set_page_config(page_title="Removedor Total de HTML/CSS", page_icon="🧹", layout="wide")
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
:root{
  --accent:#F57C00; --accent-dark:#E65100; --bg:#FFFFFF;
  --text:#212121; --muted:#757575; --border:#E0E0E0; --success:#2E7D32;
}
html,body,[class^="stApp"]{background:var(--bg); color:var(--text); font-family:'Inter',sans-serif;}
h1{color:var(--accent); font-weight:700; text-align:center;}
.stButton>button{background:var(--accent); color:#fff; font-weight:600; border:none; border-radius:8px; padding:.6rem 1.2rem;}
.stButton>button:hover{background:var(--accent-dark);}
.stDownloadButton>button{background:var(--success)!important; color:#fff!important; border:none; border-radius:8px; font-weight:600;}
[data-testid="stDataFrame"]{border:1px solid var(--border); border-radius:8px;}
section[data-testid="stFileUploader"]{border:2px dashed var(--accent); background:#FFF8F3; border-radius:8px; padding:1rem;}
</style>
""", unsafe_allow_html=True)

st.title("🧹 Removedor Total de HTML e CSS")

uploaded = st.file_uploader("📤 Envie o arquivo Excel (.xlsx):", type=["xlsx"])

# ===================== ⚙️ REGEX =====================
RE_HTML_TAG   = re.compile(r"<[^>]+>")
RE_ENTITIES   = re.compile(r"&[a-zA-Z#0-9]+;")
RE_STYLE_TAG  = re.compile(r"<style[\s\S]*?>[\s\S]*?</style>", flags=re.I)
RE_CSS_BLOCK  = re.compile(r"\{[^{}]*:[^{};]+;[^{}]*\}")

# ===================== 🔧 FUNÇÕES AUXILIARES =====================
def is_nan(x: Any) -> bool:
    """Detecta valores nulos de forma segura."""
    return x is None or (isinstance(x, float) and math.isnan(x))

def to_str(x: Any) -> str:
    """Converte tudo para string com segurança."""
    if is_nan(x):
        return ""
    return str(x)

def deep_unescape(s: str, rounds: int = 5) -> str:
    """Decodifica entidades HTML várias vezes."""
    prev = s
    for _ in range(rounds):
        cur = html.unescape(prev)
        if cur == prev: break
        prev = cur
    return prev

# ===================== 🧽 LIMPEZA DE HTML/CSS =====================
def clean_html_css(raw: Any) -> str:
    """Remove HTML, CSS, entidades e normaliza texto."""
    s = to_str(raw).replace("\u00A0"," ").strip()
    if not s:
        return s

    s = deep_unescape(s)
    s = RE_STYLE_TAG.sub(" ", s)
    s = RE_CSS_BLOCK.sub(" ", s)

    soup = BeautifulSoup(s, "html.parser")
    text = soup.get_text(separator=" ", strip=True)

    text = RE_HTML_TAG.sub(" ", text)
    text = RE_ENTITIES.sub(" ", text)

    # Espaço após pontuação colada em letra
    text = re.sub(r"([.,!?;])([A-Za-zÀ-ÿ])", r"\1 \2", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text

# ===================== 🧠 TRATAMENTO SEMÂNTICO =====================
def smart_spacing(text: str) -> str:
    """
    Corrige colagens e insere espaços entre rótulos e frases.
    Exemplo:
      'Queixa principal:Ptose mamariaGestaçõesNãoAlergia medicamentosa ?Não'
      -> 'Queixa principal: Ptose mamaria Gestações Não Alergia medicamentosa ? Não'
    """
    if not text:
        return text

    # 1️⃣ Espaço após ':' e '?'
    text = re.sub(r":\s*", ": ", text)
    text = re.sub(r"\?\s*", "? ", text)

    # 2️⃣ Espaço entre blocos colados (ex: mamariaGestações → mamaria Gestações)
    text = re.sub(r"(?<=[a-záéíóúãõç])(?=[A-ZÁÉÍÓÚÂÊÔÃÕÇ0-9])", " ", text)

    # 3️⃣ Espaço antes de novo rótulo (Maiúscula + ':')
    text = re.sub(r"(?<=\S)(?=[A-ZÁÉÍÓÚÂÊÔÃÕÇ][a-zà-ÿ\s]{0,20}:)", " ", text)

    # 4️⃣ Espaço entre letra e número
    text = re.sub(r"([A-Za-zÀ-ÿ])(\d)", r"\1 \2", text)
    text = re.sub(r"(\d)([A-Za-zÀ-ÿ])", r"\1 \2", text)

    # 5️⃣ Remove espaços duplicados
    text = re.sub(r"\s+", " ", text).strip()

    return text

def clean_and_polish_cell(raw: Any) -> Any:
    """Aplica toda a pipeline de limpeza + formatação semântica."""
    if is_nan(raw):
        return raw
    txt = clean_html_css(raw)
    txt = smart_spacing(txt)
    return txt

def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Aplica a limpeza e formatação em todas as colunas."""
    out = df.copy()
    for col in out.columns:
        out[col] = out[col].map(lambda v: clean_and_polish_cell(v))
    return out

# ===================== 🚀 APP STREAMLIT =====================
if uploaded:
    try:
        df = pd.read_excel(uploaded)
        st.success("✅ Arquivo carregado com sucesso!")

        tab1, tab2 = st.tabs(["📄 Original", "🧽 Limpeza"])
        with tab1:
            st.dataframe(df.head(20), use_container_width=True)

        with tab2:
            if st.button("🚀 Limpar e formatar"):
                df_clean = clean_dataframe(df)

                st.subheader("🧾 Prévia após tratamento")
                st.dataframe(df_clean.head(20), use_container_width=True)

                # Exportações
                xlsx_buf = BytesIO()
                df_clean.to_excel(xlsx_buf, index=False)
                xlsx_buf.seek(0)
                st.download_button(
                    "⬇️ Baixar Excel limpo (.xlsx)",
                    data=xlsx_buf,
                    file_name="planilha_tratada.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

                csv_bytes = df_clean.to_csv(index=False).encode("utf-8-sig")
                st.download_button(
                    "⬇️ Baixar CSV limpo (.csv)",
                    data=csv_bytes,
                    file_name="planilha_tratada.csv",
                    mime="text/csv",
                )

    except Exception as e:
        st.error(f"❌ Erro ao processar: {e}")
else:
    st.info("☝️ Envie um arquivo `.xlsx` para começar.")
