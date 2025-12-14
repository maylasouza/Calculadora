
import datetime
import re
import ast
import operator as op
import pandas as pd
import openpyxl
import streamlit as st

EXCEL_PATH = "meds.xlsx"
SHEET_NAME = None  # None = first sheet

# ----------------------------
# Safe formula evaluator (subset)
# Supports: =G3*0.1/3 and =IF(G3>20, 5, G3*0.2)
# ----------------------------
_ALLOWED_OPS = {
    ast.Add: op.add, ast.Sub: op.sub, ast.Mult: op.mul, ast.Div: op.truediv,
    ast.USub: op.neg, ast.UAdd: op.pos,
}
_ALLOWED_CMPS = {
    ast.Gt: op.gt, ast.Lt: op.lt, ast.GtE: op.ge, ast.LtE: op.le, ast.Eq: op.eq, ast.NotEq: op.ne
}

def _safe_eval_expr(expr: str):
    node = ast.parse(expr, mode="eval")

    def _eval(n):
        if isinstance(n, ast.Expression):
            return _eval(n.body)
        if isinstance(n, ast.Constant):
            if isinstance(n.value, (int, float)):
                return float(n.value)
            raise ValueError("Constant not allowed")
        if isinstance(n, ast.UnaryOp) and type(n.op) in _ALLOWED_OPS:
            return _ALLOWED_OPS[type(n.op)](_eval(n.operand))
        if isinstance(n, ast.BinOp) and type(n.op) in _ALLOWED_OPS:
            return _ALLOWED_OPS[type(n.op)](_eval(n.left), _eval(n.right))
        if isinstance(n, ast.Compare):
            if len(n.ops) != 1 or len(n.comparators) != 1:
                raise ValueError("Only single comparisons supported")
            op_fn = _ALLOWED_CMPS.get(type(n.ops[0]))
            if op_fn is None:
                raise ValueError("Comparison op not allowed")
            return bool(op_fn(_eval(n.left), _eval(n.comparators[0])))
        raise ValueError(f"Unsupported expression: {type(n).__name__}")

    return _eval(node)

def _split_top_level_commas(s: str):
    parts, depth, start = [], 0, 0
    for i, ch in enumerate(s):
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        elif ch == "," and depth == 0:
            parts.append(s[start:i].strip())
            start = i + 1
    parts.append(s[start:].strip())
    return parts

def eval_excel_formula(formula, weight_kg: float):
    if formula is None:
        return None
    if isinstance(formula, (int, float)):
        return float(formula)
    if not isinstance(formula, str):
        return None

    f = formula.strip()
    if f.startswith("="):
        f = f[1:].strip()

    # Replace cell reference for weight (G3 in your sheet)
    f = f.replace("G3", str(float(weight_kg)))

    # Excel IF
    if f.upper().startswith("IF(") and f.endswith(")"):
        inner = f[3:-1]
        cond_s, true_s, false_s = _split_top_level_commas(inner)
        cond = _safe_eval_expr(cond_s)
        return eval_excel_formula(true_s, weight_kg) if cond else eval_excel_formula(false_s, weight_kg)

    # Numeric literal
    try:
        return float(f)
    except Exception:
        pass

    # Arithmetic expression
    return float(_safe_eval_expr(f))

@st.cache_data(show_spinner=False)
def load_table(excel_path: str):
    wb = openpyxl.load_workbook(excel_path, data_only=False)
    ws = wb[SHEET_NAME] if SHEET_NAME else wb[wb.sheetnames[0]]

    # Header is at row 5 in the provided file
    records = []
    for r in range(6, ws.max_row + 1):
        code = ws.cell(r, 1).value
        med  = ws.cell(r, 2).value
        if med is None:
            continue

        records.append({
            "Código": code,
            "Medicamento": med,
            "Apresentação": ws.cell(r, 3).value,
            "Via": ws.cell(r, 4).value,
            "Dose": ws.cell(r, 5).value,
            "Prep/Diluição": ws.cell(r, 6).value,
            "Fórmula_volume": ws.cell(r, 7).value,
            "Dose máxima (mL)": ws.cell(r, 8).value,
        })

    df = pd.DataFrame(records)
    return df

# ----------------------------
# UI
# ----------------------------
st.set_page_config(page_title="Calculadora de Medicamentos", layout="wide")

st.title("Calculadora de Medicamentos (baseada na sua planilha)")

st.warning(
    "Atenção: ferramenta de apoio. Sempre confira a dose, concentração e protocolo institucional antes de administrar."
)

with st.sidebar:
    st.header("Paciente")
    nome = st.text_input("Nome", value="")
    peso = st.number_input("Peso (kg)", min_value=0.1, value=18.0, step=0.1)
    data = st.date_input("Data", value=datetime.date.today())

df = load_table(EXCEL_PATH).copy()

# Compute volume
df["Volume da solução (mL)"] = df["Fórmula_volume"].apply(lambda f: eval_excel_formula(f, peso))

# Basic filters
col1, col2, col3 = st.columns([2,1,1])
with col1:
    q = st.text_input("Buscar medicamento / apresentação / via", value="")
with col2:
    vias = sorted([v for v in df["Via"].dropna().unique()])
    via_sel = st.multiselect("Via", options=vias, default=vias)
with col3:
    st.caption("Paciente / peso aparecem no topo da tabela.")
    st.write(f"**{nome or 'Paciente'}** — **{peso:.1f} kg** — {data.strftime('%d/%m/%Y')}")

filt = df["Via"].isin(via_sel)
if q.strip():
    qq = q.strip().lower()
    filt = filt & (
        df["Medicamento"].astype(str).str.lower().str.contains(qq)
        | df["Apresentação"].astype(str).str.lower().str.contains(qq)
        | df["Dose"].astype(str).str.lower().str.contains(qq)
        | df["Prep/Diluição"].astype(str).str.lower().str.contains(qq)
    )
view = df.loc[filt, ["Código","Medicamento","Apresentação","Via","Dose","Prep/Diluição","Volume da solução (mL)","Dose máxima (mL)"]].copy()

# Nice rounding
view["Volume da solução (mL)"] = view["Volume da solução (mL)"].map(lambda x: None if x is None else round(float(x), 3))

st.dataframe(view, use_container_width=True, hide_index=True)

st.divider()
st.subheader("Detalhe rápido")
opt = st.selectbox("Escolha um medicamento para ver detalhes", options=["(nenhum)"] + view["Medicamento"].astype(str).tolist())
if opt != "(nenhum)":
    row = df[df["Medicamento"].astype(str) == opt].iloc[0]
    st.markdown(f"### {row['Medicamento']}")
    st.write(f"**Apresentação:** {row['Apresentação']}")
    st.write(f"**Via:** {row['Via']}")
    st.write(f"**Dose:** {row['Dose']}")
    st.write(f"**Preparo/Diluição:** {row['Prep/Diluição']}")
    vol = eval_excel_formula(row["Fórmula_volume"], peso)
    st.success(f"Volume calculado para {peso:.1f} kg: **{vol:.3f} mL**")

# Download
st.download_button(
    "Baixar tabela filtrada (CSV)",
    data=view.to_csv(index=False).encode("utf-8"),
    file_name="medicamentos_calculados.csv",
    mime="text/csv",
)
