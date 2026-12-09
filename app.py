from pathlib import Path

import pandas as pd
import streamlit as st


BASE_DIR = Path(__file__).resolve().parent
ARQUIVO_DADOS = BASE_DIR / "data" / "vendas.csv"
COLUNAS_NECESSARIAS = {"order_date", "sales", "profit", "quantity", "category", "region", "sub_category"}


@st.cache_data
def carregar_vendas(caminho: str) -> pd.DataFrame:
    """Carrega e prepara o CSV de vendas para os filtros e grÃ¡ficos."""
    try:
        dados = pd.read_csv(caminho, encoding="cp1252")
    except UnicodeDecodeError:
        dados = pd.read_csv(caminho, encoding="utf-8-sig")

    dados.columns = (
        dados.columns.str.strip()
        .str.lower()
        .str.replace(r"\s+", "_", regex=True)
        .str.replace("-", "_", regex=False)
    )
    faltantes = COLUNAS_NECESSARIAS - set(dados.columns)
    if faltantes:
        raise ValueError("Colunas nÃ£o encontradas: " + ", ".join(sorted(faltantes)))

    dados["order_date"] = pd.to_datetime(dados["order_date"], errors="coerce")
    for coluna in ("sales", "profit", "quantity"):
        dados[coluna] = pd.to_numeric(dados[coluna], errors="coerce")
    dados = dados.dropna(subset=["order_date", "sales", "profit", "quantity"])
    dados["periodo"] = dados["order_date"].dt.to_period("M").dt.to_timestamp()
    return dados


def dinheiro(valor: float) -> str:
    return f"US$ {valor:,.2f}"


st.set_page_config(page_title="AnÃ¡lise de Vendas", page_icon="ðŸ“Š", layout="wide")
st.title("ðŸ“Š AnÃ¡lise de Vendas")
st.caption("Painel interativo baseado no conjunto pÃºblico Superstore (vendas histÃ³ricas dos EUA).")

if not ARQUIVO_DADOS.exists():
    st.error(f"NÃ£o encontrei o arquivo `{ARQUIVO_DADOS.name}` na pasta do projeto.")
    st.stop()

try:
    vendas = carregar_vendas(str(ARQUIVO_DADOS))
except (ValueError, pd.errors.ParserError) as erro:
    st.error(f"NÃ£o consegui preparar o CSV: {erro}")
    st.stop()

if vendas.empty:
    st.error("O arquivo nÃ£o tem linhas vÃ¡lidas para anÃ¡lise.")
    st.stop()

with st.sidebar:
    st.header("Filtros")
    data_min = vendas["order_date"].min().date()
    data_max = vendas["order_date"].max().date()
    periodo = st.date_input("PerÃ­odo do pedido", value=(data_min, data_max), min_value=data_min, max_value=data_max)
    categorias = st.multiselect("Categoria", sorted(vendas["category"].dropna().unique()), default=sorted(vendas["category"].dropna().unique()))
    regioes = st.multiselect("RegiÃ£o", sorted(vendas["region"].dropna().unique()), default=sorted(vendas["region"].dropna().unique()))

if isinstance(periodo, tuple) and len(periodo) == 2:
    inicio, fim = pd.Timestamp(periodo[0]), pd.Timestamp(periodo[1]) + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1)
    filtradas = vendas[vendas["order_date"].between(inicio, fim)]
else:
    filtradas = vendas.copy()
filtradas = filtradas[filtradas["category"].isin(categorias) & filtradas["region"].isin(regioes)]

if filtradas.empty:
    st.info("Nenhuma venda corresponde aos filtros selecionados.")
    st.stop()

receita = filtradas["sales"].sum()
lucro = filtradas["profit"].sum()
margem = (lucro / receita * 100) if receita else 0
clientes = filtradas["customer_id"].nunique() if "customer_id" in filtradas else None

colunas = st.columns(4)
colunas[0].metric("Vendas", dinheiro(receita))
colunas[1].metric("Lucro", dinheiro(lucro))
colunas[2].metric("Margem", f"{margem:.1f}%")
colunas[3].metric("Pedidos", f"{filtradas['order_id'].nunique():,}" if "order_id" in filtradas else f"{len(filtradas):,}")
if clientes is not None:
    st.caption(f"Clientes distintos no perÃ­odo: {clientes:,} Â· Unidades vendidas: {filtradas['quantity'].sum():,.0f}")

esquerda, direita = st.columns(2)
with esquerda:
    st.subheader("Vendas por mÃªs")
    mensal = filtradas.groupby("periodo")["sales"].sum().sort_index()
    st.line_chart(mensal, y_label="Vendas (US$)")
with direita:
    st.subheader("Vendas por categoria")
    categoria = filtradas.groupby("category")["sales"].sum().sort_values(ascending=False)
    st.bar_chart(categoria, y_label="Vendas (US$)")

esquerda, direita = st.columns(2)
with esquerda:
    st.subheader("Lucro por regiÃ£o")
    lucro_regiao = filtradas.groupby("region")["profit"].sum().sort_values(ascending=False)
    st.bar_chart(lucro_regiao, y_label="Lucro (US$)")
with direita:
    st.subheader("Subcategorias com maior venda")
    melhores = filtradas.groupby("sub_category")["sales"].sum().nlargest(10).sort_values()
    st.bar_chart(melhores, y_label="Vendas (US$)")

st.subheader("Resumo por categoria")
resumo = filtradas.groupby("category", as_index=False).agg(vendas=("sales", "sum"), lucro=("profit", "sum"), unidades=("quantity", "sum"))
resumo["margem"] = resumo["lucro"].div(resumo["vendas"].where(resumo["vendas"] != 0)).fillna(0)
st.dataframe(
    resumo.sort_values("vendas", ascending=False),
    use_container_width=True,
    hide_index=True,
    column_config={
        "vendas": st.column_config.NumberColumn("Vendas", format="$ %.2f"),
        "lucro": st.column_config.NumberColumn("Lucro", format="$ %.2f"),
        "unidades": st.column_config.NumberColumn("Unidades", format="%d"),
        "margem": st.column_config.ProgressColumn("Margem", format="%.1%", min_value=-1, max_value=1),
    },
)
with st.expander("Ver registros filtrados"):
    st.dataframe(filtradas, use_container_width=True, hide_index=True)

st.caption("Os valores estÃ£o em dÃ³lares americanos (US$), conforme a fonte. Este conjunto Ã© histÃ³rico e serve para estudo; substitua vendas.csv por dados autorizados da sua loja para analisar o negÃ³cio real.")

