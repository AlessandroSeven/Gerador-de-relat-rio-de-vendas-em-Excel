from pathlib import Path

import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE_DIR = Path(__file__).resolve().parent
ARQUIVO_DADOS = BASE_DIR / "data" / "vendas.csv"
ARQUIVO_RELATORIO = BASE_DIR / "relatorios" / "relatorio_vendas_final.xlsx"

ABAS_TABELAS = {
    "Por Categoria": "TabelaPorCategoria",
    "Por Região": "TabelaPorRegiao",
    "Por Mês": "TabelaPorMes",
    "Top Clientes": "TabelaTopClientes",
    "Dados": "TabelaDados",
}
COLUNAS_TOTAIS = {
    "Por Categoria": ["sales", "profit"],
    "Por Região": ["sales"],
    "Por Mês": ["sales"],
    "Top Clientes": ["sales"],
    "Dados": ["sales", "quantity", "profit"],
}


def carregar_dados(caminho: Path = ARQUIVO_DADOS) -> pd.DataFrame:
    """Lê o CSV e padroniza os nomes das colunas."""
    dados = pd.read_csv(caminho, encoding="cp1252")
    dados.columns = (
        dados.columns.str.strip()
        .str.lower()
        .str.replace(r"\s+", "_", regex=True)
        .str.replace("-", "_", regex=False)
    )
    return dados


def preparar_dados(dados: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Converte datas, cria ano e mês e conta duplicatas sem row_id."""
    dados = dados.copy()
    dados["order_date"] = pd.to_datetime(
        dados["order_date"], format="%m/%d/%Y"
    )
    dados["ship_date"] = pd.to_datetime(
        dados["ship_date"], format="%m/%d/%Y"
    )
    dados["ano"] = dados["order_date"].dt.year
    dados["mes"] = dados["order_date"].dt.month
    duplicados = int(
        dados.duplicated(subset=dados.columns.drop("row_id")).sum()
    )
    return dados, duplicados


def gerar_resumos(dados: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Monta as quatro tabelas de análise sem arredondar os subtotais."""
    dados["periodo"] = dados["order_date"].dt.strftime("%Y-%m")
    por_categoria = (
        dados.groupby("category", as_index=False)[["sales", "profit"]]
        .sum()
        .sort_values("sales", ascending=False)
    )
    por_regiao = (
        dados.groupby("region", as_index=False)["sales"]
        .sum()
        .sort_values("sales", ascending=False)
    )
    por_mes = (
        dados.groupby(["ano", "mes", "periodo"], as_index=False)["sales"]
        .sum()
        .sort_values(["ano", "mes"])
    )
    top_clientes = (
        dados.groupby(["customer_id", "customer_name"], as_index=False)["sales"]
        .sum()
        .nlargest(10, "sales")
        .reset_index(drop=True)
    )
    return {
        "Por Categoria": por_categoria,
        "Por Região": por_regiao,
        "Por Mês": por_mes,
        "Top Clientes": top_clientes,
        "Dados": dados,
    }


def formatar_cabecalho(planilha) -> None:
    """Aplica estilo consistente ao cabeçalho da planilha."""
    for celula in planilha[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill(fill_type="solid", fgColor="1F4E78")
        celula.alignment = Alignment(horizontal="center")


def ajustar_larguras(planilha, limite: int = 40) -> None:
    """Ajusta a largura das colunas ao conteúdo, respeitando um limite."""
    for coluna in planilha.iter_cols():
        maior = max(
            (len(str(celula.value)) for celula in coluna if celula.value is not None),
            default=0,
        )
        letra = get_column_letter(coluna[0].column)
        planilha.column_dimensions[letra].width = min(max(maior + 2, 12), limite)


def formatar_colunas(planilha, nomes: list[str], formato: str) -> None:
    """Aplica formato numérico às colunas cujos cabeçalhos correspondem."""
    cabecalhos = [celula.value for celula in planilha[1]]
    for nome in nomes:
        if nome in cabecalhos:
            indice = cabecalhos.index(nome) + 1
            for linha in planilha.iter_rows(
                min_row=2, min_col=indice, max_col=indice
            ):
                linha[0].number_format = formato


def adicionar_total(planilha, nome_aba: str, linha_final_dados: int) -> None:
    """Escreve uma linha Total fora da tabela, com fórmulas SUM."""
    linha_total = linha_final_dados + 1
    planilha.cell(row=linha_total, column=1, value="Total")
    cabecalhos = [celula.value for celula in planilha[1]]

    for nome_coluna in COLUNAS_TOTAIS[nome_aba]:
        indice = cabecalhos.index(nome_coluna) + 1
        letra = get_column_letter(indice)
        celula = planilha.cell(row=linha_total, column=indice)
        celula.value = f"=SUM({letra}2:{letra}{linha_final_dados})"
        if nome_coluna in ["sales", "profit"]:
            celula.number_format = "$#,##0.00"

    if nome_aba == "Por Categoria":
        indice_sales = cabecalhos.index("sales") + 1
        indice_profit = cabecalhos.index("profit") + 1
        indice_margem = cabecalhos.index("Margem") + 1
        letra_sales = get_column_letter(indice_sales)
        letra_profit = get_column_letter(indice_profit)
        celula_margem = planilha.cell(row=linha_total, column=indice_margem)
        celula_margem.value = f"={letra_profit}{linha_total}/{letra_sales}{linha_total}"
        celula_margem.number_format = "0.00%"

    borda_superior = Border(top=Side(style="thin", color="000000"))
    for celula in planilha[linha_total]:
        celula.font = Font(bold=True)
        celula.border = borda_superior


def adicionar_graficos(planilhas: dict) -> None:
    """Adiciona gráficos usando somente as linhas cobertas pelas tabelas."""
    ws = planilhas["Por Categoria"]
    _, primeira_linha, _, ultima_linha = range_boundaries(
        ws.tables[ABAS_TABELAS["Por Categoria"]].ref
    )
    cabecalhos = [celula.value for celula in ws[1]]
    grafico = BarChart()
    grafico.type = "col"
    grafico.style = 10
    grafico.title = "Vendas por Categoria"
    grafico.legend = None
    grafico.x_axis.title = "Categoria"
    grafico.y_axis.title = "Vendas ($)"
    grafico.x_axis.delete = False
    grafico.y_axis.delete = False
    grafico.x_axis.title.overlay = False
    grafico.y_axis.title.overlay = False
    grafico.y_axis.scaling.min = 0
    grafico.y_axis.majorUnit = 200000
    grafico.y_axis.numFmt = "$#,##0"
    grafico.layout = Layout(
        manualLayout=ManualLayout(
            layoutTarget="inner", xMode="factor", yMode="factor",
            x=0.14, y=0.08, w=0.82, h=0.68,
        )
    )
    grafico.add_data(
        Reference(
            ws, min_col=cabecalhos.index("sales") + 1,
            min_row=primeira_linha, max_row=ultima_linha,
        ),
        titles_from_data=True,
    )
    grafico.set_categories(
        Reference(ws, min_col=1, min_row=primeira_linha + 1, max_row=ultima_linha)
    )
    grafico.height = 14
    grafico.width = 24
    ws.add_chart(grafico, "F2")

    ws = planilhas["Por Mês"]
    _, primeira_linha, _, ultima_linha = range_boundaries(
        ws.tables[ABAS_TABELAS["Por Mês"]].ref
    )
    cabecalhos = [celula.value for celula in ws[1]]
    grafico = LineChart()
    grafico.style = 13
    grafico.title = "Vendas Mensais"
    grafico.legend = None
    grafico.x_axis.title = "Período"
    grafico.y_axis.title = "Vendas ($)"
    grafico.x_axis.delete = False
    grafico.y_axis.delete = False
    grafico.x_axis.title.overlay = False
    grafico.y_axis.title.overlay = False
    grafico.x_axis.tickLblSkip = 3
    grafico.y_axis.scaling.min = 0
    grafico.y_axis.majorUnit = 20000
    grafico.y_axis.numFmt = "$#,##0"
    grafico.layout = Layout(
        manualLayout=ManualLayout(
            layoutTarget="inner", xMode="factor", yMode="factor",
            x=0.14, y=0.08, w=0.84, h=0.60,
        )
    )
    grafico.add_data(
        Reference(
            ws, min_col=cabecalhos.index("sales") + 1,
            min_row=primeira_linha, max_row=ultima_linha,
        ),
        titles_from_data=True,
    )
    grafico.set_categories(
        Reference(
            ws, min_col=cabecalhos.index("periodo") + 1,
            min_row=primeira_linha + 1, max_row=ultima_linha,
        )
    )
    grafico.height = 16
    grafico.width = 24
    ws.add_chart(grafico, "F2")

    ws = planilhas["Por Região"]
    _, primeira_linha, _, ultima_linha = range_boundaries(
        ws.tables[ABAS_TABELAS["Por Região"]].ref
    )
    cabecalhos = [celula.value for celula in ws[1]]
    grafico = BarChart()
    grafico.type = "bar"
    grafico.style = 10
    grafico.title = "Vendas por Região"
    grafico.legend = None
    grafico.x_axis.title = "Região"
    grafico.y_axis.title = "Vendas ($)"
    grafico.x_axis.delete = False
    grafico.y_axis.delete = False
    grafico.x_axis.title.overlay = False
    grafico.y_axis.title.overlay = False
    grafico.y_axis.scaling.min = 0
    grafico.y_axis.majorUnit = 200000
    grafico.y_axis.numFmt = "$#,##0"
    grafico.layout = Layout(
        manualLayout=ManualLayout(
            layoutTarget="inner", xMode="factor", yMode="factor",
            x=0.20, y=0.08, w=0.68, h=0.58,
        )
    )
    grafico.add_data(
        Reference(
            ws, min_col=cabecalhos.index("sales") + 1,
            min_row=primeira_linha, max_row=ultima_linha,
        ),
        titles_from_data=True,
    )
    grafico.set_categories(
        Reference(
            ws, min_col=cabecalhos.index("region") + 1,
            min_row=primeira_linha + 1, max_row=ultima_linha,
        )
    )
    grafico.height = 14
    grafico.width = 24
    ws.add_chart(grafico, "D2")


def exportar_excel(
    dados: pd.DataFrame,
    resumos: dict[str, pd.DataFrame],
    caminho_saida: Path = ARQUIVO_RELATORIO,
) -> Path:
    """Grava as cinco abas, tabelas, totais, estilos e gráficos no Excel."""
    por_categoria_excel = resumos["Por Categoria"].copy()
    por_categoria_excel["Margem"] = [
        f"=C{linha}/B{linha}"
        for linha in range(2, len(por_categoria_excel) + 2)
    ]
    abas = {**resumos, "Por Categoria": por_categoria_excel, "Dados": dados}

    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(caminho_saida, engine="openpyxl") as writer:
        for nome_aba, dataframe in abas.items():
            dataframe.to_excel(writer, sheet_name=nome_aba, index=False)
            planilha = writer.sheets[nome_aba]
            linha_final_dados = planilha.max_row

            tabela = Table(
                displayName=ABAS_TABELAS[nome_aba], ref=planilha.dimensions
            )
            tabela.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2", showRowStripes=True
            )
            planilha.add_table(tabela)

            adicionar_total(planilha, nome_aba, linha_final_dados)
            formatar_cabecalho(planilha)
            formatar_colunas(planilha, ["sales", "profit"], "$#,##0.00")
            formatar_colunas(planilha, ["order_date", "ship_date"], "dd/mm/yyyy")
            formatar_colunas(planilha, ["Margem"], "0.00%")
            planilha.freeze_panes = "A2"
            ajustar_larguras(planilha)

        adicionar_graficos(writer.sheets)
        writer.book.calculation.fullCalcOnLoad = True
        writer.book.calculation.forceFullCalc = True

    return caminho_saida


def gerar_relatorio(
    caminho_csv: Path = ARQUIVO_DADOS,
    caminho_saida: Path = ARQUIVO_RELATORIO,
) -> Path:
    """Executa o fluxo completo de leitura, análise e geração do relatório."""
    dados = carregar_dados(caminho_csv)
    dados, duplicados = preparar_dados(dados)
    print("Nulos por coluna:")
    print(dados.isna().sum())
    print("Linhas duplicadas, ignorando row_id:", duplicados)
    print("Colunas:", dados.columns.tolist())

    resumos = gerar_resumos(dados)
    totais_vendas = {
        nome: resumo["sales"].sum()
        for nome, resumo in resumos.items()
        if nome in ["Por Categoria", "Por Região", "Por Mês"]
    }
    print(
        "Totais de vendas exibidos com duas casas:",
        {nome: f"${valor:,.2f}" for nome, valor in totais_vendas.items()},
    )

    caminho_gerado = exportar_excel(dados, resumos, caminho_saida)
    print(f"Relatório salvo em: {caminho_gerado}")
    print("Abas:", list(ABAS_TABELAS))
    return caminho_gerado


def main() -> None:
    gerar_relatorio()


if __name__ == "__main__":
    main()

