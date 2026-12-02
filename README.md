# Gerador de Relatório de Vendas Excel

## Objetivo

Preparar os dados do Superstore, calcular resumos de vendas e gerar um relatório Excel com fórmulas, tabelas filtráveis e gráficos.

## Fonte dos dados

O projeto usa o dataset [Superstore Dataset no Kaggle](https://www.kaggle.com/datasets/vivek468/superstore-dataset-final). Baixe o CSV na página do Kaggle, salve na raiz do projeto com o nome `vendas.csv` e respeite as condições de uso da fonte. O CSV e os arquivos Excel gerados não são versionados.

## Como executar em 3 comandos

No PowerShell, na pasta do projeto, com Python 3.14.7:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe relatorio.py
```

O terceiro comando equivale a `python relatorio.py` usando o interpretador da `.venv`. A planilha é criada como `relatorio_vendas_final.xlsx` na pasta do projeto. O notebook `projeto2.ipynb` chama as mesmas funções do script.

## Conteúdo do relatório

A planilha tem cinco abas:

- **Por Categoria:** vendas, lucro e margem por categoria, com gráfico de barras.
- **Por Região:** vendas por região em ordem decrescente, com gráfico de barras horizontais.
- **Por Mês:** vendas por ano e mês, com período `AAAA-MM` e gráfico de linhas.
- **Top Clientes:** dez clientes com maior valor total comprado.
- **Dados:** base preparada, com datas convertidas e colunas `ano`, `mes` e `periodo`.

As tabelas têm filtros e linha de Total com fórmulas `SUM`. Na aba Por Categoria, a margem é calculada por fórmula dentro da tabela. Os valores monetários preservam a precisão nos cálculos e são exibidos com duas casas decimais.

## Gráficos do Excel

### Vendas por categoria

![Gráfico de vendas por categoria](docs/prints/por_categoria.png)

### Vendas por mês

![Gráfico de vendas mensais](docs/prints/por_mes.png)

### Vendas por região

![Gráfico de vendas por região](docs/prints/por_regiao.png)

## Aprendizados

- O CSV usa codificação `cp1252`; informar essa codificação evita erros na leitura.
- As datas usam mês/dia/ano e precisam ser convertidas antes das agregações.
- Padronizar nomes para minúsculas e `_` facilita as referências no código.
- `row_id` identifica cada registro. Ignorando essa coluna, foi encontrada uma linha duplicada; o dataset não tem valores nulos.
- Arredondar cada subtotal antes de somar pode causar diferenças de centavos. O relatório mantém os valores sem arredondamento e limita a exibição a duas casas no Excel.
- O período `AAAA-MM` distingue o mesmo mês em anos diferentes e deixa a série mensal legível.
- Os intervalos dos gráficos vêm das tabelas e deixam a linha Total fora das séries.

## Publicar no GitHub

O script `publicar_github.ps1` cria o repositório público `gerador-relatorio-vendas-excel` (se ainda não existir), organiza commits descritivos e envia a branch `main`.

1. Instale [Git for Windows](https://git-scm.com/download/win) e [GitHub CLI](https://cli.github.com/), depois abra um novo PowerShell.
2. Autentique pelo navegador com `gh auth login`.
3. Na pasta do projeto, execute `powershell -ExecutionPolicy Bypass -File .\publicar_github.ps1`.

Para publicar como privado, use `-Visibility private`. O script não pede nem grava senha ou token no código.
