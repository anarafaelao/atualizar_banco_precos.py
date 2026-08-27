"""
ordenar_banco_precos.py

Reordena as abas do Banco de Precos FIP por:
  1. Disciplina (ordem alfabetica)
  2. Item (ordem alfabetica, dentro de cada disciplina)
  3. Data da cotacao (mais recente primeiro, para o mesmo item)

Renumera a coluna "Num." apos reordenar e reaplica formatacao
(congelamento de painel na linha 1 e filtro automatico cobrindo
todas as linhas de dados).

Uso:
    from ordenar_banco_precos import ordenar_banco
    ordenar_banco("Banco_de_Precos_FIP_-_Cotacoes.xlsx")

Chame esta funcao como ULTIMO passo de qualquer rotina que insira
ou remova linhas na planilha (inclusive apos mover itens para a
aba "Obsoleto"), para que o arquivo saia sempre organizado.
"""

import copy
from datetime import datetime

import openpyxl


# Nomes das abas que devem ser reordenadas com a mesma regra.
ABAS_A_ORDENAR = ["Base de Preços", "Obsoleto"]

# Nomes de cabecalho esperados (devem bater com a linha 1 da planilha).
COL_NUM = "Num."
COL_ITEM = "Item"
COL_DATA = "Data"
COL_DISCIPLINA = "Disciplina"


def _mapear_colunas(ws):
    """Retorna {nome_da_coluna: indice_1_based} lendo a linha 1."""
    mapa = {}
    for cell in ws[1]:
        if cell.value:
            mapa[str(cell.value).strip()] = cell.column
    faltando = [c for c in (COL_NUM, COL_ITEM, COL_DATA, COL_DISCIPLINA) if c not in mapa]
    if faltando:
        raise ValueError(
            f"Colunas obrigatorias nao encontradas na aba '{ws.title}': {faltando}. "
            f"Cabecalhos encontrados: {list(mapa.keys())}"
        )
    return mapa


def _parse_data(valor):
    """Converte a coluna Data (texto DD/MM/AAAA ou datetime) em datetime."""
    if valor is None:
        return datetime.min
    if isinstance(valor, datetime):
        return valor
    try:
        return datetime.strptime(str(valor).strip(), "%d/%m/%Y")
    except ValueError:
        return datetime.min


def _ordenar_aba(ws):
    col_map = _mapear_colunas(ws)
    n_cols = ws.max_column
    col_item_idx = col_map[COL_ITEM]
    col_data_idx = col_map[COL_DATA]
    col_disc_idx = col_map[COL_DISCIPLINA]
    col_num_idx = col_map[COL_NUM]

    # ultima linha com dado real (coluna Item preenchida)
    ultima_linha = 1
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=col_item_idx).value is not None:
            ultima_linha = r

    if ultima_linha < 2:
        return 0  # aba vazia, nada a fazer

    # capturar valores + estilo de cada linha de dado
    linhas = []
    for r in range(2, ultima_linha + 1):
        item = ws.cell(row=r, column=col_item_idx).value
        if item is None:
            continue
        valores = [ws.cell(row=r, column=c).value for c in range(1, n_cols + 1)]
        fontes = [copy.copy(ws.cell(row=r, column=c).font) for c in range(1, n_cols + 1)]
        formatos = [ws.cell(row=r, column=c).number_format for c in range(1, n_cols + 1)]
        linhas.append((valores, fontes, formatos))

    def chave_ordenacao(linha):
        valores = linha[0]
        disciplina = (valores[col_disc_idx - 1] or "").strip()
        item = (valores[col_item_idx - 1] or "").strip().upper()
        data = _parse_data(valores[col_data_idx - 1])
        # data desc -> timestamp negativo garante mais recente primeiro
        return (disciplina, item, -data.timestamp())

    linhas.sort(key=chave_ordenacao)

    # reescrever linha a linha, renumerando a coluna Num.
    for idx, (valores, fontes, formatos) in enumerate(linhas, start=1):
        r = idx + 1
        valores[col_num_idx - 1] = idx
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c, value=valores[c - 1])
            cell.font = fontes[c - 1]
            cell.number_format = formatos[c - 1]

    # reaplicar formatacao padrao (congelamento + filtro sobre o range real)
    ultima_linha_final = len(linhas) + 1
    ws.freeze_panes = "A2"
    ultima_coluna_letra = openpyxl.utils.get_column_letter(n_cols)
    ws.auto_filter.ref = f"A1:{ultima_coluna_letra}{ultima_linha_final}"

    return len(linhas)


def ordenar_banco(caminho_arquivo, abas=None, salvar=True):
    """
    Reordena as abas informadas (default: Base de Precos + Obsoleto)
    de um arquivo .xlsx pelo criterio disciplina > item > data desc.

    Retorna um dict {nome_da_aba: quantidade_de_linhas_reordenadas}.
    """
    abas = abas or ABAS_A_ORDENAR
    wb = openpyxl.load_workbook(caminho_arquivo, data_only=False)

    resultado = {}
    for nome_aba in abas:
        if nome_aba not in wb.sheetnames:
            continue
        ws = wb[nome_aba]
        resultado[nome_aba] = _ordenar_aba(ws)

    if salvar:
        wb.save(caminho_arquivo)

    return resultado


if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Uso: python ordenar_banco_precos.py <caminho_do_arquivo.xlsx>")
        sys.exit(1)

    caminho = sys.argv[1]
    resultado = ordenar_banco(caminho)
    for aba, qtd in resultado.items():
        print(f"{aba}: {qtd} linhas reordenadas")
