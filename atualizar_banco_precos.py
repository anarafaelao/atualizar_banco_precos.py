"""
Atualizador do Banco de Preços FIP
===================================
Script consolidado (recriado em 12/08/2026 após perda do pipeline original
num reset de ambiente). Não lê PDF sozinho -- a extração dos itens da
cotação ainda é manual (Claude lê o PDF e preenche a lista `ITENS_NOVOS`
abaixo, ou roda esse script assim editado). Ver `Notas e Premissas` na
planilha para as regras de disciplina/imposto/duplicidade.

Uso:
  1. Editar ITENS_NOVOS com os itens da cotação nova.
  2. Editar FORNECEDOR, DATA e OBS_GERAL.
  3. Rodar: python3 atualizar_banco_precos.py
"""
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

PATH = "/mnt/user-data/outputs/Banco de Precos FIP - Cotacoes.xlsx"
SHEET = "Base de Preços"

# ---------------------------------------------------------------------
# 1) EDITAR AQUI para cada nova cotação
# ---------------------------------------------------------------------
FORNECEDOR = "NOME DO FORNECEDOR LTDA"
DATA = "DD/MM/AAAA"
OBS_GERAL = ""  # ex.: "ICMS 12% considerado no preco; sem IPI"
DISCIPLINA_FORCADA = None  # ex.: "Incêndio" -- usar quando a classificação
                            # automática por palavra-chave não é confiável
                            # para TODOS os itens desta cotação

# cada item: (codigo, descricao, unidade, preco_unitario, obs_item_extra)
# obs_item_extra é opcional (None ou "") -- some com OBS_GERAL quando houver
ITENS_NOVOS = [
    # ("COD123", "DESCRICAO DO ITEM", "UN", 10.50, None),
]

# ---------------------------------------------------------------------
# 2) Regras de classificação por disciplina (palavra-chave na descrição)
# ---------------------------------------------------------------------
INCENDIO_KW = [
    "TFIRE", "STORZ", "SPRINKLER", "NFPA", "DETECTOR", "SINALIZADOR",
    "CENTRAL DE ALARME", "ACIONADOR MANUAL", "AVISADOR AUDIOVISUAL",
    "CHAVE DE FLUXO", "INCENDIO", "CONJ KSB", "MOTOR DIESEL",
    "MODULO IO", "MODULO ISOLADOR",
]

ELETRICA_KW = [
    "ELETRODUTO", "CABO MACKFLEX", "CB MACKFLEX", "BARRAMENTO",
    "CAIXA DE LUZ", "BOB CABO",
    "LUM.", "LUMINARIA", "REFLETOR", "PAINEL BACKLIGHT", "LED ENCE",
    "RELE FOTOCELULA", "BRACO ARTICULADO",
]

FIXACOES_KW = [
    "JAQUETA E CONE", "PORCA SEXTAVADA", "ARRUELA LISA", "SUPORTE RT",
    "FITA ANTI CORROSIVA",
]

OUTROS_KW = [
    "ARANDELA JBL", "CAIXA ACUSTICA", "SOUNDVOICE",
]

def classify(desc):
    d = desc.upper()
    for kw in INCENDIO_KW:
        if kw in d:
            return "Incêndio"
    for kw in ELETRICA_KW:
        if kw in d:
            return "Elétrica"
    for kw in FIXACOES_KW:
        if kw in d:
            return "Fixações"
    for kw in OUTROS_KW:
        if kw in d:
            return "Outros"
    return "Hidráulica/Sanitária"

# ---------------------------------------------------------------------
# 3) Estimativa de preço com impostos, a partir do texto da Observação
# ---------------------------------------------------------------------
def parse_money(s):
    return float(s.replace('.', '').replace(',', '.'))

def estimar_preco_com_impostos(preco, obs):
    if not obs:
        return round(preco, 4)
    add = 0.0
    obs_low = obs.lower()
    m = re.search(r'ipi r\$\s*([\d\.,]+)/un', obs_low)
    if m:
        add += parse_money(m.group(1))
    elif 'sem ipi' not in obs_low:
        m2 = re.search(r'ipi\s*([\d\.,]+)%', obs_low)
        if m2:
            add += preco * parse_money(m2.group(1)) / 100
    m3 = re.search(r'icms-st r\$\s*([\d\.,]+)/un', obs_low)
    if m3:
        add += parse_money(m3.group(1))
    for clausula in obs_low.split(';'):
        if 'icms' in clausula and ('nao incluso' in clausula or 'nao inclusos' in clausula):
            m4 = re.search(r'icms\s*([\d\.,]+)%', clausula)
            if m4:
                add += preco * parse_money(m4.group(1)) / 100
    return round(preco + add, 4)

# ---------------------------------------------------------------------
# 4) Monta as linhas novas e concatena com a planilha existente
# ---------------------------------------------------------------------
def montar_linhas():
    linhas = []
    for codigo, desc, unidade, preco, obs_extra in ITENS_NOVOS:
        obs = OBS_GERAL
        if obs_extra:
            obs = (obs + "; " if obs else "") + obs_extra
        linhas.append({
            "Item": desc,
            "Unidade": unidade,
            "Preço Unitário": preco,
            "Preço Unitário c/ Impostos (estimado)": estimar_preco_com_impostos(preco, obs),
            "Data": DATA,
            "Fornecedor": FORNECEDOR,
            "Disciplina": DISCIPLINA_FORCADA or classify(desc),
            "Código Fornecedor": codigo,
            "Observação": obs,
        })
    return linhas

def formatar(ws):
    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    body_font = Font(name="Arial", size=10)
    max_row, max_col = ws.max_row, ws.max_column
    for col in range(1, max_col + 1):
        c = ws.cell(row=1, column=col)
        c.font, c.fill = header_font, header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in range(2, max_row + 1):
        for col in range(1, max_col + 1):
            ws.cell(row=row, column=col).font = body_font
        ws[f"D{row}"].number_format = '#,##0.00'
        ws[f"E{row}"].number_format = '#,##0.00'
    widths = {"A":7,"B":55,"C":13,"D":15,"E":17,"F":12,"G":32,"H":20,"I":16,"J":45}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{max_row}"
    ws.row_dimensions[1].height = 30

def main():
    wb = load_workbook(PATH)
    ws = wb[SHEET]

    headers = [c.value for c in ws[1]]
    existing = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        existing.append(dict(zip(headers, row)))

    novas = montar_linhas()
    if not novas:
        print("ITENS_NOVOS esta vazio -- edite o script antes de rodar.")
        return

    for r in existing:
        r.pop("Num.", None)
    todas = existing + novas
    todas.sort(key=lambda r: (str(r.get("Disciplina", "")), str(r.get("Item", "")), str(r.get("Data", ""))))

    cols = ["Num.", "Item", "Unidade", "Preço Unitário",
            "Preço Unitário c/ Impostos (estimado)", "Data", "Fornecedor",
            "Disciplina", "Código Fornecedor", "Observação"]

    # limpa as linhas de dados atuais (mantem cabecalho na linha 1)
    ws.delete_rows(2, ws.max_row)

    for i, r in enumerate(todas, start=1):
        r["Num."] = i
        for j, col in enumerate(cols, start=1):
            ws.cell(row=i + 1, column=j, value=r.get(col))

    formatar(ws)
    wb.save(PATH)
    print(f"OK -- {len(todas)} itens no total.")

if __name__ == "__main__":
    main()
