"""
relatorio.py: escreve o Excel com os separadores
  Resumo | Todas | Empresa | Pessoas | Dúvidas | Lixo | Não são faturas
"""

import os
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from classificar import DUVIDA, EMPRESA, LIXO, PESSOA

AZUL, VERDE, LARANJA, CINZA, ESCURO = "DDEBF7", "E2EFDA", "FCE4D6", "EDEDED", "1F4E78"
COR = {EMPRESA: AZUL, PESSOA: VERDE, DUVIDA: LARANJA, LIXO: CINZA}
NEGRITO = Font(bold=True)
BRANCO = Font(bold=True, color="FFFFFF")
LINK = Font(color="0563C1", underline="single")

CABECALHO = ["Ficheiro", "Fica em", "Pasta", "Fornecedor", "NIF fornecedor", "Nº documento", "Data",
             "Valor (€)", "Passada a", "NIF cliente", "Motivo", "Observações", "Leitura"]
LARGURAS = [30, 10, 50, 34, 12, 22, 11, 11, 40, 12, 50, 60, 9]


def _txt(v):
    if isinstance(v, str):
        v = ILLEGAL_CHARACTERS_RE.sub("", v)
        if v.startswith("="):
            v = " " + v
    return v


def _link(celula, ficheiro: Path, pasta_excel: Path):
    rel = os.path.relpath(ficheiro, pasta_excel).replace("\\", "/")
    rel = rel.replace("%", "%25").replace(" ", "%20").replace("#", "%23")
    celula.value = _txt(ficheiro.name)
    celula.hyperlink = rel
    celula.font = LINK


def _folha(wb, titulo, cabecalho, larguras):
    ws = wb.create_sheet(titulo)
    ws.append(cabecalho)
    for i, larg in enumerate(larguras, 1):
        ws.column_dimensions[get_column_letter(i)].width = larg
        c = ws.cell(row=1, column=i)
        c.font = BRANCO
        c.fill = PatternFill("solid", fgColor=ESCURO)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cabecalho))}1"
    return ws


def _valor(f):
    return f["premio"] if f.get("premio") is not None else f["total"]


def _linhas(ws, faturas, pasta_excel, colorir):
    for f in faturas:
        ws.append([None] + [_txt(v) for v in [
            f["fica"], f["pasta"], f["fornecedor"], f["nif_emitente"], f["num_doc"], f["data"], _valor(f),
            f["cliente"] or "(sem nome)", f["nif_cliente"], f["motivo"], f["obs"], f["origem"]]])
        r = ws.max_row
        _link(ws.cell(r, 1), f["copia"], pasta_excel)
        ws.cell(r, 7).number_format = "DD/MM/YYYY"
        ws.cell(r, 8).number_format = "#,##0.00"
        if colorir:
            for c in ws[r][1:]:
                c.fill = PatternFill("solid", fgColor=COR[f["fica"]])


def escrever_excel(caminho: Path, periodo: str, cfg, faturas, outros, avisos):
    pasta = caminho.parent
    wb = Workbook()
    resumo = wb.active
    resumo.title = "Resumo"

    ordem = sorted(faturas, key=lambda f: f["ficheiro"].name)
    ws = _folha(wb, "Todas", CABECALHO, LARGURAS)
    _linhas(ws, ordem, pasta, True)
    for fica, titulo in [(EMPRESA, "Empresa"), (PESSOA, "Pessoas"), (DUVIDA, "Dúvidas"), (LIXO, "Lixo")]:
        sel = sorted((f for f in faturas if f["fica"] == fica), key=lambda f: (f["pasta"], f["ficheiro"].name))
        ws = _folha(wb, titulo, CABECALHO, LARGURAS)
        ws.sheet_properties.tabColor = COR[fica]
        _linhas(ws, sel, pasta, False)

    ws = _folha(wb, "Não são faturas", ["Ficheiro", "O que é", "Data", "Valor", "Beneficiário"],
                [60, 70, 22, 12, 34])
    ws.sheet_properties.tabColor = CINZA
    for o in sorted(outros, key=lambda o: (o["sub"], o["ficheiro"].name)):
        ws.append([None, _txt(o["tipo"]), _txt(o["data"]), _txt(o["valor"]), _txt(o["beneficiario"])])
        _link(ws.cell(ws.max_row, 1), o["copia"], pasta)

    # Resumo
    s = resumo
    for col, larg in zip("ABC", [62, 14, 14]):
        s.column_dimensions[col].width = larg
    s.append([f"{cfg.nome_empresa} (NIF {cfg.nif}): exportação Coverflex {periodo}"])
    s["A1"].font = Font(bold=True, size=13)
    s.append(["Critério: a quem a fatura está passada. NIF da empresa = empresa; NIF de uma pessoa = pessoa."])
    if avisos:
        s.append([])
        s.append(["ATENÇÃO"])
        s.cell(s.max_row, 1).font = Font(bold=True, color="C00000")
        for a in avisos:
            s.append(["• " + a])
            s.cell(s.max_row, 1).alignment = Alignment(wrap_text=True)
    s.append([])
    s.append(["Pasta", "Ficheiros", "Total (€)"])
    for c in s[s.max_row]:
        c.font = BRANCO
        c.fill = PatternFill("solid", fgColor=ESCURO)
    nomes = {EMPRESA: "1 - Faturas da EMPRESA", PESSOA: "2 - Faturas das PESSOAS",
             DUVIDA: "3 - DUVIDAS", LIXO: "4 - LIXO: faturas (repetidas e ginásios)"}
    for fica in (EMPRESA, PESSOA, DUVIDA, LIXO):
        sel = [f for f in faturas if f["fica"] == fica]
        s.append([nomes[fica], len(sel), round(sum(_valor(f) or 0 for f in sel), 2)])
        s.cell(s.max_row, 3).number_format = "#,##0.00"
        s.cell(s.max_row, 1).fill = PatternFill("solid", fgColor=COR[fica])
    s.append(["4 - LIXO: documentos que não são faturas", len(outros), None])
    s.append([])
    s.append(["Regras (confirmadas pelo sócio a 06/11/2026):"])
    s.cell(s.max_row, 1).font = NEGRITO
    for t in ["Passadas ao NIF da empresa (incluindo PPR de grupo e donativos): Empresa",
              "Passadas ao NIF de uma pessoa: Pessoas, uma pasta por pessoa",
              "Passadas a outra empresa, sem NIF ou ilegíveis: Dúvidas",
              "Repetidas (nesta ou numa exportação anterior): Lixo, fica uma cópia no sítio certo",
              "Ginásios: Lixo",
              "Documentos que não são faturas (transferências, subsídio de alimentação, extratos): Lixo",
              "Nada é apagado: o Lixo é só uma pasta, por precaução.",
              "Valor: nos seguros é o prémio pago (a fatura só tem os encargos; ver Observações)."]:
        s.append(["• " + t])
    wb.save(caminho)
