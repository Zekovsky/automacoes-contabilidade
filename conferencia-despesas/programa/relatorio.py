"""
relatorio.py — Escreve o Excel final com os separadores:
  Resumo | Conferidas | Dúvidas | Problemas | Recibos sem transação | Outras
"""

import os
from collections import defaultdict
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from emparelhar import CONFERIDA, DUVIDA, PROBLEMA, OUTRA

VERDE, AMARELO, VERMELHO, CINZA, AZUL, LARANJA = "C6EFCE", "FFEB9C", "FFC7CE", "E7E6E6", "DDEBF7", "F8CBAD"
NEGRITO = Font(bold=True)
LINK = Font(color="0563C1", underline="single")

CABECALHO = ["Data", "Comerciante", "Valor (€)", "Quem pagou", "Cartão", "Tipo",
             "O que verificar", "Origem leitura", "Total recibo (€)", "Data recibo",
             "NIF emitente", "NIF adquirente",
             "Base reduzida", "IVA reduzida", "Base intermédia", "IVA intermédia",
             "Base normal", "IVA normal", "IVA total", "Recibo", "Outros recibos"]
LARGURAS = [11, 32, 11, 20, 9, 14, 60, 12, 12, 11, 12, 12, 10, 10, 10, 10, 10, 10, 10, 30, 30]

# Motivos que significam "a empresa tem de mandar outra fatura"
PEDIR_FATURA = ("consumidor final", "NIF errado", "não é uma fatura", "a fatura está anulada")


def _txt(v):
    """Limpa texto para o Excel: tira caracteres inválidos e evita que '=...' vire fórmula."""
    if isinstance(v, str):
        v = ILLEGAL_CHARACTERS_RE.sub("", v)
        if v.startswith("="):
            v = " " + v
    return v


def _juntar(ws, valores):
    ws.append([_txt(v) for v in valores])


_mapa_pdfs = {}     # ficheiro original -> PDF criado (preenchido em escrever_excel)


def _link(celula, ficheiro: Path, pasta_excel: Path):
    """Põe na célula um link para abrir o recibo (o PDF, se existir; caminho relativo ao Excel)."""
    ficheiro = _mapa_pdfs.get(ficheiro, ficheiro)
    rel = os.path.relpath(ficheiro, pasta_excel).replace("\\", "/")
    # caracteres que estragam um link: espaço, '#' e '%'
    rel = rel.replace("%", "%25").replace(" ", "%20").replace("#", "%23")
    celula.value = _txt(ficheiro.name)
    celula.hyperlink = rel
    celula.font = LINK


def _campos_leitura(l):
    """Colunas do recibo (origem, total, data, NIFs, IVA)."""
    if not l:
        return [None] * 12
    return [l["origem"], l.get("total"), l.get("data"), l.get("nif_emitente"), l.get("nif_adquirente"),
            l.get("base_reduzida"), l.get("iva_reduzida"), l.get("base_intermedia"),
            l.get("iva_intermedia"), l.get("base_normal"), l.get("iva_normal"), l.get("iva_total")]


def _preparar_folha(wb, titulo, cor):
    ws = wb.create_sheet(titulo)
    ws.sheet_properties.tabColor = cor
    ws.append(CABECALHO)
    for i, larg in enumerate(LARGURAS, 1):
        ws.column_dimensions[get_column_letter(i)].width = larg
        c = ws.cell(row=1, column=i)
        c.font = NEGRITO
        c.fill = PatternFill("solid", fgColor=cor)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(CABECALHO))}1"
    return ws


def _formatar_linha(ws, cor):
    r = ws.max_row
    for c in ws[r]:
        if c.column not in (20, 21):
            c.fill = PatternFill("solid", fgColor=cor)
    ws.cell(r, 1).number_format = "DD/MM/YYYY"
    ws.cell(r, 10).number_format = "DD/MM/YYYY"
    for col in (3, 9, 13, 14, 15, 16, 17, 18, 19):
        ws.cell(r, col).number_format = "#,##0.00"
    ws.cell(r, 7).alignment = Alignment(wrap_text=True, vertical="top")


def _linha_transacao(ws, t, cor, pasta_excel):
    """Uma linha por transação; usa o 1.º recibo associado (ou o anexado)."""
    l = t["leituras"][0] if t["leituras"] else None
    _juntar(ws, [t["data"], t["comerciante"], t["valor"], t["pagador"], t["cartao"], t["tipo"],
                 "; ".join(dict.fromkeys(t["motivos"]))] + _campos_leitura(l) + [None, None])
    _formatar_linha(ws, cor)
    r = ws.max_row
    # Link para o recibo associado; se não houver, para o que estava anexado (útil nos erros)
    ficheiros = list(dict.fromkeys([x["ficheiro"] for x in t["leituras"]] or list(t["recibos"])))
    if ficheiros:
        _link(ws.cell(r, 20), ficheiros[0], pasta_excel)
    if len(ficheiros) > 1:
        _link(ws.cell(r, 21), ficheiros[1], pasta_excel)
        if len(ficheiros) > 2:
            ws.cell(r, 21).value += f" (+{len(ficheiros) - 2})"


def _soma(lista):
    return round(sum(t["valor"] or 0 for t in lista), 2)


def so_confirmar(t):
    """Dúvida 'rápida': recibo lido por texto em que o valor bate e só falta uma pessoa confirmar."""
    return bool(t["motivos"]) and all(m.startswith("lido por texto: abrir") for m in t["motivos"])


def a_pedir(t):
    """Transações em que é preciso pedir algo à empresa (recibo em falta ou fatura válida)."""
    if t["estado"] != PROBLEMA:
        return None
    if t["obrigatorio"] and not t["leituras"]:
        return "o recibo anexado é de outra despesa" if t["recibos"] else "recibo em falta"
    for m in t["motivos"]:
        if any(p in m for p in PEDIR_FATURA):
            return m
    return None


def escrever_excel(caminho: Path, transacoes, sem_transacao, estatisticas, pdfs=None):
    pasta_excel = caminho.parent
    _mapa_pdfs.clear()
    _mapa_pdfs.update(pdfs or {})
    wb = Workbook()
    resumo = wb.active
    resumo.title = "Resumo"
    resumo.sheet_properties.tabColor = AZUL

    grupos = {
        CONFERIDA: ("Conferidas", VERDE),
        DUVIDA: ("Dúvidas", AMARELO),
        PROBLEMA: ("Problemas", VERMELHO),
    }
    folhas = {estado: _preparar_folha(wb, nome, cor) for estado, (nome, cor) in grupos.items()}
    ws_soltos = _preparar_folha(wb, "Recibos sem transação", AMARELO)
    ws_outras = _preparar_folha(wb, "Outras (recibo não obrig.)", CINZA)

    # Nas Dúvidas, primeiro as dúvidas a sério; no fim as confirmações rápidas
    ordenadas = sorted(transacoes, key=lambda t: (so_confirmar(t), t["data"] or date.min,
                                                  t["comerciante"]))
    for t in ordenadas:
        if t["estado"] == OUTRA:
            _linha_transacao(ws_outras, t, CINZA, pasta_excel)
        else:
            nome, cor = grupos[t["estado"]]
            _linha_transacao(folhas[t["estado"]], t, cor, pasta_excel)

    # Recibos soltos: com várias candidatas vão para Dúvidas; os outros para o seu separador
    repetidos = [l for l in sem_transacao if l.get("estado") == "repetido"]
    for l in sorted(sem_transacao, key=lambda l: (str(l.get("data")), l["ficheiro"].name)):
        ws = folhas[DUVIDA] if l.get("estado") == DUVIDA else ws_soltos
        cor = CINZA if l.get("estado") == "repetido" else AMARELO
        _juntar(ws, [None, "(recibo sem transação)", None, None, None, None, l.get("nota", "")]
                + _campos_leitura(l) + [None, None])
        _formatar_linha(ws, cor)
        _link(ws.cell(ws.max_row, 20), l["ficheiro"], pasta_excel)

    # ------------------------------ Resumo ---------------------------------
    def titulo(texto):
        resumo.append([])
        resumo.append([texto])
        resumo.cell(resumo.max_row, 1).font = Font(bold=True, size=13)

    resumo.append([f"Conferência de despesas — {estatisticas['mes']}"])
    resumo.cell(1, 1).font = Font(bold=True, size=15)
    _juntar(resumo, [f"Extrato: {estatisticas['extrato']}   |   NIF da empresa: {estatisticas['nif']}"])

    if estatisticas.get("avisos"):
        titulo("ATENÇÃO")
        for aviso in estatisticas["avisos"]:
            _juntar(resumo, [aviso])
            resumo.cell(resumo.max_row, 1).fill = PatternFill("solid", fgColor=LARANJA)
            resumo.cell(resumo.max_row, 1).font = NEGRITO

    titulo("Como rever")
    for texto, cor in [
        ("Conferidas — não precisam de revisão: fatura lida pelo QR fiscal, valor ao cêntimo, "
         "data, NIF da empresa e tipo de documento certos.", VERDE),
        ("Dúvidas — abrir o recibo (link na coluna 'Recibo') e confirmar o que diz a coluna "
         "'O que verificar'.", AMARELO),
        ("Problemas — erros certos: tratar com a empresa (pedir recibo, fatura com NIF, corrigir no Revolut).",
         VERMELHO),
    ]:
        resumo.append([texto])
        resumo.cell(resumo.max_row, 1).fill = PatternFill("solid", fgColor=cor)

    titulo("Totais por grupo")
    resumo.append(["Grupo", "Nº", "Valor (€)"])
    for c in resumo[resumo.max_row]:
        c.font = NEGRITO
    for estado, nome, cor in [(CONFERIDA, "Conferidas", VERDE), (DUVIDA, "Dúvidas", AMARELO),
                              (PROBLEMA, "Problemas", VERMELHO),
                              (OUTRA, "Outras (recibo não obrigatório)", CINZA)]:
        lista = [t for t in transacoes if t["estado"] == estado]
        resumo.append([nome, len(lista), _soma(lista)])
        resumo.cell(resumo.max_row, 1).fill = PatternFill("solid", fgColor=cor)
        resumo.cell(resumo.max_row, 3).number_format = "#,##0.00"
        if estado == DUVIDA:
            rapidas = [t for t in lista if so_confirmar(t)]
            resumo.append(["   das quais: só confirmar (lidas por texto, valor bate)", len(rapidas),
                           _soma(rapidas)])
            resumo.cell(resumo.max_row, 3).number_format = "#,##0.00"
    resumo.append(["Total de transações", len(transacoes), _soma(transacoes)])
    resumo.cell(resumo.max_row, 3).number_format = "#,##0.00"
    resumo.append(["Recibos sem transação", len(sem_transacao) - len(repetidos), None])
    if repetidos:
        resumo.append(["Recibos soltos que são cópias de recibos já anexados (ignorar)", len(repetidos), None])

    titulo("Leitura dos recibos")
    for k, v in estatisticas["leitura"].items():
        resumo.append([k, v])

    # Por pessoa: quem pagou o quê e o que lhe falta
    pedidos = [(t, a_pedir(t)) for t in transacoes if a_pedir(t)]
    titulo("Por pessoa (quem pagou)")
    resumo.append(["Quem pagou", "Nº transações", "Valor (€)", "Conferidas", "Dúvidas",
                   "Problemas", "A pedir à empresa"])
    for c in resumo[resumo.max_row]:
        c.font = NEGRITO
    por_pessoa = defaultdict(list)
    for t in transacoes:
        por_pessoa[t["pagador"]].append(t)
    for pessoa, lista in sorted(por_pessoa.items()):
        _juntar(resumo, [pessoa, len(lista), _soma(lista),
                         sum(t["estado"] == CONFERIDA for t in lista),
                         sum(t["estado"] == DUVIDA for t in lista),
                         sum(t["estado"] == PROBLEMA for t in lista),
                         sum(1 for t, _ in pedidos if t in lista)])
        resumo.cell(resumo.max_row, 3).number_format = "#,##0.00"

    # Lista pronta a enviar à empresa
    titulo(f"Recibos em falta e faturas a pedir ({len(pedidos)}) — lista para enviar à empresa")
    resumo.append(["Quem pagou", "Data", "Comerciante", "Valor (€)", "Cartão", "O que falta"])
    for c in resumo[resumo.max_row]:
        c.font = NEGRITO
    for t, nota in sorted(pedidos, key=lambda p: (p[0]["pagador"], p[0]["data"] or date.min)):
        _juntar(resumo, [t["pagador"], t["data"], t["comerciante"], t["valor"], t["cartao"], nota])
        resumo.cell(resumo.max_row, 2).number_format = "DD/MM/YYYY"
        resumo.cell(resumo.max_row, 4).number_format = "#,##0.00"

    for col, larg in zip("ABCDEFG", [34, 14, 32, 12, 12, 40, 16]):
        resumo.column_dimensions[col].width = larg

    wb.save(caminho)
