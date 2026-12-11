"""
extrato.py — Lê o extrato do Revolut Business (CSV ou Excel) e junta a cada
transação os ficheiros de recibo que lhe estão anexados.

Como o Revolut liga recibo e transação:
  o ficheiro chama-se  receipt_AAAA-MM-DD_expenseID=<Expense ID>.jpeg
  (ou ..._1.jpeg, ..._2.jpeg quando há vários) e o CSV tem a coluna "Expense ID".
"""

import csv
import re
from datetime import date
from pathlib import Path

from recibos import EXTENSOES_IMAGEM, EXTENSOES_PDF


class ErroUtilizador(Exception):
    """Erro com uma explicação simples para o funcionário (sem mensagens técnicas)."""


# Nome das colunas no export do Revolut
COL = {
    "data": "Transaction started (Europe/London)",       # dia da compra
    "data_conclusao": "Transaction completed (Europe/London)",
    "id": "Transaction ID",
    "estado": "Transaction status",
    "tipo": "Transaction type",
    "comerciante": "Transaction description",
    "pagador": "Payer",
    "cartao": "Card number",
    "moeda_orig": "Orig currency",
    "valor_orig": "Orig amount (Orig currency)",
    "valor": "Amount (Payment currency)",
    "despesa_id": "Expense ID",
    "n_recibos": "Receipts",
    "descricao": "Expense description",
    "categoria": "Expense category name",
}
# Sem estas colunas o programa não consegue trabalhar
OBRIGATORIAS = ["data", "tipo", "comerciante", "pagador", "valor", "despesa_id"]

# Estados do Revolut em que o dinheiro não chegou a sair (não precisam de recibo)
ESTADOS_ANULADOS = {"REVERTED", "DECLINED", "FAILED", "CANCELLED", "CANCELED"}

_RE_DESPESA = re.compile(r"expenseID=([0-9a-fA-F-]{36})")


def _ler_linhas(caminho: Path):
    """Devolve as linhas do extrato como dicionários, seja CSV ou Excel."""
    if caminho.suffix.lower() == ".csv":
        # O Revolut grava em UTF-8; se alguém abriu e gravou no Excel pode vir noutro formato
        for codificacao in ("utf-8-sig", "cp1252"):
            try:
                texto = caminho.read_text(encoding=codificacao)
                break
            except UnicodeDecodeError:
                continue
        primeira = texto.split("\n", 1)[0]
        separador = ";" if primeira.count(";") > primeira.count(",") else ","
        return list(csv.DictReader(texto.splitlines(), delimiter=separador))
    # Excel: primeira linha = cabeçalhos
    from openpyxl import load_workbook
    livro = load_workbook(caminho, read_only=True, data_only=True)
    linhas = list(livro.active.iter_rows(values_only=True))
    livro.close()
    if not linhas:
        return []
    cab = [str(c) if c is not None else "" for c in linhas[0]]
    return [{cab[i]: ("" if v is None else str(v)) for i, v in enumerate(l) if i < len(cab)}
            for l in linhas[1:]]


def _data(texto: str):
    """'2026-09-30', '2026-09-30 12:34:56' ou '30/09/2026' -> date"""
    texto = (texto or "").strip()
    try:
        return date.fromisoformat(texto[:10])
    except ValueError:
        pass
    m = re.match(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", texto)
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            pass
    return None


def _num(texto):
    """'1104.00', '1.104,00', '1,104.00', '-12,5', '€ 3,20' -> número com 2 casas (ou None)."""
    t = re.sub(r"[^\d,.\-]", "", str(texto or ""))
    if not t:
        return None
    if "," in t and "." in t:
        # o separador decimal é o que aparece por último
        t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
    else:
        t = t.replace(",", ".")
    try:
        return round(float(t), 2)
    except ValueError:
        return None


def encontrar_extrato(pasta: Path) -> Path:
    """Procura o ficheiro do extrato na pasta (o que tem a coluna 'Expense ID')."""
    candidatos = sorted(pasta.rglob("*.csv")) + sorted(pasta.rglob("*.xlsx"))
    for c in candidatos:
        if c.name.startswith(("conferencia_", "~$")) or c.name == "recibos_lidos.csv":
            continue
        try:
            linhas = _ler_linhas(c)
        except Exception:
            continue
        if linhas and COL["despesa_id"] in linhas[0]:
            return c
    raise ErroUtilizador("Não encontrei o extrato do Revolut dentro do zip/pasta "
                         "(um ficheiro CSV com a coluna 'Expense ID').\n"
                         "Confirme que exportou as DESPESAS (Expenses) do Revolut Business.")


# Subpastas criadas pelo próprio programa: o que lá está NÃO são recibos novos
PASTAS_IGNORADAS = {"pdfs", "zips_antigos"}


def listar_recibos(pasta: Path):
    """Todos os ficheiros de imagem/PDF da pasta do mês (e subpastas), menos os criados pelo programa."""
    exts = EXTENSOES_IMAGEM | EXTENSOES_PDF
    return sorted(p for p in pasta.rglob("*")
                  if p.is_file() and p.suffix.lower() in exts
                  and not PASTAS_IGNORADAS & {x.lower() for x in p.relative_to(pasta).parts[:-1]})


def ler_extrato(caminho: Path, ficheiros_recibo):
    """
    Devolve (transacoes, recibos_soltos).
      transacoes: lista de dicionários, cada um com a lista 'recibos' (ficheiros anexados)
      recibos_soltos: ficheiros que não estão ligados a nenhuma transação
    """
    linhas = _ler_linhas(caminho)
    if not linhas:
        raise ErroUtilizador(f"O extrato {caminho.name} está vazio.")
    em_falta = [COL[c] for c in OBRIGATORIAS if COL[c] not in linhas[0]]
    if em_falta:
        raise ErroUtilizador(f"O extrato {caminho.name} não tem as colunas: {', '.join(em_falta)}.\n"
                             "Foi exportado com outro formato ou noutra língua?")

    # Índice: Expense ID -> ficheiros com esse ID no nome
    por_despesa = {}
    soltos = []
    for f in ficheiros_recibo:
        m = _RE_DESPESA.search(f.name)
        if m:
            por_despesa.setdefault(m.group(1).lower(), []).append(f)
        else:
            soltos.append(f)

    transacoes = []
    por_id = {}                     # Transaction ID -> transação (para juntar despesas divididas)
    usados = set()
    for linha in linhas:
        despesa = (linha.get(COL["despesa_id"]) or "").strip().lower()
        anexos = por_despesa.get(despesa, []) if despesa else []
        usados.update(anexos)
        cartao = (linha.get(COL["cartao"]) or "").strip()
        valor = _num(linha.get(COL["valor"]))
        valor_orig = _num(linha.get(COL["valor_orig"]))
        n_recibos = _num(linha.get(COL["n_recibos"])) or 0
        id_trans = (linha.get(COL["id"]) or "").strip()

        # A mesma transação em várias linhas = despesa dividida no Revolut: junta-se numa só
        if id_trans and id_trans in por_id:
            t = por_id[id_trans]
            t["partes"].append(valor)
            t["valor"] = round((t["valor"] or 0) + (valor or 0), 2) if valor is not None else t["valor"]
            if valor_orig is not None and t["valor_orig"] is not None:
                t["valor_orig"] = round(t["valor_orig"] + valor_orig, 2)
            t["recibos"] += [f for f in anexos if f not in t["recibos"]]
            t["n_recibos_revolut"] += int(n_recibos)
            if valor is None:
                t["erro_extrato"] = "valor ilegível no extrato"
            continue

        data = _data(linha.get(COL["data"])) or _data(linha.get(COL["data_conclusao"]))
        erro = None
        if valor is None:
            erro = "valor ilegível no extrato"
        elif data is None:
            erro = "data ilegível no extrato"
        t = {
            "id": id_trans,
            "data": data,
            "data_conclusao": _data(linha.get(COL["data_conclusao"])),
            "estado_revolut": (linha.get(COL["estado"]) or "").strip().upper(),
            "tipo": (linha.get(COL["tipo"]) or "").strip(),
            "comerciante": (linha.get(COL["comerciante"]) or "").strip(),
            "pagador": (linha.get(COL["pagador"]) or "").strip(),
            "cartao": ("…" + cartao[-4:]) if cartao else "",   # só os 4 últimos dígitos
            "moeda_orig": (linha.get(COL["moeda_orig"]) or "").strip(),
            "valor_orig": valor_orig,
            "valor": valor,
            "partes": [valor],
            "n_recibos_revolut": int(n_recibos),
            "descricao": linha.get(COL["descricao"], ""),
            "categoria": linha.get(COL["categoria"], ""),
            "recibos": list(anexos),
            "erro_extrato": erro,
        }
        transacoes.append(t)
        if id_trans:
            por_id[id_trans] = t

    # Ficheiros com expenseID que não existe no extrato também ficam "soltos"
    soltos += [f for lista in por_despesa.values() for f in lista if f not in usados]
    return transacoes, soltos
