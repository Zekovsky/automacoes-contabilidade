"""
classificar.py: lê cada fatura e decide para que pasta vai.

Regras (confirmadas pelo sócio a 06/11/2026):
  1. Repetida (o mesmo documento já apareceu nesta ou noutra exportação) -> LIXO\\Repetidos
  2. Passada ao NIF da empresa (inclui PPR de grupo e donativos)          -> EMPRESA
  3. Ginásio                                                              -> LIXO\\Ginasios
  4. Passada ao NIF de uma pessoa                                         -> PESSOAS\\<pessoa>
  5. Tudo o resto (outra empresa, consumidor final, ilegível)            -> DÚVIDAS
Primeiro lê-se o QR fiscal (diz o NIF a quem a fatura está passada); se não houver, o texto.
"""

import hashlib
import re
import unicodedata
from pathlib import Path

from recibos import (abrir_paginas, interpretar_qr, interpretar_texto, ler_qr_texto, ler_texto,
                     limpar_nif, nif_valido)

EMPRESA, PESSOA, DUVIDA, LIXO = "EMPRESA", "PESSOA", "DÚVIDAS", "LIXO"
CONSUMIDOR_FINAL = "999999990"

_PALAVRAS_NIF = re.compile(r"NIF|N\.I\.F|CONTRIBUINTE|CONTRIB|V/N", re.I)
_PALAVRAS_TELEFONE = re.compile(r"TEL|TLF|TLM|TELEFONE|TELEM|CHAMADA|FAX", re.I)
_RE_NUM_DOC = re.compile(r"\b((?:FT|FR|FS|VD|RC|RQ|NC|COR|FA)\s*[A-Z0-9.\-]*\s*/\s*\d+)")
_GENERICAS = ("ATCUD", "FATURA", "FACTURA", "RECIBO", "ORIGINAL", "DUPLICADO", "PAG", "PÁG",
              "EXMO", "BENEF", "IDENTIFICA", "DOCUMENTO", "DATA", "NIF", "CONTRIBUINTE")


def sem_acentos(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", texto or "") if not unicodedata.combining(c))


def pessoa_singular(nif: str) -> bool:
    """NIF de pessoa (começa por 1, 2, 3 ou 45). Empresas começam por 5, 6, 7, 8 ou 9."""
    return bool(nif) and (nif[0] in "123" or nif.startswith("45"))


def _valor(texto: str):
    """'1.066,01' / '0.66' / '250' -> número."""
    t = texto.strip()
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return round(float(t), 2)
    except ValueError:
        return None


def _nifs_com_pontos(texto: str):
    """Todos os NIFs válidos do texto, com uma pontuação: perto de 'NIF'/'Contribuinte' sobe,
    perto de 'Telefone' desce (para não confundir números de telefone com NIFs)."""
    linhas = texto.splitlines()
    resultado = {}
    for i, linha in enumerate(linhas):
        compacta = re.sub(r"(?<=\d)[ .](?=\d)", "", linha)
        for nif in re.findall(r"(?<!\d)(\d{9})(?!\d)", compacta):
            if not nif_valido(nif):
                continue
            pontos = 0
            if _PALAVRAS_NIF.search(linha):
                pontos += 2
            elif any(_PALAVRAS_NIF.search(linhas[j]) for j in (i - 1, i + 1) if 0 <= j < len(linhas)):
                pontos += 1
            if _PALAVRAS_TELEFONE.search(linha):
                pontos -= 3
            resultado[nif] = max(pontos, resultado.get(nif, -99))
    return resultado


def _nome_no_texto(texto: str, nome_empresa: str) -> str | None:
    """Tenta encontrar o nome do cliente no texto (linha a seguir a 'Exmo', ou 'Nome: ...')."""
    linhas = [l.strip() for l in texto.splitlines() if l.strip()]
    candidatos = []
    for i, l in enumerate(linhas):
        m = re.match(r"^nome\s*:\s*(.+)$", l, re.I)
        if m:
            candidatos.append(m.group(1))
        if re.match(r"^exmo", l, re.I):
            resto = re.sub(r"^exmo[^ ]*\s*(sr[^ ]*|senhor[^ ]*)?", "", l, flags=re.I).strip(" .:")
            candidatos += [resto] if len(resto) > 4 else []
            if i + 1 < len(linhas):
                candidatos.append(linhas[i + 1])
    empresa = sem_acentos(nome_empresa).upper()
    for c in candidatos:
        c = re.sub(r"^\d+\s*-\s*", "", c).strip()          # '000000114 - Nome Apelido'
        if (len(c) >= 5 and not re.search(r"\d", c) and len(c.split()) >= 1
                and empresa.split()[0] not in sem_acentos(c).upper()):
            return c
    return None


def _fornecedor_no_texto(texto: str) -> str | None:
    """Nome do fornecedor: a primeira linha 'com letras' que não é um título genérico."""
    for l in texto.splitlines()[:15]:
        l = l.strip()
        if len(re.findall(r"[A-Za-zÀ-ÿ]", l)) < 4:
            continue
        if any(sem_acentos(l).upper().startswith(g) for g in _GENERICAS):
            continue
        return l[:60]
    return None


def ler_fatura(caminho: Path, nif_empresa: str) -> dict:
    """Lê a fatura e devolve os dados (sem decidir ainda a pasta)."""
    f = {"ficheiro": caminho, "origem": "ilegível", "nif_emitente": None, "nif_cliente": None,
         "num_doc": None, "data": None, "total": None, "texto": "", "erro": None}
    try:
        paginas = abrir_paginas(caminho)
    except Exception:
        f["erro"] = "o ficheiro não abre (danificado ou formato não suportado)"
        f["chave"] = "H|" + hashlib.sha1(caminho.read_bytes()).hexdigest()
        return f
    try:
        qr = ler_qr_texto(paginas)
    except Exception:
        qr = None
    try:
        f["texto"] = ler_texto(caminho, paginas)
    except Exception:
        f["texto"] = ""
    texto = f["texto"]

    if qr:
        d = interpretar_qr(qr)
        f.update(origem="QR", nif_emitente=d["nif_emitente"], nif_cliente=d["nif_adquirente"],
                 num_doc=re.sub(r"\s+", " ", d["num_doc"] or "").strip() or None,
                 data=d["data"], total=d["total"])
    elif texto.strip():
        d = interpretar_texto(texto, nif_empresa)
        f.update(origem="texto", data=d["data"], total=d["total"])
        m = _RE_NUM_DOC.search(texto)
        f["num_doc"] = re.sub(r"\s+", " ", m.group(1)) if m else None

    # Valor pago: nos seguros o QR só tem os encargos; o prémio pago vem no texto
    m = re.search(r"PR[ÉE]MIO TOTAL:?\s*(?:\(1\))?\s*([\d.,]+)\s*€", texto)
    if m:
        f["premio"] = _valor(m.group(1))
    if f["total"] is None:
        m = re.search(r"quantia de\s+([\d.,]+)", texto, re.I)
        if m:
            f["total"] = _valor(m.group(1).rstrip("."))
    m = re.findall(r"\d{2}/\d{6}\s+(.+?)\s+\d{2}/\d{2}/\d{4}", texto)
    f["participantes"] = [re.sub(r"\s+", " ", p).strip() for p in m]

    # Sem QR: procurar no texto o NIF do cliente
    if f["origem"] == "texto":
        pontos = _nifs_com_pontos(texto)
        if nif_empresa in pontos:
            f["nif_cliente"] = nif_empresa
        else:
            pessoas = {n: p for n, p in pontos.items() if pessoa_singular(n) and p >= 1}
            if pessoas:
                melhor = max(pessoas.values())
                topo = [n for n, p in pessoas.items() if p == melhor]
                if len(topo) == 1:
                    f["nif_cliente"] = topo[0]
                else:
                    f["erro"] = "aparecem vários NIFs de pessoas: " + ", ".join(topo)
        if not f["nif_emitente"]:
            empresas = [n for n, p in pontos.items() if not pessoa_singular(n) and n != nif_empresa]
            f["nif_emitente"] = empresas[0] if empresas else None

    # Chave para detetar repetidas (o mesmo documento enviado mais de uma vez)
    if f["origem"] == "QR" and f["num_doc"]:
        f["chave"] = f"Q|{f['nif_emitente']}|{f['num_doc']}"
    elif f["num_doc"] and f["total"] is not None:
        f["chave"] = f"T|{f['num_doc']}|{f['total']:.2f}"
    elif texto.strip():
        f["chave"] = "X|" + hashlib.sha1(re.sub(r"\s+", "", texto).encode("utf-8")).hexdigest()
    else:
        f["chave"] = "H|" + hashlib.sha1(caminho.read_bytes()).hexdigest()
    return f


def decidir(f: dict, cfg, nomes: dict, fornecedores: dict, ja_visto: str | None) -> None:
    """Preenche f['fica'], f['motivo'], f['fornecedor'], f['cliente'] (nome) e f['pessoa'] (pasta)."""
    texto = f["texto"]
    f["fornecedor"] = (fornecedores.get(f["nif_emitente"] or "") or _fornecedor_no_texto(texto)
                       or (f"NIF {f['nif_emitente']}" if f["nif_emitente"] else "Fornecedor desconhecido"))
    nif = f["nif_cliente"]
    if nif == cfg.nif:
        f["cliente"] = cfg.nome_empresa
    elif nif and nif in nomes:
        f["cliente"] = nomes[nif]
    else:
        f["cliente"] = _nome_no_texto(texto, cfg.nome_empresa) or ""
    f["nome_confirmado"] = nif in nomes or nif == cfg.nif
    obs = []
    if f.get("premio") is not None and f["total"] is not None and abs(f["premio"] - f["total"]) > 0.005:
        obs.append(f"Seguro: o prémio pago foi {f['premio']:.2f} €; a fatura (QR) só tem os encargos "
                   f"({f['total']:.2f} €)".replace(".", ","))
    if f["participantes"]:
        obs.append("Participantes: " + ", ".join(f["participantes"]))
    if f["origem"] == "texto" and f["ficheiro"].suffix.lower() not in (".pdf",):
        obs.append("Fotografia sem QR: confirmar o valor e o fornecedor na fatura")
    f["obs"] = "; ".join(obs)

    # sem espaços dos dois lados: a leitura de fotografias às vezes cola as palavras
    alvo = re.sub(r"\s+", "", sem_acentos(texto + " " + f["fornecedor"])).upper()
    ginasio = next((g for g in cfg.ginasios if re.sub(r"\s+", "", sem_acentos(g)).upper() in alvo), None)

    if ja_visto:
        f["fica"], f["motivo"], f["sub"] = LIXO, f"Repetida: {ja_visto}", ["Repetidos"]
    elif nif == cfg.nif:
        f["fica"], f["motivo"], f["sub"] = EMPRESA, "Passada à empresa", []
    elif ginasio:
        f["fica"], f["motivo"] = LIXO, f"Ginásio ({ginasio}): não é preciso"
        f["sub"] = ["Ginasios", ginasio, pasta_pessoa(f)]
    elif nif and pessoa_singular(nif):
        f["fica"], f["motivo"], f["sub"] = PESSOA, "Passada a uma pessoa", [pasta_pessoa(f)]
        if not f["nome_confirmado"]:
            f["motivo"] += " (nome por confirmar: acrescentar ao nomes.csv)"
    else:
        if nif == CONSUMIDOR_FINAL or (f["origem"] != "ilegível" and not nif and f["cliente"]):
            motivo = "Fatura sem NIF (consumidor final)"
        elif nif:
            motivo = f"Passada a outra empresa (NIF {nif}), não à {cfg.nome_empresa} nem a uma pessoa"
        elif f["origem"] == "ilegível":
            motivo = "Não consegui ler a fatura: " + (f["erro"] or "sem QR e sem texto legível")
        else:
            motivo = "Não encontrei a quem está passada" + (f": {f['erro']}" if f["erro"] else "")
        f["fica"], f["motivo"], f["sub"] = DUVIDA, motivo, []


def pasta_pessoa(f: dict) -> str:
    nome = f["cliente"] or "Nome desconhecido"
    if f["nif_cliente"] and f["nif_cliente"] != CONSUMIDOR_FINAL:
        return f"{nome} ({f['nif_cliente']})"
    return f"{nome} (sem NIF)"
