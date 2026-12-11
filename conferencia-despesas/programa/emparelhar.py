"""
emparelhar.py — Confere cada recibo com a sua transação e decide o estado.

REGRA DE OURO: só fica CONFERIDA o que não tem dúvida nenhuma.
Qualquer dúvida, por pequena que seja, vai para Dúvidas ou Problemas.

  CONFERIDA  recibo lido pelo QR fiscal, valor igual ao cêntimo, data dentro da
             tolerância, NIF da empresa, documento é fatura, recibo não repetido,
             e o recibo estava anexado à própria transação no Revolut.
  DÚVIDA     precisa de uma pessoa: leitura por texto/API, diferença de valor,
             data fora, foto ilegível, recibo encontrado por valor e data.
  PROBLEMA   erro certo: recibo colado na transação errada, NIF errado,
             documento que não é fatura, recibo repetido, transação sem recibo.
  OUTRA      transação que não precisa de recibo e não tem (ex.: transferências).
"""

from extrato import ESTADOS_ANULADOS

CONFERIDA, DUVIDA, PROBLEMA, OUTRA = "Conferida", "Dúvida", "Problema", "Outra"
NIF_CONSUMIDOR_FINAL = "999999990"

# Tipos de documento no QR (campo D) que são faturas válidas para a contabilidade
TIPOS_FATURA = {"FT": "fatura", "FS": "fatura simplificada", "FR": "fatura-recibo"}
NOMES_TIPOS = {"CM": "consulta de mesa", "FP": "fatura pró-forma", "OR": "orçamento",
               "NC": "nota de crédito", "ND": "nota de débito", "GR": "guia de remessa",
               "GT": "guia de transporte", "RG": "recibo", "PP": "pré-pagamento"}

_GRAVIDADE = {None: 0, CONFERIDA: 1, OUTRA: 1, DUVIDA: 2, PROBLEMA: 3}


def _marcar(t, estado, motivo):
    """Junta um motivo à transação e fica com o estado mais grave."""
    if motivo and motivo not in t["motivos"]:
        t["motivos"].append(motivo)
    if _GRAVIDADE[estado] > _GRAVIDADE[t["estado"]]:
        t["estado"] = estado


def _igual(a, b):
    """Valores iguais ao cêntimo."""
    return a is not None and b is not None and abs(a - b) < 0.005


def _valores_transacao(t):
    """Valores aceites para esta transação: total, moeda original e partes (se dividida)."""
    alvos = [t["valor"]]
    if t["moeda_orig"] and t["moeda_orig"] != "EUR":
        alvos.append(t["valor_orig"])
    if len(t.get("partes", [])) > 1:
        alvos += t["partes"]
    return [v for v in alvos if v is not None]


def _eur(v):
    return f"{v:.2f} €" if v is not None else "? €"


def valor_bate(leitura, t) -> bool:
    """O recibo tem o mesmo valor que a transação? (em EUR ou na moeda original)"""
    alvos = _valores_transacao(t)
    if any(_igual(leitura.get("total"), v) for v in alvos):
        return True
    # Leitura por texto: o valor da transação aparece escrito no recibo
    if leitura["origem"] == "texto":
        return any(_igual(x, v) for x in leitura.get("todos_valores", []) for v in alvos)
    return False


def dias_diferenca(leitura, t):
    """
    Menor diferença (em dias) entre a data do recibo e a data da compra/conclusão.
    No texto podem aparecer várias datas: usamos a mais próxima da transação.
    """
    datas_recibo = leitura.get("datas_encontradas") or ([leitura["data"]] if leitura.get("data") else [])
    datas_trans = [d for d in (t["data"], t["data_conclusao"]) if d]
    if not datas_recibo or not datas_trans:
        return None
    return min(abs((r - d).days) for r in datas_recibo for d in datas_trans)


def candidatas(leitura, transacoes, cfg, excluir=None):
    """Transações com o mesmo valor e data até 'tolerancia_dias' de diferença."""
    if leitura.get("total") is None:
        return []
    res = []
    for t in transacoes:
        if t is excluir or t["data"] is None or t["valor"] is None:
            continue
        if not any(_igual(leitura["total"], v) for v in _valores_transacao(t)):
            continue
        dd = dias_diferenca(leitura, t)
        if dd is None or dd <= cfg.tolerancia_dias:
            res.append(t)
    return res


def chave_recibo(leitura):
    """Identificação única de uma fatura: NIF do emitente + número do documento (só QR)."""
    if leitura["origem"] == "QR" and leitura.get("nif_emitente") and leitura.get("num_doc"):
        return f"{leitura['nif_emitente']}|{leitura['num_doc']}"
    return None


def _desc(t):
    """Descrição curta de uma transação, para as notas."""
    data = f"{t['data']:%d/%m}" if t["data"] else "??/??"
    return f"{data} {t['comerciante']} {_eur(t['valor'])} ({t['pagador']})"


def _mesma_fatura(l, leituras):
    """Este recibo (QR) já está entre estas leituras? (mesma fatura, ou mesmo ficheiro)"""
    k = chave_recibo(l)
    return any(x["ficheiro"] == l["ficheiro"] or (k and chave_recibo(x) == k) for x in leituras)


def _verificar_recibo(t, l, cfg):
    """Verificações de um recibo cujo valor já bate com a transação."""
    # Documento e NIF (só o QR e a API dizem isto com clareza)
    if l["origem"] == "QR":
        tipo = l.get("tipo_doc")
        if tipo not in TIPOS_FATURA:
            nome = NOMES_TIPOS.get(tipo, "documento desconhecido")
            _marcar(t, PROBLEMA, f"o documento não é uma fatura ({tipo} = {nome}): pedir a fatura")
        if l.get("_campos", {}).get("E") == "A":
            _marcar(t, PROBLEMA, "a fatura está anulada")
    if l["origem"] in ("QR", "API"):
        nif = l.get("nif_adquirente")
        if not nif or nif in (NIF_CONSUMIDOR_FINAL, "0"):
            _marcar(t, PROBLEMA, "fatura sem o NIF da empresa (consumidor final)")
        elif nif != cfg.nif:
            _marcar(t, PROBLEMA, f"fatura com NIF errado ({nif})")

    # Data
    dd = dias_diferenca(l, t)
    if dd is not None and dd > cfg.tolerancia_dias:
        _marcar(t, DUVIDA, f"data do recibo difere {dd} dias da transação: confirmar")
        l["precisa_api"] = l["origem"] == "texto"
    elif dd is None and l["origem"] != "texto":
        _marcar(t, DUVIDA, "não consegui ler a data do recibo: confirmar")

    # Origem da leitura: só o QR é 100% fiável. Por texto = confirmação rápida.
    if l["origem"] == "texto":
        falta = [x for x, ok in (("data", dd is not None), ("NIF da empresa", l.get("nif_adquirente"))) if not ok]
        aviso = f" (não encontrei: {' nem '.join(falta)})" if falta else ""
        _marcar(t, DUVIDA, f"lido por texto: abrir o recibo e confirmar total {_eur(l.get('total'))}, "
                           f"data e NIF{aviso}")
        if falta:
            l["precisa_api"] = True
    elif l["origem"] == "API":
        _marcar(t, DUVIDA, f"lido pela API: abrir o recibo e confirmar total {_eur(l.get('total'))} e NIF")


def conferir(transacoes, leituras, soltos, cfg, historico=None):
    """
    transacoes: lista do extrato.py (cada uma com 'recibos' = ficheiros anexados)
    leituras:   dicionário ficheiro -> resultado de recibos.ler_recibo
    soltos:     ficheiros de recibo não anexados a nenhuma transação
    historico:  dicionário chave_recibo -> descrição, de recibos de outros meses
    Preenche em cada transação: estado, motivos, leituras.
    Devolve a lista de recibos sem transação.
    """
    historico = historico or {}
    for l in leituras.values():     # limpa marcas de uma volta anterior
        l["precisa_api"] = False
        l.pop("nota", None)
        l.pop("estado", None)
    for t in transacoes:
        t["estado"] = None
        t["motivos"] = []
        t["leituras"] = []          # recibos que ficaram associados a esta transação
        anulada = t.get("estado_revolut") in ESTADOS_ANULADOS
        t["obrigatorio"] = t["tipo"] in cfg.tipos_obrigatorios and not anulada

    # --- 0) Avisos sobre a própria transação --------------------------------
    for t in transacoes:
        if t.get("erro_extrato"):
            _marcar(t, DUVIDA, f"{t['erro_extrato']}: confirmar no Revolut")
        if len(t.get("partes", [])) > 1:
            _marcar(t, DUVIDA, f"despesa dividida em {len(t['partes'])} partes no Revolut: "
                               f"confirmar o valor total")
        if t["moeda_orig"] and t["moeda_orig"] != "EUR" and t["recibos"]:
            _marcar(t, DUVIDA, f"pagamento em moeda estrangeira ({t['moeda_orig']} {t['valor_orig']}): "
                               f"confirmar o recibo")
        estado = t.get("estado_revolut")
        if estado in ESTADOS_ANULADOS and t["recibos"]:
            _marcar(t, DUVIDA, f"transação anulada no Revolut ({estado}) mas tem recibo: confirmar")
        elif estado == "PENDING":
            _marcar(t, DUVIDA, "transação ainda pendente no Revolut: confirmar")

    mal_colados = []                # (leitura, transação onde estava colado, transação certa)

    # --- 1) Recibos já anexados no Revolut ---------------------------------
    for t in transacoes:
        if not t["recibos"]:
            continue
        lidas = [leituras[f] for f in t["recibos"]]

        # Sem valor no extrato não há nada para comparar: fica tudo para uma pessoa ver
        if t["valor"] is None or t["data"] is None:
            t["leituras"] += lidas
            continue

        # Vários recibos na mesma transação: pode ser a soma que bate
        soma = None
        if len(lidas) > 1 and all(l.get("total") is not None for l in lidas):
            soma = round(sum(l["total"] for l in lidas), 2)

        colados_aqui = []
        for l in lidas:
            por_texto = l["origem"] in ("texto", "ilegível")

            if valor_bate(l, t) or _igual(soma, t["valor"]):
                t["leituras"].append(l)
                if not valor_bate(l, t):
                    _marcar(t, DUVIDA, f"{len(lidas)} recibos somam {soma:.2f} €: confirmar")
                elif por_texto and not any(_igual(l.get("total"), v) for v in _valores_transacao(t)):
                    # O valor da transação aparece no recibo: fica esse como total lido
                    l["total"] = next(v for v in _valores_transacao(t)
                                      if any(_igual(x, v) for x in l["todos_valores"]))
                _verificar_recibo(t, l, cfg)
                continue

            # O valor NÃO bate
            if l.get("total") is None:
                t["leituras"].append(l)
                motivo = l.get("erro") or "foto ilegível?"
                _marcar(t, DUVIDA, f"não consegui ler o recibo ({motivo}): abrir e confirmar")
                l["precisa_api"] = True
                continue

            cands = candidatas(l, transacoes, cfg, excluir=t)
            if len(cands) == 1 and l["origem"] == "QR":
                # Certeza: o QR diz outro valor e há exatamente uma transação com esse valor e data
                colados_aqui.append((l, cands[0]))
                continue

            t["leituras"].append(l)
            lido = "lido por texto, " if por_texto else ""
            if len(cands) == 1:
                _marcar(t, DUVIDA, f"{lido}recibo de {_eur(l['total'])}: talvez seja de {_desc(cands[0])}")
            elif len(cands) > 1:
                _marcar(t, DUVIDA, f"{lido}recibo de {_eur(l['total'])} com {len(cands)} transações candidatas")
            else:
                _marcar(t, DUVIDA, f"valor diferente ({lido}recibo {_eur(l['total'])} vs "
                                   f"transação {_eur(t['valor'])}): abrir e confirmar")
            l["precisa_api"] = por_texto

        for l, certa in colados_aqui:
            if t["leituras"]:
                _marcar(t, PROBLEMA, f"tem também anexado o recibo de {_desc(certa)}: retirar no Revolut")
            else:
                _marcar(t, PROBLEMA, f"recibo colado na transação errada: é de {_desc(certa)}")
            mal_colados.append((l, t, certa))

    # --- 2) Recibos colados na transação errada: sugeridos à transação certa --
    for l, origem, destino in mal_colados:
        l["nota"] = f"estava colado em {_desc(origem)}"
        if _mesma_fatura(l, destino["leituras"]):
            continue                # a transação certa já tem este recibo: nada a fazer nela
        destino["leituras"].append(l)
        _marcar(destino, DUVIDA, f"o recibo desta despesa está colado em {_desc(origem)}: "
                                 f"confirmar e corrigir no Revolut")
        _verificar_recibo(destino, l, cfg)

    # --- 3) Recibos soltos (sem transação no Revolut) -----------------------
    sem_transacao = []
    for f in soltos:
        l = leituras[f]
        dono = next((t for t in transacoes if _mesma_fatura(l, t["leituras"])), None) \
            if chave_recibo(l) else None
        if dono:
            # Cópia de um recibo que já está anexado no Revolut
            l["nota"] = f"cópia de um recibo já anexado em {_desc(dono)}: pode ignorar"
            l["estado"] = "repetido"
            sem_transacao.append(l)
            continue
        cands = candidatas(l, transacoes, cfg)
        if len(cands) > 1:
            # Preferir a única candidata que ainda não tem recibo
            sem_recibo = [c for c in cands if not c["leituras"]]
            if len(sem_recibo) == 1:
                cands = sem_recibo
        if len(cands) == 1:
            t = cands[0]
            l["nota"] = "recibo solto"
            t["leituras"].append(l)
            _marcar(t, DUVIDA, "recibo solto encontrado por valor e data: confirmar e anexar no Revolut")
            _verificar_recibo(t, l, cfg)
        else:
            if len(cands) > 1:
                l["nota"] = "várias candidatas: " + "; ".join(_desc(c) for c in cands)
                l["estado"] = DUVIDA
            elif l.get("total") is not None:
                l["nota"] = "nenhuma transação com este valor e data"
            else:
                l["nota"] = f"não consegui ler o recibo ({l.get('erro') or 'foto ilegível?'})"
            sem_transacao.append(l)
            if l["origem"] in ("texto", "ilegível"):
                l["precisa_api"] = True

    # --- 4) Recibos repetidos (no mesmo mês ou em meses anteriores) ---------
    onde = {}                       # chave -> lista de (transação, leitura)
    for t in transacoes:
        for l in t["leituras"]:
            k = chave_recibo(l)
            if k:
                onde.setdefault(k, []).append((t, l))
    for k, usos in onde.items():
        trans_distintas = {id(t) for t, _ in usos}
        for t, l in usos:
            outras = [o for o, _ in usos if o is not t]
            if len(trans_distintas) > 1 and outras:
                _marcar(t, PROBLEMA, f"recibo repetido: a mesma fatura ({l['num_doc']}) "
                                     f"está também em {_desc(outras[0])}")
            elif len(usos) > 1:
                _marcar(t, DUVIDA, "a mesma fatura está anexada mais do que uma vez nesta despesa")
            if k in historico:
                _marcar(t, PROBLEMA, f"recibo repetido: a fatura {l['num_doc']} já foi usada em {historico[k]}")

    # --- 5) Estado final de cada transação ----------------------------------
    for t in transacoes:
        if not t["leituras"]:
            if t["obrigatorio"]:
                if t["recibos"]:
                    _marcar(t, PROBLEMA, "sem recibo próprio")
                elif t.get("n_recibos_revolut", 0) > 0:
                    # O Revolut diz que tem recibo mas o ficheiro não veio no zip
                    _marcar(t, DUVIDA, f"o Revolut indica {t['n_recibos_revolut']} recibo(s) mas o ficheiro "
                                       f"não veio no zip: exportar de novo com os recibos")
                else:
                    _marcar(t, PROBLEMA, "transação sem recibo")
            elif t.get("estado_revolut") in ESTADOS_ANULADOS:
                _marcar(t, OUTRA, f"transação anulada/recusada no Revolut ({t['estado_revolut']})")
            elif t["estado"] is None:
                _marcar(t, OUTRA, "sem recibo (não obrigatório para este tipo)")
        if t["estado"] is None:
            t["estado"] = CONFERIDA

    return sem_transacao
