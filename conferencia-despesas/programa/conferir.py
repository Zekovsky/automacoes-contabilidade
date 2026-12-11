"""
conferir.py — Programa principal.

Como usar:
  - Versão portátil (escritório): arrastar o zip do Revolut (ou a pasta do mês)
    para cima do conferir.bat.
  - Aqui no desenvolvimento:  .venv\\Scripts\\python.exe conferir.py dados.2026-09

Entrada: o zip exportado do Revolut, ou a pasta do mês que o contém.
Saída:   conferencia_<mês>.xlsx dentro da pasta do mês.
"""

import configparser
import csv
import os
import re
import shutil
import sys
import time
import traceback
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path

from extrato import ErroUtilizador, encontrar_extrato, ler_extrato, listar_recibos
from recibos import QR_ERRO, ler_recibo, ler_recibo_api, limpar_nif, nif_valido, ocr_disponivel
from emparelhar import conferir, chave_recibo, CONFERIDA, DUVIDA, PROBLEMA, OUTRA
from relatorio import escrever_excel
from pdfs import PASTA_PDFS, gerar_pdfs, verificar_pasta_livre

# Pasta onde está o config.ini: ao lado deste ficheiro ou uma pasta acima
# (na versão portátil, os .py estão em "programa\" e o config.ini fica na pasta da empresa)
_aqui = Path(__file__).resolve().parent
PASTA_PROGRAMA = _aqui if (_aqui / "config.ini").exists() else _aqui.parent

FICHEIRO_HISTORICO = "recibos_lidos.csv"   # lista das faturas (QR) de cada mês
PASTA_ZIPS_ANTIGOS = "zips_antigos"


# ---------------------------------------------------------------------------
# Configuração
# ---------------------------------------------------------------------------

class Config:
    """Lê o config.ini e guarda as opções com nomes simples."""

    def __init__(self, caminho: Path):
        texto = None
        # O Bloco de Notas pode gravar em UTF-8 (com ou sem BOM) ou em ANSI
        for codificacao in ("utf-8-sig", "cp1252"):
            try:
                texto = caminho.read_text(encoding=codificacao)
                break
            except UnicodeDecodeError:
                continue
        c = configparser.ConfigParser(inline_comment_prefixes=(";",))
        try:
            c.read_string(texto)
        except configparser.Error as erro:
            raise ErroUtilizador(f"O ficheiro config.ini tem um erro de escrita:\n{erro}")

        self.nif = limpar_nif(c.get("empresa", "nif", fallback="")) or ""
        if not nif_valido(self.nif):
            raise ErroUtilizador(f"O NIF da empresa no config.ini ('{self.nif}') não é um NIF válido.")
        try:
            self.tolerancia_dias = c.getint("conferencia", "tolerancia_dias", fallback=3)
        except ValueError:
            raise ErroUtilizador("No config.ini, 'tolerancia_dias' tem de ser um número inteiro (ex.: 3).")
        if not 0 <= self.tolerancia_dias <= 31:
            raise ErroUtilizador("No config.ini, 'tolerancia_dias' tem de estar entre 0 e 31.")
        self.tipos_obrigatorios = {x.strip().upper() for x in
                                   c.get("conferencia", "tipos_com_recibo_obrigatorio",
                                         fallback="CARD_PAYMENT").split(",") if x.strip()}
        self.api_ligada = c.get("api", "api_ligada", fallback="nao").strip().lower() in ("sim", "yes", "true", "1")
        self.api_modelo = c.get("api", "modelo", fallback="claude-opus-5-5").strip()
        self.api_esforco = c.get("api", "esforco", fallback="low").strip()


def caminho_config(pasta: Path) -> Path:
    """config.ini da pasta da empresa (acima da pasta do mês) ou, se não houver, o do programa."""
    da_empresa = pasta.parent / "config.ini"
    caminho = da_empresa if da_empresa.exists() else PASTA_PROGRAMA / "config.ini"
    if not caminho.exists():
        raise ErroUtilizador(f"Falta o ficheiro config.ini (procurei em {pasta.parent} e em {PASTA_PROGRAMA}).")
    return caminho


# ---------------------------------------------------------------------------
# Preparar a pasta do mês
# ---------------------------------------------------------------------------

def _nome_do_mes(nome_zip: str) -> str:
    """'expenses_1_09_2026 - 30_09_2026' -> '2026-09' (mês da data final)."""
    datas = re.findall(r"(\d{1,2})_(\d{1,2})_(\d{4})", nome_zip)
    if datas:
        return f"{datas[-1][2]}-{int(datas[-1][1]):02d}"
    datas = re.findall(r"(\d{4})-(\d{2})-(\d{2})", nome_zip)
    if datas:
        return f"{datas[-1][0]}-{datas[-1][1]}"
    return nome_zip


def _validar_zip(caminho: Path):
    """Confirma que o zip abre, não está danificado e traz um extrato (CSV/Excel)."""
    try:
        with zipfile.ZipFile(caminho) as zf:
            nomes = zf.namelist()
            if zf.testzip() is not None:
                raise zipfile.BadZipFile
    except (zipfile.BadZipFile, OSError):
        raise ErroUtilizador(f"O zip '{caminho.name}' está danificado ou incompleto.\n"
                             "Volte a exportar do Revolut (e espere que a transferência termine).")
    if not any(n.lower().endswith((".csv", ".xlsx")) for n in nomes):
        raise ErroUtilizador(f"O zip '{caminho.name}' não traz nenhum extrato (CSV).\n"
                             "Confirme que é a exportação de DESPESAS do Revolut Business.")


def _arquivar_outros_zips(pasta: Path, manter: Path | None = None):
    """Move zips antigos da pasta do mês para 'zips_antigos' (nunca apaga nada)."""
    for z in pasta.glob("*.zip"):
        if manter and z.resolve() == manter.resolve():
            continue
        destino_dir = pasta / PASTA_ZIPS_ANTIGOS
        destino_dir.mkdir(exist_ok=True)
        destino = destino_dir / z.name
        if destino.exists():
            destino = destino_dir / f"{z.stem}_{datetime.now():%Y%m%d_%H%M%S}{z.suffix}"
        shutil.move(str(z), str(destino))
        print(f"   Zip anterior guardado em {pasta.name}\\{PASTA_ZIPS_ANTIGOS}\\{destino.name}")


def preparar_pasta(alvo: Path) -> Path:
    """
    Aceita o que foi arrastado para o conferir.bat:
      - um ZIP do Revolut -> cria a pasta do mês (ex.: 2026-09) na pasta da empresa e move o zip para lá
      - a PASTA do mês   -> usa-a tal como está
    Devolve a pasta do mês.
    """
    if alvo.is_dir():
        if alvo.name.lower() == "extraido":
            alvo = alvo.parent
        if (alvo / "config.ini").exists() or (alvo / "programa").is_dir() or (alvo / "python").is_dir():
            raise ErroUtilizador("Arrastou a pasta da EMPRESA (a do programa).\n"
                                 "Arraste o ZIP do Revolut, ou a pasta de um mês (ex.: 2026-09).")
        return alvo

    if alvo.suffix.lower() != ".zip":
        dica = " É um atalho: arraste o ficheiro zip verdadeiro." if alvo.suffix.lower() == ".lnk" else ""
        raise ErroUtilizador(f"'{alvo.name}' não é um zip nem uma pasta.{dica}")
    _validar_zip(alvo)

    nome = _nome_do_mes(alvo.stem)
    origem = alvo.parent
    # O zip já está dentro de uma pasta de mês?
    if origem.name == nome or (origem / "extraido").is_dir() or (origem / FICHEIRO_HISTORICO).exists():
        _arquivar_outros_zips(origem, manter=alvo)
        return origem

    # Pasta da empresa: onde está o zip (se tiver config.ini) ou a pasta do programa
    empresa = origem if (origem / "config.ini").exists() else PASTA_PROGRAMA
    pasta = empresa / nome
    pasta.mkdir(exist_ok=True)
    _arquivar_outros_zips(pasta)
    try:
        shutil.move(str(alvo), str(pasta / alvo.name))
    except OSError:
        raise ErroUtilizador(f"Não consegui mover o zip '{alvo.name}'. Ainda está a transferir ou aberto noutro programa?")
    print(f"   O zip foi arrumado na pasta do mês: {pasta}")
    return pasta


def extrair_zips(pasta: Path):
    """
    Extrai o zip do Revolut para pasta/extraido. Se o zip mudou desde a última vez
    (ex.: nova exportação com mais recibos), apaga a pasta extraido e extrai de novo.
    """
    zips = sorted(pasta.glob("*.zip"))
    if len(zips) > 1:
        raise ErroUtilizador(f"A pasta {pasta.name} tem {len(zips)} zips. Deixe lá só o zip do Revolut deste mês\n"
                             f"(os outros podem ir para a subpasta '{PASTA_ZIPS_ANTIGOS}').")
    if not zips:
        return
    z = zips[0]
    destino = pasta / "extraido"
    marca = destino / ".zip_extraido.txt"
    assinatura = f"{z.name}|{z.stat().st_size}|{int(z.stat().st_mtime)}"
    if marca.exists() and marca.read_text(encoding="utf-8") == assinatura:
        return
    _validar_zip(z)
    if destino.exists():
        try:
            shutil.rmtree(destino)       # só contém o que o programa extraiu do zip
        except OSError:
            raise ErroUtilizador("Não consegui atualizar a pasta 'extraido': há algum recibo aberto?\n"
                                 "Feche os recibos e o Excel deste mês e volte a tentar.")
    destino.mkdir()
    print(f"   A extrair {z.name} ...")
    with zipfile.ZipFile(z) as zf:
        zf.extractall(destino)
    marca.write_text(assinatura, encoding="utf-8")


# ---------------------------------------------------------------------------
# Histórico de faturas (para detetar repetidas entre meses)
# ---------------------------------------------------------------------------

def carregar_historico(pasta: Path, avisos: list) -> dict:
    """Lê os recibos_lidos.csv das OUTRAS pastas de meses (ao lado desta)."""
    historico = {}
    for ficheiro in pasta.parent.glob(f"*/{FICHEIRO_HISTORICO}"):
        if ficheiro.parent.resolve() == pasta.resolve():
            continue
        try:
            with open(ficheiro, encoding="utf-8-sig", newline="") as f:
                for linha in csv.DictReader(f, delimiter=";"):
                    historico[linha["chave"]] = (f"{linha['mes']} ({linha['data']} {linha['comerciante']} "
                                                 f"{linha['valor']} €, {linha['pagador']})")
        except Exception:
            avisos.append(f"Não consegui ler {ficheiro.parent.name}\\{FICHEIRO_HISTORICO}: "
                          f"as faturas desse mês não foram comparadas.")
    return historico


def gravar_historico(pasta: Path, transacoes, avisos: list):
    """Grava a lista das faturas (QR) deste mês, para os meses seguintes compararem."""
    try:
        with open(pasta / FICHEIRO_HISTORICO, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["chave", "mes", "data", "comerciante", "valor", "pagador", "ficheiro"])
            for t in transacoes:
                for l in t["leituras"]:
                    k = chave_recibo(l)
                    if k:
                        data = f"{t['data']:%d/%m/%Y}" if t["data"] else ""
                        valor = f"{t['valor']:.2f}" if t["valor"] is not None else ""
                        w.writerow([k, pasta.name, data, t["comerciante"], valor, t["pagador"],
                                    l["ficheiro"].name])
    except OSError:
        avisos.append(f"Não consegui gravar {FICHEIRO_HISTORICO} (está aberto?). "
                      f"Os meses seguintes não vão poder comparar faturas com este.")


# ---------------------------------------------------------------------------
# Conferência de um mês
# ---------------------------------------------------------------------------

def processar(alvo: Path):
    inicio = time.time()
    avisos = []

    print("1) A preparar a pasta ...")
    pasta = preparar_pasta(alvo)
    cfg = Config(caminho_config(pasta))
    saida = pasta / f"conferencia_{pasta.name}.xlsx"
    if saida.exists():
        # Se o Excel deste mês estiver aberto, avisar já (e não só no fim)
        try:
            with open(saida, "a+b"):
                pass
        except PermissionError:
            raise ErroUtilizador(f"O ficheiro {saida.name} está aberto no Excel.\n"
                                 f"Feche-o e volte a arrastar o zip ou a pasta {pasta.name}.")
    if not verificar_pasta_livre(pasta):
        raise ErroUtilizador(f"Há algum PDF (ou a pasta {PASTA_PDFS}) aberto noutro programa.\n"
                             f"Feche-o e volte a arrastar o zip ou a pasta {pasta.name}.")
    extrair_zips(pasta)

    print("2) A ler o extrato ...")
    caminho_extrato = encontrar_extrato(pasta)
    ficheiros = listar_recibos(pasta)
    transacoes, soltos = ler_extrato(caminho_extrato, ficheiros)
    print(f"   {len(transacoes)} transações, {len(ficheiros)} ficheiros de recibo "
          f"({len(soltos)} não anexados a nenhuma transação)")

    # O Revolut diz que há recibos mas os ficheiros não vieram no zip?
    sem_ficheiro = sum(1 for t in transacoes if t["n_recibos_revolut"] > 0 and not t["recibos"])
    if sem_ficheiro:
        avisos.append(f"{sem_ficheiro} despesas têm recibo no Revolut mas o ficheiro não veio no zip. "
                      f"Exporte de novo do Revolut COM os recibos.")

    # Os leitores funcionam neste PC?
    if QR_ERRO:
        avisos.append("A leitura de QR não funciona neste PC: nenhuma despesa pode ficar Conferida. "
                      f"(Detalhe técnico: {QR_ERRO})")
    ocr_ok, ocr_erro = ocr_disponivel()
    if not ocr_ok:
        avisos.append("A leitura de texto não funciona neste PC: os recibos sem QR ficam como ilegíveis. "
                      f"(Detalhe técnico: {ocr_erro})")

    print("3) A ler os recibos neste PC (QR -> texto) ...")
    leituras = {}
    for i, f in enumerate(ficheiros, 1):
        leituras[f] = ler_recibo(f, cfg.nif)
        if i % 10 == 0 or i == len(ficheiros):
            print(f"   {i}/{len(ficheiros)}")

    # Confirmação do NIF da empresa: o NIF adquirente mais frequente nos QR
    nifs_qr = Counter(l["nif_adquirente"] for l in leituras.values() if l["origem"] == "QR")
    if nifs_qr:
        proposto, vezes = nifs_qr.most_common(1)[0]
        if proposto != cfg.nif and vezes > sum(nifs_qr.values()) / 2:
            avisos.append(f"O NIF que mais aparece nas faturas é {proposto} ({vezes} vezes), mas o config.ini "
                          f"tem {cfg.nif}. Confirme se o config.ini é desta empresa.")

    print("4) A conferir e emparelhar ...")
    historico = carregar_historico(pasta, avisos)
    if historico:
        print(f"   A comparar com {len(historico)} faturas de outros meses")
    sem_transacao = conferir(transacoes, leituras, soltos, cfg, historico)

    # c) API do Claude: só para os recibos lidos por texto que ficaram em dúvida
    para_api = [f for f, l in leituras.items() if l["precisa_api"]]
    if para_api and cfg.api_ligada:
        try:
            import anthropic  # noqa: F401
            pronta = bool(os.environ.get("ANTHROPIC_API_KEY") or os.environ.get("ANTHROPIC_AUTH_TOKEN"))
        except ImportError:
            pronta = False
        if not pronta:
            avisos.append("A API está ligada no config.ini mas não está instalada/configurada neste PC: "
                          "não foi usada.")
        else:
            print(f"   API ligada: a enviar {len(para_api)} recibos para a API do Claude ...")
            for f in para_api:
                try:
                    nova = ler_recibo_api(f, cfg)
                except Exception as erro:
                    print(f"   Falhou a API em {f.name}: {erro}")
                    continue
                if nova:
                    leituras[f] = nova
            sem_transacao = conferir(transacoes, leituras, soltos, cfg, historico)   # nova volta

    origens = Counter(l["origem"] for l in leituras.values())
    estatisticas = {
        "mes": pasta.name,
        "extrato": caminho_extrato.name,
        "nif": cfg.nif,
        "avisos": avisos,
        "leitura": {
            "Recibos lidos por QR": origens.get("QR", 0),
            "Recibos lidos por texto (OCR)": origens.get("texto", 0),
            "Recibos lidos pela API": origens.get("API", 0),
            "Recibos ilegíveis": origens.get("ilegível", 0),
            ("Recibos enviados à API" if cfg.api_ligada
             else "Recibos que iriam para a API (API desligada)"): len(para_api),
        },
    }

    print(f"5) A criar os PDFs (pasta {PASTA_PDFS}) ...")
    try:
        pdfs, falhas = gerar_pdfs(pasta, transacoes, sem_transacao)
    except OSError:
        raise ErroUtilizador(f"Não consegui criar a pasta {PASTA_PDFS}: há algum PDF aberto?\n"
                             f"Feche-o e volte a arrastar o zip ou a pasta {pasta.name}.")
    if falhas:
        avisos.append(f"{falhas} recibo(s) não deram para converter em PDF (formato não suportado): "
                      f"ficaram na pasta {PASTA_PDFS} no formato original.")
    estatisticas["leitura"]["PDFs criados"] = len(pdfs) - falhas

    print("6) A escrever o Excel ...")
    try:
        escrever_excel(saida, transacoes, sem_transacao, estatisticas, pdfs)
    except PermissionError:
        raise ErroUtilizador(f"Não consegui gravar {saida.name}: está aberto no Excel?\n"
                             f"Feche-o e volte a arrastar o zip ou a pasta {pasta.name}.")
    gravar_historico(pasta, transacoes, avisos)

    # Resumo no ecrã
    estados = Counter(t["estado"] for t in transacoes)
    print()
    print(f"Pronto em {time.time() - inicio:.0f} s")
    print(f"Excel: {saida}")
    print(f"PDFs:  {pasta / PASTA_PDFS}")
    print(f"   Conferidas: {estados[CONFERIDA]}   Dúvidas: {estados[DUVIDA]}   "
          f"Problemas: {estados[PROBLEMA]}   Outras: {estados[OUTRA]}   "
          f"Recibos sem transação: {len(sem_transacao)}")
    for k, v in estatisticas["leitura"].items():
        print(f"   {k}: {v}")
    for aviso in avisos:
        print(f"\n   ATENÇÃO: {aviso}")


def main():
    if len(sys.argv) < 2:
        print("Como usar: arraste o zip do Revolut (ou a pasta do mês) para cima do conferir.bat")
        return 1
    codigo = 0
    for arg in sys.argv[1:]:        # se arrastar vários zips de uma vez, trata um de cada vez
        alvo = Path(arg).resolve()
        print(f"\n=== {alvo.name} ===")
        try:
            if not alvo.exists():
                raise ErroUtilizador(f"Não encontrei: {alvo}")
            processar(alvo)
        except ErroUtilizador as erro:
            print(f"\nNÃO FOI POSSÍVEL CONFERIR:\n{erro}")
            codigo = 1
        except Exception as erro:
            # Erro inesperado: mostra os detalhes para se poder corrigir
            traceback.print_exc()
            print(f"\nOcorreu um erro inesperado: {erro}\n"
                  f"Tire uma fotografia a este ecrã e envie-a a quem gere o programa.")
            codigo = 1
    return codigo


if __name__ == "__main__":
    sys.exit(main())
