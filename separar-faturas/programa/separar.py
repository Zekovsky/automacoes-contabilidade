"""
separar.py: programa principal.

Como usar (escritório): arrastar o zip da exportação Coverflex (ou a pasta) para cima do separar.bat.
Aqui no desenvolvimento:  python\\python.exe programa\\separar.py <zip ou pasta>

Entrada: o zip "..._contabilidade_AAAA-MM-DD_AAAA-MM-DD.zip" exportado da Coverflex, a pasta
         desse zip já descomprimida, ou a pasta de um período já separado (para voltar a separar).
Saída:   na pasta do período (ex.: "2026-01-01 a 2026-09-25"):
           Faturas separadas\\1 - Faturas da EMPRESA ... 4 - LIXO (nao e preciso)
           separacao_<período>.xlsx
"""

import configparser
import csv
import re
import shutil
import sys
import time
import traceback
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path

from recibos import (EXTENSOES_IMAGEM, EXTENSOES_PDF, QR_ERRO, limpar_nif, nif_valido, ocr_disponivel,
                     texto_do_pdf)
from classificar import DUVIDA, EMPRESA, LIXO, PESSOA, decidir, ler_fatura, pasta_pessoa
from relatorio import escrever_excel

_aqui = Path(__file__).resolve().parent
PASTA_PROGRAMA = _aqui if (_aqui / "config.ini").exists() else _aqui.parent

PASTA_SAIDA = "Faturas separadas"
PASTAS = {EMPRESA: "1 - Faturas da EMPRESA", PESSOA: "2 - Faturas das PESSOAS",
          DUVIDA: "3 - DUVIDAS", LIXO: "4 - LIXO (nao e preciso)"}
NAO_SAO_FATURAS = "Nao sao faturas"
FICHEIRO_HISTORICO = "faturas_lidas.csv"
PASTA_ZIPS_ANTIGOS = "zips_antigos"
EXTENSOES_FATURA = EXTENSOES_PDF | EXTENSOES_IMAGEM


class ErroUtilizador(Exception):
    """Erro com uma explicação simples para o funcionário (sem mensagens técnicas)."""


# ---------------------------------------------------------------------------
# Configuração e listas de nomes
# ---------------------------------------------------------------------------

def _ler_texto_bloco(caminho: Path) -> str:
    for codificacao in ("utf-8-sig", "cp1252"):      # o Bloco de Notas grava em UTF-8 ou em ANSI
        try:
            return caminho.read_text(encoding=codificacao)
        except UnicodeDecodeError:
            continue
    return caminho.read_text(encoding="utf-8", errors="replace")


class Config:
    def __init__(self, caminho: Path):
        if not caminho.exists():
            raise ErroUtilizador(f"Falta o ficheiro config.ini na pasta do programa ({PASTA_PROGRAMA}).")
        c = configparser.ConfigParser(inline_comment_prefixes=(";",))
        try:
            c.read_string(_ler_texto_bloco(caminho))
        except configparser.Error as erro:
            raise ErroUtilizador(f"O ficheiro config.ini tem um erro de escrita:\n{erro}")
        self.nif = limpar_nif(c.get("empresa", "nif", fallback="")) or ""
        if not nif_valido(self.nif):
            raise ErroUtilizador(f"O NIF da empresa no config.ini ('{self.nif}') não é um NIF válido.")
        self.nome_empresa = c.get("empresa", "nome", fallback="empresa").strip() or "empresa"
        self.ginasios = [g.strip() for g in c.get("regras", "ginasios", fallback="").split(",") if g.strip()]


def ler_lista(nome: str) -> dict:
    """Lê nomes.csv / fornecedores.csv (NIF;Nome). Linhas começadas por # são ignoradas."""
    caminho = PASTA_PROGRAMA / nome
    lista = {}
    if not caminho.exists():
        return lista
    for linha in _ler_texto_bloco(caminho).splitlines():
        if not linha.strip() or linha.lstrip().startswith("#") or ";" not in linha:
            continue
        nif, nome_ = linha.split(";", 1)
        nif = limpar_nif(nif)
        if nif and nome_.strip():
            lista[nif] = nome_.strip()
    return lista


# ---------------------------------------------------------------------------
# Preparar a pasta do período
# ---------------------------------------------------------------------------

def _nome_do_periodo(nome: str) -> str:
    """'Empresa_contabilidade_2026-01-01_2026-09-25' -> '2026-01-01 a 2026-09-25'."""
    datas = re.findall(r"\d{4}-\d{2}-\d{2}", nome)
    if len(datas) >= 2:
        return f"{datas[0]} a {datas[-1]}"
    if datas:
        return datas[0]
    return re.sub(r'[\\/:*?"<>|]', " ", nome).strip() or "exportacao"


def _e_exportacao(nomes) -> bool:
    """Uma exportação Coverflex tem uma pasta 'Faturas' ou ficheiros '<NIF>_<ano>_<nº>'."""
    return any(re.search(r"(^|/)faturas/", n.replace("\\", "/").lower()) or
               re.search(r"(^|/)\d{9}_\d{4}_\d+\.", n.replace("\\", "/")) for n in nomes)


def _validar_zip(caminho: Path):
    try:
        with zipfile.ZipFile(caminho) as zf:
            nomes = zf.namelist()
            if zf.testzip() is not None:
                raise zipfile.BadZipFile
    except (zipfile.BadZipFile, OSError):
        raise ErroUtilizador(f"O zip '{caminho.name}' está danificado ou incompleto.\n"
                             "Volte a exportar da Coverflex (e espere que a transferência termine).")
    if not _e_exportacao(nomes):
        raise ErroUtilizador(f"O zip '{caminho.name}' não parece uma exportação de contabilidade da Coverflex\n"
                             "(não tem a pasta 'Faturas').")


def _arquivar_outros_zips(pasta: Path, manter: Path | None = None):
    """Move zips antigos para 'zips_antigos' (nunca apaga nada)."""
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


def _e_pasta_de_periodo(p: Path) -> bool:
    """Uma pasta que o programa já usou (tem 'extraido' ou a lista de faturas lidas)."""
    return (p / "extraido").is_dir() or (p / FICHEIRO_HISTORICO).exists()


def preparar_pasta(alvo: Path, cfg) -> Path:
    """
    Aceita o que foi arrastado para o separar.bat:
      - o ZIP da Coverflex      -> cria a pasta do período ao lado do programa e move o zip para lá
      - a pasta da exportação   -> copia-a para a pasta do período (o original fica onde está)
      - a pasta de um período   -> volta a separar
    Devolve a pasta do período.
    """
    if alvo.is_dir():
        if alvo.name.lower() in ("extraido", PASTA_SAIDA.lower()):
            alvo = alvo.parent
        if alvo.resolve() == PASTA_PROGRAMA.resolve() or (alvo / "programa").is_dir():
            raise ErroUtilizador("Arrastou a pasta do PROGRAMA.\n"
                                 "Arraste o zip da Coverflex, a pasta da exportação ou a pasta de um período.")
        if _e_pasta_de_periodo(alvo):
            return alvo
        ficheiros = [str(p.relative_to(alvo)) for p in alvo.rglob("*") if p.is_file()]
        if not _e_exportacao(ficheiros) and len(list(alvo.glob("*.zip"))) == 1:
            return alvo                       # pasta com o zip lá dentro: separar a partir do zip
        if not _e_exportacao(ficheiros):
            raise ErroUtilizador(f"A pasta '{alvo.name}' não parece uma exportação da Coverflex\n"
                                 "(não tem a pasta 'Faturas').")
        confirmar_empresa(ficheiros, cfg)
        pasta = PASTA_PROGRAMA / _nome_do_periodo(alvo.name)
        pasta.mkdir(exist_ok=True)
        destino = pasta / "extraido"
        if destino.exists():
            shutil.rmtree(destino)
        print(f"   A copiar a pasta para {pasta} ...")
        shutil.copytree(alvo, destino)
        _arquivar_outros_zips(pasta)          # uma pasta nova substitui um zip antigo do mesmo período
        return pasta

    if alvo.suffix.lower() != ".zip":
        dica = " É um atalho: arraste o ficheiro verdadeiro." if alvo.suffix.lower() == ".lnk" else ""
        raise ErroUtilizador(f"'{alvo.name}' não é um zip nem uma pasta.{dica}")
    _validar_zip(alvo)
    with zipfile.ZipFile(alvo) as zf:
        confirmar_empresa(zf.namelist(), cfg)    # antes de mexer no zip
    nome = _nome_do_periodo(alvo.stem)
    origem = alvo.parent
    if origem.name == nome or _e_pasta_de_periodo(origem) and origem.resolve() != PASTA_PROGRAMA.resolve():
        _arquivar_outros_zips(origem, manter=alvo)
        return origem
    pasta = PASTA_PROGRAMA / nome
    pasta.mkdir(exist_ok=True)
    _arquivar_outros_zips(pasta)
    try:
        shutil.move(str(alvo), str(pasta / alvo.name))
    except OSError:
        raise ErroUtilizador(f"Não consegui mover o zip '{alvo.name}'. Ainda está a transferir ou aberto?")
    print(f"   O zip foi arrumado na pasta do período: {pasta}")
    return pasta


def extrair_zip(pasta: Path):
    """Extrai o zip para pasta\\extraido (de novo, se o zip mudou desde a última vez)."""
    zips = sorted(pasta.glob("*.zip"))
    if len(zips) > 1:
        raise ErroUtilizador(f"A pasta {pasta.name} tem {len(zips)} zips. Deixe lá só o zip deste período\n"
                             f"(os outros podem ir para a subpasta '{PASTA_ZIPS_ANTIGOS}').")
    destino = pasta / "extraido"
    if not zips:
        if not destino.is_dir():
            raise ErroUtilizador(f"A pasta {pasta.name} não tem o zip da Coverflex nem a pasta 'extraido'.")
        return
    z = zips[0]
    marca = destino / ".zip_extraido.txt"
    assinatura = f"{z.name}|{z.stat().st_size}|{int(z.stat().st_mtime)}"
    if marca.exists() and marca.read_text(encoding="utf-8") == assinatura:
        return
    _validar_zip(z)
    if destino.exists():
        try:
            shutil.rmtree(destino)
        except OSError:
            raise ErroUtilizador("Não consegui atualizar a pasta 'extraido': há algum ficheiro aberto?")
    destino.mkdir()
    print(f"   A extrair {z.name} ...")
    with zipfile.ZipFile(z) as zf:
        for info in zf.infolist():       # alguns zips trazem caminhos com '\': normalizar
            caminho = destino / Path(info.filename.replace("\\", "/"))
            if not caminho.resolve().is_relative_to(destino.resolve()):
                continue                 # caminho perigoso (fora da pasta): ignorar
            if info.is_dir() or info.filename.endswith(("/", "\\")):
                caminho.mkdir(parents=True, exist_ok=True)
                continue
            caminho.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info) as origem, open(caminho, "wb") as saida:
                shutil.copyfileobj(origem, saida)
    marca.write_text(assinatura, encoding="utf-8")


def listar(pasta: Path):
    """Devolve (faturas, outros documentos). As faturas são as da pasta 'Faturas'."""
    raiz = pasta / "extraido"
    todos = sorted(p for p in raiz.rglob("*") if p.is_file() and not p.name.startswith("."))
    faturas, outros = [], []
    for p in todos:
        partes = [x.lower() for x in p.relative_to(raiz).parts[:-1]]
        if "faturas" in partes and p.suffix.lower() in EXTENSOES_FATURA:
            faturas.append(p)
        else:
            outros.append(p)
    if not faturas:
        raise ErroUtilizador("A exportação não tem nenhuma fatura (a pasta 'Faturas' está vazia ou não existe).")
    return faturas, outros


def confirmar_empresa(nomes, cfg):
    """Os ficheiros da Coverflex começam pelo NIF da empresa: confirmar que é a do config.ini."""
    prefixos = Counter(m.group(1) for n in nomes
                       if (m := re.match(r"(\d{9})_\d{4}_", str(n).replace("\\", "/").rsplit("/", 1)[-1])))
    if prefixos:
        nif, _ = prefixos.most_common(1)[0]
        if nif != cfg.nif:
            raise ErroUtilizador(f"Esta exportação é de outra empresa (NIF {nif}).\n"
                                 f"O programa está preparado para a {cfg.nome_empresa} (NIF {cfg.nif}).")


# ---------------------------------------------------------------------------
# Documentos que não são faturas
# ---------------------------------------------------------------------------

def ler_outro(p: Path, raiz: Path) -> dict:
    texto = ""
    if p.suffix.lower() in EXTENSOES_PDF:
        try:
            texto = texto_do_pdf(p)
        except Exception:
            texto = ""

    def campo(*chaves):
        for c in chaves:
            m = re.search(rf"{c}[ \t:]*(.+)", texto)
            if m and m.group(1).strip():
                return m.group(1).strip()
        return ""

    rel = str(p.relative_to(raiz)).lower()
    nome = p.name.lower()
    if "comprovativo" in rel or "proof of transfer" in texto.lower():
        tipo, sub = f"Comprovativo de transferência ({campo('Description')})", "Comprovativos de transferencia"
    elif "extrato" in nome or "relatorio" in nome or "saldo" in nome:
        tipo, sub = "Extrato / relatório da Coverflex", "Extratos"
    elif "carregamento" in texto.lower() or "subsídio de alimentação" in texto.lower():
        tipo, sub = "Carregamento Coverflex: " + (campo("Descrição") or "subsídio de alimentação"), "Subsidio de alimentacao"
    else:
        tipo, sub = "Outro documento", "Outros"
    return {"ficheiro": p, "tipo": tipo, "sub": sub, "texto": texto,
            "data": campo("Operation Date", "Data Operação"),
            "valor": campo("Amount", "Valor Total").replace("€", "").strip(),
            "beneficiario": campo("Beneficiary Name")}


def nomes_dos_carregamentos(outros) -> dict:
    """Os comprovativos de carregamento trazem a lista dos colaboradores: 'NIF  Nome completo  Montante'."""
    nomes = {}
    for o in outros:
        if o["sub"] != "Subsidio de alimentacao":
            continue
        for linha in o["texto"].splitlines():
            m = re.match(r"\s*(\d{9})\s+(.+?)\s+[\d.,]+\s*$", linha)
            if m and nif_valido(m.group(1)):
                nomes[m.group(1)] = " ".join(m.group(2).split())
    return nomes


# ---------------------------------------------------------------------------
# Histórico (para detetar faturas que já vieram numa exportação anterior)
# ---------------------------------------------------------------------------

def carregar_historico(pasta: Path, avisos: list) -> dict:
    historico = {}
    for ficheiro in pasta.parent.glob(f"*/{FICHEIRO_HISTORICO}"):
        if ficheiro.parent.resolve() == pasta.resolve():
            continue
        try:
            with open(ficheiro, encoding="utf-8-sig", newline="") as f:
                for linha in csv.DictReader(f, delimiter=";"):
                    historico.setdefault(linha["chave"],
                                         f"já veio na exportação {linha['periodo']} ({linha['ficheiro']})")
        except Exception:
            avisos.append(f"Não consegui ler {ficheiro.parent.name}\\{FICHEIRO_HISTORICO}: "
                          f"as faturas desse período não foram comparadas.")
    return historico


def gravar_historico(pasta: Path, faturas, avisos: list):
    try:
        with open(pasta / FICHEIRO_HISTORICO, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["chave", "periodo", "ficheiro"])
            for x in faturas:
                if not x["motivo"].startswith("Repetida: já veio"):
                    w.writerow([x["chave"], pasta.name, x["ficheiro"].name])
    except OSError:
        avisos.append(f"Não consegui gravar {FICHEIRO_HISTORICO} (está aberto?). "
                      f"As próximas exportações não vão poder comparar faturas com esta.")


# ---------------------------------------------------------------------------
# Separar
# ---------------------------------------------------------------------------

def _pasta_livre(pasta: Path) -> bool:
    """True se a pasta pode ser substituída (nenhum ficheiro aberto lá dentro)."""
    if not pasta.exists():
        return True
    teste = pasta.with_name(pasta.name + "_a_verificar")
    try:
        pasta.rename(teste)
        teste.rename(pasta)
        return True
    except OSError:
        return False


def _limpo(texto: str, maximo: int = 70) -> str:
    texto = re.sub(r'[\\/:*?"<>|\x00-\x1f]', " ", str(texto or ""))
    texto = re.sub(r"\s+", " ", texto).strip(" .")
    return texto[:maximo].strip(" .") or "sem nome"


def processar(alvo: Path):
    inicio = time.time()
    avisos = []

    print("1) A preparar a pasta ...")
    cfg = Config(PASTA_PROGRAMA / "config.ini")
    pasta = preparar_pasta(alvo, cfg)
    saida_excel = pasta / f"separacao_{pasta.name}.xlsx"
    saida = pasta / PASTA_SAIDA
    if saida_excel.exists():
        try:
            with open(saida_excel, "a+b"):
                pass
        except PermissionError:
            raise ErroUtilizador(f"O ficheiro {saida_excel.name} está aberto no Excel.\n"
                                 f"Feche-o e volte a arrastar o zip ou a pasta {pasta.name}.")
    if not _pasta_livre(saida):
        raise ErroUtilizador(f"Há algum ficheiro aberto dentro de '{PASTA_SAIDA}'.\n"
                             f"Feche-o e volte a arrastar o zip ou a pasta {pasta.name}.")
    extrair_zip(pasta)
    caminhos_faturas, caminhos_outros = listar(pasta)
    confirmar_empresa(caminhos_faturas, cfg)
    print(f"   {len(caminhos_faturas)} faturas e {len(caminhos_outros)} outros documentos")

    if QR_ERRO:
        avisos.append(f"A leitura de QR não funciona neste PC: tudo foi lido pelo texto. (Detalhe: {QR_ERRO})")
    ocr_ok, ocr_erro = ocr_disponivel()
    if not ocr_ok:
        avisos.append("A leitura de fotografias não funciona neste PC: as fotos sem QR ficam em Dúvidas. "
                      f"(Detalhe: {ocr_erro})")

    raiz = pasta / "extraido"
    outros = [ler_outro(p, raiz) for p in caminhos_outros]
    nomes = {**nomes_dos_carregamentos(outros), **ler_lista("nomes.csv")}   # o nomes.csv manda
    fornecedores = ler_lista("fornecedores.csv")

    print("2) A ler as faturas (QR e texto) ...")
    faturas = []
    for i, p in enumerate(caminhos_faturas, 1):
        faturas.append(ler_fatura(p, cfg.nif))
        if i % 10 == 0 or i == len(caminhos_faturas):
            print(f"   {i}/{len(caminhos_faturas)}")

    print("3) A decidir a pasta de cada fatura ...")
    historico = carregar_historico(pasta, avisos)
    vistos = {}
    for f in faturas:                     # por ordem do nome: fica a primeira, as outras são repetidas
        ja = historico.get(f["chave"])
        if not ja and f["chave"] in vistos:
            ja = f"igual à {vistos[f['chave']]}"
        vistos.setdefault(f["chave"], f["ficheiro"].name)
        decidir(f, cfg, nomes, fornecedores, ja)
    # Cada NIF fica numa só pasta: se o nome não está no nomes.csv, usa-se o mais completo encontrado
    melhor = {}
    for f in faturas:
        n = f["nif_cliente"]
        if n and n not in nomes and f["cliente"] and len(f["cliente"]) > len(melhor.get(n, "")):
            melhor[n] = f["cliente"]
    for f in faturas:
        n = f["nif_cliente"]
        if n in melhor:
            f["cliente"] = melhor[n]
            if f["fica"] == PESSOA or f["sub"][:1] == ["Ginasios"]:
                f["sub"][-1] = pasta_pessoa(f)

    print(f"4) A criar a pasta '{PASTA_SAIDA}' ...")
    try:
        if saida.exists():
            shutil.rmtree(saida)           # só contém o que o programa criou
        for f in faturas:
            destino = saida / PASTAS[f["fica"]] / Path(*[_limpo(s) for s in f["sub"]]) / f["ficheiro"].name
            destino.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(f["ficheiro"], destino)
            f["copia"] = destino
            f["pasta"] = str(destino.parent.relative_to(saida))
        for o in outros:
            destino = saida / PASTAS[LIXO] / NAO_SAO_FATURAS / o["sub"] / o["ficheiro"].name
            destino.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(o["ficheiro"], destino)
            o["copia"] = destino
    except OSError:
        raise ErroUtilizador(f"Não consegui criar a pasta '{PASTA_SAIDA}': há algum ficheiro aberto?\n"
                             f"Feche-o e volte a arrastar o zip ou a pasta {pasta.name}.")

    sem_nome = sorted({f["nif_cliente"] for f in faturas if f["fica"] == PESSOA and not f["nome_confirmado"]})
    if sem_nome:
        avisos.append(f"{len(sem_nome)} pessoa(s) sem nome confirmado ({', '.join(sem_nome)}). "
                      "Escrever o nome no nomes.csv e voltar a separar.")
    ilegiveis = sum(1 for f in faturas if f["origem"] == "ilegível")
    if ilegiveis:
        avisos.append(f"{ilegiveis} fatura(s) não deram para ler: estão em Dúvidas.")

    print("5) A escrever o Excel ...")
    try:
        escrever_excel(saida_excel, pasta.name, cfg, faturas, outros, avisos)
    except PermissionError:
        raise ErroUtilizador(f"Não consegui gravar {saida_excel.name}: está aberto no Excel?")
    gravar_historico(pasta, faturas, avisos)

    contagem = Counter(f["fica"] for f in faturas)
    print()
    print(f"Pronto em {time.time() - inicio:.0f} s")
    print(f"Excel:  {saida_excel}")
    print(f"Pastas: {saida}")
    print(f"   Empresa: {contagem[EMPRESA]}   Pessoas: {contagem[PESSOA]}   Dúvidas: {contagem[DUVIDA]}   "
          f"Lixo: {contagem[LIXO]} faturas + {len(outros)} documentos que não são faturas")
    for aviso in avisos:
        print(f"\n   ATENÇÃO: {aviso}")


def main():
    if len(sys.argv) < 2:
        print("Como usar: arraste o zip da Coverflex (ou a pasta) para cima do separar.bat")
        return 1
    codigo = 0
    for arg in sys.argv[1:]:
        alvo = Path(arg).resolve()
        print(f"\n=== {alvo.name} ===")
        try:
            if not alvo.exists():
                raise ErroUtilizador(f"Não encontrei: {alvo}")
            processar(alvo)
        except ErroUtilizador as erro:
            print(f"\nNÃO FOI POSSÍVEL SEPARAR:\n{erro}")
            codigo = 1
        except Exception as erro:
            traceback.print_exc()
            print(f"\nOcorreu um erro inesperado: {erro}\n"
                  f"Tire uma fotografia a este ecrã e envie-a a quem gere o programa.")
            codigo = 1
    return codigo


if __name__ == "__main__":
    sys.exit(main())
