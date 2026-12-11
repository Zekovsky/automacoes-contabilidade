r"""
pdfs.py — Cria um PDF por recibo, com nome útil, organizado dentro da pasta do mês:

  <pasta do mês>\PDFs\1 - Conferidas\<quem pagou>\2026-09-23_Loja Exemplo_12,50€_Nome Apelido.pdf
                     \2 - Dúvidas\<quem pagou>\...
                     \3 - Problemas\<quem pagou>\...
                     \4 - Recibos sem transação\...

Serve para importar no Eticadata. A pasta PDFs é apagada e criada de novo em cada conferência.
"""

import re
import shutil
from pathlib import Path

from recibos import EXTENSOES_PDF, abrir_paginas
from emparelhar import CONFERIDA, DUVIDA, PROBLEMA

PASTA_PDFS = "PDFs"
SUBPASTAS = {CONFERIDA: "1 - Conferidas", DUVIDA: "2 - Dúvidas", PROBLEMA: "3 - Problemas"}
SUBPASTA_SOLTOS = "4 - Recibos sem transação"
LARGURA_A4 = 595            # pontos PDF (1 ponto = 1/72 de polegada)
LADO_MAXIMO = 3000          # píxeis: só para as fotos que têm de ser convertidas


def _limpo(texto: str, maximo: int = 40) -> str:
    """Tira do nome os caracteres que o Windows não aceita em ficheiros/pastas."""
    texto = re.sub(r'[\\/:*?"<>|\x00-\x1f]', " ", str(texto or ""))
    texto = re.sub(r"\s+", " ", texto).strip(" .")
    return texto[:maximo].strip(" .") or "sem nome"


def _valor(v) -> str:
    return f"{v:.2f}".replace(".", ",") + "€" if v is not None else "valor desconhecido"


def _nome_livre(pasta: Path, base: str) -> Path:
    """Evita apagar um PDF com o mesmo nome: acrescenta (2), (3), ..."""
    destino = pasta / f"{base}.pdf"
    n = 2
    while destino.exists():
        destino = pasta / f"{base} ({n}).pdf"
        n += 1
    return destino


def _jpeg_intacto(origem: Path):
    """Se for um JPEG já na posição certa, devolve o tamanho (largura, altura); senão None."""
    from PIL import Image
    with Image.open(origem) as im:
        if im.format == "JPEG" and im.mode in ("RGB", "L") and im.getexif().get(0x0112, 1) == 1:
            return im.size
    return None


def _jpeg_para_pdf(origem: Path, destino: Path, tamanho):
    """Mete o JPEG original dentro do PDF SEM o alterar (a qualidade fica igual à da foto)."""
    import pypdfium2 as pdfium
    largura, altura = tamanho
    escala = min(1.0, LARGURA_A4 / largura)       # fotos grandes: página com a largura de um A4
    pw, ph = largura * escala, altura * escala
    pdf = pdfium.PdfDocument.new()
    try:
        pagina = pdf.new_page(pw, ph)
        imagem = pdfium.PdfImage.new(pdf)
        imagem.load_jpeg(str(origem), pages=[pagina], inline=False)
        imagem.set_matrix(pdfium.PdfMatrix().scale(pw, ph))
        pagina.insert_obj(imagem)
        pagina.gen_content()
        pdf.save(str(destino))
    finally:
        pdf.close()


def _gravar_pdf(origem: Path, destino: Path) -> bool:
    """Grava o recibo como PDF. Os que já são PDF são copiados tal como estão."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        if origem.suffix.lower() in EXTENSOES_PDF:
            shutil.copy2(origem, destino)
            return True
        tamanho = _jpeg_intacto(origem)
        if tamanho:
            _jpeg_para_pdf(origem, destino, tamanho)
            return True
        # Outros casos (foto a precisar de ser rodada, PNG, ...): converter com qualidade alta
        img = abrir_paginas(origem)[0]           # já vem rodada conforme o telemóvel
        img.thumbnail((LADO_MAXIMO, LADO_MAXIMO))
        img.save(destino, "PDF", resolution=max(72.0, img.width / 8.27), quality=95)
        return True
    except Exception:
        # Formato que não se consegue converter (ex.: HEIC): guarda o ficheiro original
        if destino.exists():
            destino.unlink()
        shutil.copy2(origem, destino.with_suffix(origem.suffix))
        return False


def verificar_pasta_livre(pasta_mes: Path) -> bool:
    """True se a pasta PDFs pode ser substituída (nenhum PDF aberto noutro programa)."""
    pasta = pasta_mes / PASTA_PDFS
    if not pasta.exists():
        return True
    teste = pasta_mes / (PASTA_PDFS + "_a_verificar")
    try:
        pasta.rename(teste)           # o Windows não deixa mudar o nome se houver ficheiros abertos
        teste.rename(pasta)
        return True
    except OSError:
        return False


def gerar_pdfs(pasta_mes: Path, transacoes, sem_transacao) -> tuple[dict, int]:
    """
    Cria os PDFs e devolve:
      - dicionário  ficheiro original -> PDF criado (para os links do Excel)
      - número de recibos que não deu para converter (ficaram no formato original)
    """
    raiz = pasta_mes / PASTA_PDFS
    if raiz.exists():
        shutil.rmtree(raiz)           # só contém o que o programa criou
    feitos, falhas = {}, 0

    for t in transacoes:
        sub = SUBPASTAS.get(t["estado"])
        if not sub or not t["leituras"]:
            continue                  # "Outras" e transações sem recibo não têm PDF
        pessoa = _limpo(t["pagador"], 60) if t["pagador"] else "Sem pagador"
        data = f"{t['data']:%Y-%m-%d}" if t["data"] else "sem data"
        base = f"{data}_{_limpo(t['comerciante'])}_{_valor(t['valor'])}_{pessoa}"
        for i, l in enumerate(t["leituras"], 1):
            nome = base if len(t["leituras"]) == 1 else f"{base}_recibo {i}"
            destino = _nome_livre(raiz / sub / pessoa, nome)
            if not _gravar_pdf(l["ficheiro"], destino):
                falhas += 1
                destino = destino.with_suffix(l["ficheiro"].suffix)
            feitos[l["ficheiro"]] = destino

    for l in sem_transacao:
        if l.get("estado") == "repetido":
            continue                  # cópia de um recibo que já tem PDF: não duplicar
        data = f"{l['data']:%Y-%m-%d}" if l.get("data") else "sem data"
        base = f"{data}_{_valor(l.get('total'))}_{_limpo(l['ficheiro'].stem)}"
        destino = _nome_livre(raiz / SUBPASTA_SOLTOS, base)
        if not _gravar_pdf(l["ficheiro"], destino):
            falhas += 1
            destino = destino.with_suffix(l["ficheiro"].suffix)
        feitos[l["ficheiro"]] = destino

    return feitos, falhas
