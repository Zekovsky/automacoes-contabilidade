"""
recibos.py — Lê os recibos (fotos e PDFs) e tira deles: total, data, NIFs e IVA.

Ordem de leitura (como pedido):
  a) QR code fiscal português  -> origem "QR"
  b) Texto lido da imagem (OCR) -> origem "texto"
  c) API do Claude (só se estiver ligada no config.ini) -> origem "API"

Tudo corre neste PC. Nada é enviado para fora, exceto no passo c) se for ligado.
"""

import re
from datetime import date, datetime
from pathlib import Path

from PIL import Image, ImageOps, ImageFilter

try:
    import zxingcpp            # leitor de QR
    QR_ERRO = None
except Exception as _erro:     # se não arrancar neste PC, o programa avisa e segue sem QR
    zxingcpp = None
    QR_ERRO = str(_erro) or _erro.__class__.__name__

EXTENSOES_IMAGEM = {".jpg", ".jpeg", ".png", ".webp", ".heic", ".bmp", ".tif", ".tiff"}
EXTENSOES_PDF = {".pdf"}
MAX_PAGINAS_PDF = 5                 # faturas longas: o QR está sempre nas primeiras páginas
Image.MAX_IMAGE_PIXELS = 250_000_000  # aceita fotos de telemóvel muito grandes


# ---------------------------------------------------------------------------
# Utilitários
# ---------------------------------------------------------------------------

def limpar_nif(nif) -> str | None:
    """'PT123456789', '123 456 789' -> '123456789'. Devolve None se vier vazio."""
    if nif is None:
        return None
    digitos = re.sub(r"\D", "", str(nif))
    if len(digitos) > 9 and str(nif).strip().upper().startswith("PT"):
        digitos = digitos[-9:]
    return digitos or None


def nif_valido(nif: str) -> bool:
    """Confirma o dígito de controlo de um NIF português (9 dígitos)."""
    if not re.fullmatch(r"\d{9}", nif or ""):
        return False
    soma = sum(int(d) * (9 - i) for i, d in enumerate(nif[:8]))
    controlo = 11 - soma % 11
    if controlo >= 10:
        controlo = 0
    return controlo == int(nif[8])


def abrir_paginas(caminho: Path):
    """Devolve uma lista de imagens (PIL) do recibo. Um PDF pode ter várias páginas."""
    ext = caminho.suffix.lower()
    if ext in EXTENSOES_PDF:
        import pypdfium2 as pdfium
        pdf = pdfium.PdfDocument(str(caminho))
        try:
            n = min(len(pdf), MAX_PAGINAS_PDF)
            return [pdf[i].render(scale=3).to_pil().convert("RGB") for i in range(n)]
        finally:
            pdf.close()
    img = Image.open(caminho)
    img = ImageOps.exif_transpose(img)  # roda a foto conforme o telemóvel a gravou
    return [img.convert("RGB")]


def texto_do_pdf(caminho: Path) -> str:
    """Texto 'escrito' dentro do PDF (quando o PDF não é só uma fotografia)."""
    import pypdfium2 as pdfium
    pdf = pdfium.PdfDocument(str(caminho))
    try:
        n = min(len(pdf), MAX_PAGINAS_PDF)
        return "\n".join(pdf[i].get_textpage().get_text_range() for i in range(n))
    finally:
        pdf.close()


# ---------------------------------------------------------------------------
# a) QR code fiscal
# ---------------------------------------------------------------------------

def _variantes(img: Image.Image):
    """Versões diferentes da mesma imagem para aumentar a hipótese de ler o QR."""
    cinza = ImageOps.grayscale(img)
    yield cinza
    # Fotos de telemóvel são enormes; reduzir ajuda o leitor
    for largura in (2000, 1400, 1000):
        if cinza.width > largura:
            f = largura / cinza.width
            yield cinza.resize((largura, int(cinza.height * f)))
    yield ImageOps.autocontrast(cinza)
    yield cinza.filter(ImageFilter.SHARPEN)
    # Fotos pequenas: aumentar
    if cinza.width < 1000:
        yield cinza.resize((cinza.width * 2, cinza.height * 2))


def ler_qr_texto(paginas) -> str | None:
    """Procura um QR fiscal (começa por 'A:') nas imagens e devolve o texto dele."""
    if zxingcpp is None:
        return None
    for img in paginas:
        for v in _variantes(img):
            try:
                codigos = zxingcpp.read_barcodes(v, formats=zxingcpp.BarcodeFormat.QRCode,
                                                 try_rotate=True, try_downscale=True)
            except Exception:
                continue
            for c in codigos:
                if c.text and c.text.startswith("A:") and "*B:" in c.text:
                    return c.text
    return None


def interpretar_qr(texto: str) -> dict:
    """
    Converte o texto do QR fiscal num dicionário.
    Formato (Portaria 195/2020): campos 'CHAVE:valor' separados por '*'.
      A NIF emitente | B NIF adquirente | F data AAAAMMDD | N total IVA | O total documento
      I1 região fiscal (PT) | I2 base isenta | I3/I4 base/IVA reduzida
      I5/I6 base/IVA intermédia | I7/I8 base/IVA normal  (J* = Açores, K* = Madeira)
    """
    campos = {}
    for parte in texto.split("*"):
        if ":" in parte:
            chave, valor = parte.split(":", 1)
            campos[chave.strip()] = valor.strip()

    def num(chave):
        try:
            return round(float(campos[chave]), 2)
        except (KeyError, ValueError):
            return None

    data = None
    try:
        data = datetime.strptime(campos.get("F", ""), "%Y%m%d").date()
    except ValueError:
        pass

    # Junta as três regiões (PT, Açores, Madeira) por taxa
    def soma(*chaves):
        valores = [num(c) for c in chaves if num(c) is not None]
        return round(sum(valores), 2) if valores else None

    return {
        "nif_emitente": limpar_nif(campos.get("A")),
        "nif_adquirente": limpar_nif(campos.get("B")),
        "tipo_doc": campos.get("D"),
        "num_doc": campos.get("G"),
        "data": data,
        "total": num("O"),
        "iva_total": num("N"),
        "base_isenta": soma("I2", "J2", "K2"),
        "base_reduzida": soma("I3", "J3", "K3"),
        "iva_reduzida": soma("I4", "J4", "K4"),
        "base_intermedia": soma("I5", "J5", "K5"),
        "iva_intermedia": soma("I6", "J6", "K6"),
        "base_normal": soma("I7", "J7", "K7"),
        "iva_normal": soma("I8", "J8", "K8"),
        "_campos": campos,
    }


# ---------------------------------------------------------------------------
# b) Leitura de texto local (OCR) — usada quando não há QR legível
# ---------------------------------------------------------------------------

_ocr = None            # o leitor demora a arrancar; é criado só uma vez
_ocr_erro = None       # se não arrancar neste PC, guardamos porquê (e seguimos só com o QR)


def _leitor_ocr():
    global _ocr, _ocr_erro
    if _ocr is None and _ocr_erro is None:
        try:
            from rapidocr_onnxruntime import RapidOCR
            _ocr = RapidOCR()
        except Exception as erro:
            _ocr_erro = str(erro) or erro.__class__.__name__
    return _ocr


def ocr_disponivel() -> tuple[bool, str | None]:
    """Testa se a leitura de texto funciona neste PC. Devolve (sim/não, motivo)."""
    return _leitor_ocr() is not None, _ocr_erro


# Valores tipo "12,34", "1.234,56", "12.34", "€ 12,34"
_RE_VALOR = re.compile(r"(?<![\d.,])(\d{1,3}(?:[ .]\d{3})*|\d+)[.,](\d{2})(?![\d])")
# Datas tipo 28-09-2026, 28/09/26, 2026-09-28, 28.09.2026
_RE_DATA_DMA = re.compile(r"\b(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})\b")
_RE_DATA_AMD = re.compile(r"\b(20\d{2})[-/.](\d{1,2})[-/.](\d{1,2})\b")
_RE_NIF = re.compile(r"(?<!\d)(\d{9})(?!\d)")


def _valores_na_linha(linha: str):
    return [round(float(a.replace(" ", "").replace(".", "") + "." + b), 2)
            for a, b in _RE_VALOR.findall(linha)]


def _datas_no_texto(texto: str):
    datas = []
    for d, m, a in _RE_DATA_DMA.findall(texto):
        a = int(a) + 2000 if len(a) == 2 else int(a)
        try:
            datas.append(date(a, int(m), int(d)))
        except ValueError:
            pass
    for a, m, d in _RE_DATA_AMD.findall(texto):
        try:
            datas.append(date(int(a), int(m), int(d)))
        except ValueError:
            pass
    return datas


def ler_texto(caminho: Path, paginas) -> str:
    """Devolve todo o texto do recibo (texto do PDF + OCR das imagens)."""
    linhas = []
    if caminho.suffix.lower() in EXTENSOES_PDF:
        linhas.append(texto_do_pdf(caminho))
    if sum(len(l) for l in linhas) < 50 and _leitor_ocr() is not None:  # PDF digitalizado ou foto
        import numpy as np
        for img in paginas:
            # Fotos muito grandes tornam o OCR lento sem ganho; reduzimos para ~1600 px
            if max(img.size) > 1600:
                f = 1600 / max(img.size)
                img = img.resize((int(img.width * f), int(img.height * f)))
            resultado, _ = _leitor_ocr()(np.array(img))
            linhas += [r[1] for r in (resultado or [])]
    return "\n".join(linhas)


def interpretar_texto(texto: str, nif_empresa: str) -> dict:
    """
    Tenta tirar total, data e NIFs do texto lido.
    É menos fiável do que o QR: por isso guardamos também todos os valores
    encontrados, para o emparelhamento poder confirmar "o valor X aparece no recibo".
    """
    linhas = [l.strip() for l in texto.splitlines() if l.strip()]
    todos_valores = []
    for l in linhas:
        todos_valores += _valores_na_linha(l)

    # Total: procurar a palavra TOTAL (sem ser "subtotal" nem "total IVA")
    total = None
    for i, l in enumerate(linhas):
        maius = l.upper()
        if "TOTAL" in maius and "SUB" not in maius and "IVA" not in maius and "IMPOSTO" not in maius:
            # o valor pode estar na mesma linha ou nas seguintes (o OCR às vezes separa)
            for vizinha in linhas[i:i + 3]:
                v = _valores_na_linha(vizinha)
                if v:
                    total = max(v)
                    break
            if total is not None:
                break

    nifs = [n for n in _RE_NIF.findall(texto.replace(" ", "")) if nif_valido(n)]
    adquirente = nif_empresa if nif_empresa and nif_empresa in nifs else None
    emitente = next((n for n in nifs if n != nif_empresa), None)

    datas = [d for d in _datas_no_texto(texto) if 2000 <= d.year <= 2100]

    return {
        "nif_emitente": emitente,
        "nif_adquirente": adquirente,
        "data": datas[0] if datas else None,
        "total": total,
        "todos_valores": sorted(set(todos_valores)),
        "datas_encontradas": sorted(set(datas)),
    }


# ---------------------------------------------------------------------------
# c) API do Claude — DESLIGADA por defeito (ver config.ini)
# ---------------------------------------------------------------------------

_ESQUEMA_API = {
    "type": "object",
    "properties": {
        "nif_emitente": {"type": ["string", "null"]},
        "nif_adquirente": {"type": ["string", "null"]},
        "data": {"type": ["string", "null"], "description": "AAAA-MM-DD"},
        "total": {"type": ["number", "null"]},
        "iva_total": {"type": ["number", "null"]},
    },
    "required": ["nif_emitente", "nif_adquirente", "data", "total", "iva_total"],
    "additionalProperties": False,
}


def ler_por_api(caminho: Path, modelo: str, esforco: str) -> dict | None:
    """
    Envia UM recibo à API do Claude e pede os campos em JSON.
    A chave vem da variável de ambiente ANTHROPIC_API_KEY (nunca do código).
    Só é chamada se api_ligada = sim no config.ini.
    """
    import base64
    import io
    import json
    import anthropic  # só é preciso instalar se a API for ligada (pip install anthropic)

    if caminho.suffix.lower() in EXTENSOES_PDF:
        dados = base64.standard_b64encode(caminho.read_bytes()).decode("utf-8")
        bloco = {"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": dados}}
    else:
        # A API aceita imagens até ~5 MB: reduzimos e convertemos tudo para JPEG
        img = abrir_paginas(caminho)[0]
        img.thumbnail((2000, 2000))
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=90)
        dados = base64.standard_b64encode(buf.getvalue()).decode("utf-8")
        bloco = {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": dados}}

    cliente = anthropic.Anthropic()
    resposta = cliente.beta.messages.create(
        model=modelo,
        max_tokens=2000,
        betas=["server-side-fallback-2026-07-01"],
        fallbacks="default",  # se o modelo recusar, a API tenta outro modelo automaticamente
        output_config={"effort": esforco,
                       "format": {"type": "json_schema", "schema": _ESQUEMA_API}},
        messages=[{"role": "user", "content": [
            bloco,
            {"type": "text", "text": "Isto é uma fatura/recibo português. Extrai NIF do emitente, "
                                     "NIF do adquirente, data, total do documento e total de IVA. "
                                     "Usa null quando não for legível."},
        ]}],
    )
    if resposta.stop_reason == "refusal":
        return None
    texto = next((b.text for b in resposta.content if b.type == "text"), None)
    if not texto:
        return None
    r = json.loads(texto)
    try:
        r["data"] = datetime.strptime(r["data"], "%Y-%m-%d").date() if r.get("data") else None
    except (ValueError, TypeError):
        r["data"] = None
    r["nif_emitente"] = limpar_nif(r.get("nif_emitente"))
    r["nif_adquirente"] = limpar_nif(r.get("nif_adquirente"))
    return r


# ---------------------------------------------------------------------------
# Função principal deste ficheiro
# ---------------------------------------------------------------------------

def _leitura_vazia(caminho: Path) -> dict:
    return {"ficheiro": caminho, "origem": "ilegível", "total": None, "data": None,
            "nif_emitente": None, "nif_adquirente": None, "todos_valores": [],
            "datas_encontradas": [], "precisa_api": False}


def ler_recibo(caminho: Path, nif_empresa: str) -> dict:
    """
    Lê um recibo LOCALMENTE (passos a e b) e devolve um dicionário com:
      origem ("QR", "texto" ou "ilegível"), total, data, NIFs, IVA, ...
    O passo c) (API) é feito depois da conferência, só para os recibos que
    ficaram em dúvida — ver ler_recibo_api() e conferir.py.
    """
    base = _leitura_vazia(caminho)
    try:
        paginas = abrir_paginas(caminho)
    except Exception:
        base["erro"] = "o ficheiro não abre (danificado ou formato não suportado)"
        return base

    # a) QR
    try:
        qr = ler_qr_texto(paginas)
        if qr:
            dados = interpretar_qr(qr)
            if dados["total"] is not None:
                return {**base, **dados, "origem": "QR", "todos_valores": [dados["total"]],
                        "datas_encontradas": [dados["data"]] if dados["data"] else []}
    except Exception:
        pass                       # se o QR falhar, tenta-se o texto

    # b) Texto
    try:
        dados = interpretar_texto(ler_texto(caminho, paginas), nif_empresa)
        if dados["total"] is not None or dados["todos_valores"]:
            return {**base, **dados, "origem": "texto"}
    except Exception:
        base["erro"] = "erro ao ler o texto do recibo"
    return base


def ler_recibo_api(caminho: Path, cfg) -> dict | None:
    """c) Leitura pela API do Claude (só se api_ligada = sim no config.ini)."""
    api = ler_por_api(caminho, cfg.api_modelo, cfg.api_esforco)
    if not api or api.get("total") is None:
        return None
    return {**_leitura_vazia(caminho), **api, "origem": "API", "todos_valores": [api["total"]],
            "datas_encontradas": [api["data"]] if api.get("data") else []}
