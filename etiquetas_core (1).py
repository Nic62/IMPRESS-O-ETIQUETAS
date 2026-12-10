"""
etiquetas_core.py
-----------------
Lógica do sistema de etiquetas (sem Streamlit), para poder ser testada e reutilizada:

  * leitura do banco (.xls / .xlsx / .csv) e regras de preenchimento por código
  * desenho das etiquetas (PIL): Plataforma 36 x 210,3 mm, WH180 (Pulmão) e Chão (A4)
  * QR Code e Code 128
  * ZPL para a Zebra, arquivo .lbx para o P-touch Editor
  * envio para impressora (b-PAC, PDF, ZPL por rede)

Rode `python etiquetas_core.py --teste` para gerar exemplos na pasta saida/.
"""
from __future__ import annotations

import datetime
import io
import os
import re
import socket
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from functools import lru_cache
from pathlib import Path
from xml.sax.saxutils import escape as _esc

import pandas as pd
from PIL import Image, ImageDraw, ImageFont

ASSETS = Path(__file__).parent / "assets"
PT_MM = 25.4 / 72.0  # 1 pt em mm


def mm_px(mm: float, dpi: float) -> float:
    return mm / 25.4 * dpi


def pt_px(pt: float, dpi: float) -> float:
    return pt / 72.0 * dpi


# ---------------------------------------------------------------- fontes
_PASTAS_FONTES = [
    ASSETS / "fonts",
    Path("C:/Windows/Fonts"),
    Path("/usr/share/fonts/truetype/liberation"),
    Path("/usr/share/fonts/truetype/crosextra"),
    Path("/usr/share/fonts/truetype/dejavu"),
    Path("/Library/Fonts"),
    Path("/System/Library/Fonts/Supplemental"),
    Path.home() / ".fonts",
]
_ARIAL_NEGRITO = ["arialbd.ttf", "Arial Bold.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"]
_CALIBRI_NEGRITO = ["calibrib.ttf", "Carlito-Bold.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"]


def _achar_fonte(nomes: list[str]) -> str | None:
    for nome in nomes:
        for pasta in _PASTAS_FONTES:
            caminho = pasta / nome
            if caminho.exists():
                return str(caminho)
    return None


@lru_cache(maxsize=None)
def fonte(familia: str, px: int) -> ImageFont.FreeTypeFont:
    """familia: 'arial' ou 'calibri' (negrito). Usa substitutas métricas se faltar."""
    caminho = _achar_fonte(_ARIAL_NEGRITO if familia == "arial" else _CALIBRI_NEGRITO)
    px = max(4, int(round(px)))
    if caminho:
        return ImageFont.truetype(caminho, px)
    return ImageFont.load_default(size=px)


def em(texto: str, familia: str = "arial") -> float:
    """Largura do texto em 'em' (1 = tamanho da fonte)."""
    if not texto:
        return 0.0
    return fonte(familia, 200).getlength(texto) / 200.0


# ------------------------------------------------------------------ banco
def _norm(s) -> str:
    s = unicodedata.normalize("NFD", str(s))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"[^A-Z0-9]", "", s.upper())


def carregar_banco(origem, nome: str | None = None) -> dict[str, list[dict]]:
    """
    Lê o banco e devolve {CODIGO: [ {m, e, k, d, l}, ... ]}
      m = MODELO, e = ESTACAO, k = CLASSIF (bruto), d = DESCRICAO, l = SUB_GRUPO_2 (local)
    `origem` pode ser caminho ou arquivo em memória (BytesIO).
    """
    nome = (nome or getattr(origem, "name", None) or str(origem)).lower()
    if nome.endswith((".csv", ".txt", ".tsv")):
        def ler(enc):
            if hasattr(origem, "seek"):
                origem.seek(0)
            return pd.read_csv(origem, sep=None, engine="python", dtype=str,
                               keep_default_na=False, encoding=enc)
        try:
            df = ler("utf-8")
        except UnicodeDecodeError:
            df = ler("latin-1")
    else:
        if hasattr(origem, "seek"):
            origem.seek(0)
        df = pd.read_excel(origem, dtype=str)  # .xls precisa de xlrd; .xlsx de openpyxl
    df = df.fillna("")
    cols = {_norm(c): c for c in df.columns}
    def col(*nomes):
        for n in nomes:
            if n in cols:
                return cols[n]
        return None
    c_cod, c_mod, c_est = col("CODIGO"), col("MODELO"), col("ESTACAO")
    c_cls, c_des, c_loc = col("CLASSIF"), col("DESCRICAO"), col("SUBGRUPO2")
    if not c_cod or not c_des:
        raise ValueError("O banco precisa ter as colunas CODIGO e DESCRICAO "
                         "(e, de preferência, MODELO, ESTACAO, CLASSIF e SUB_GRUPO_2).")
    def val(r, c):
        return str(r[c]).strip() if c else ""
    banco: dict[str, list[dict]] = {}
    for _, r in df.iterrows():
        cod = val(r, c_cod).upper()
        if not cod:
            continue
        item = {"m": val(r, c_mod), "e": val(r, c_est), "k": val(r, c_cls),
                "d": val(r, c_des), "l": val(r, c_loc)}
        lista = banco.setdefault(cod, [])
        if item not in lista:
            lista.append(item)
    return banco


def buscar(banco: dict, codigo: str) -> list[dict]:
    return banco.get((codigo or "").strip().upper(), [])


def indice_melhor(linhas: list[dict]) -> int:
    for i, l in enumerate(linhas):
        if l["k"] != "OBSOLETO":
            return i
    return 0


# ----------------------------------------------- regras de preenchimento
_COD_MODELO = {"TIGGO 7 PRO": "T1E", "TIGGO 8": "T18", "TIGGO 5X PRO": "T19", "TIGGO 5X": "T19"}


def cmod(modelo: str) -> str:
    """Código do modelo mostrado nas etiquetas (T1E, T18, T19, C655...)."""
    m = (modelo or "").upper()
    if m in _COD_MODELO:
        return _COD_MODELO[m]
    x = re.match(r"^(C928|C655|S202)", m)
    return x.group(1) if x else ""


def versoes_chao(modelo: str, classif: str) -> str:
    """Versões do chão/WH180: 'T1E ICE LOW/ T1E ADAS' (prefixo do modelo, exceto T18)."""
    if not classif or classif == "OBSOLETO":
        return classif or ""
    p = cmod(modelo)
    partes = []
    for v in classif.split("+"):
        v = v.replace("_", " ").strip()
        if p and p != "T18" and v != p and not v.startswith(p + " "):
            v = f"{p} {v}"
        partes.append(v)
    return "/ ".join(partes)


def bloco_modelo(linha: dict | None) -> list[str]:
    """Bloco MODELO da plataforma: MODELO: / T19 / (vazio) / versões."""
    if not linha:
        return ["MODELO:"]
    m = cmod(linha["m"]) or linha["m"]
    k = linha["k"]
    vers = ["OBSOLETO"] if k == "OBSOLETO" else [v.replace("_", " ").strip() for v in k.split("+") if v.strip()]
    vers = [v[len(m) + 1:] if m and v.startswith(m + " ") else v for v in vers]
    linhas = ["MODELO:"]
    if m:
        linhas.append(m)
    if vers:
        linhas.append("")
        linhas.extend(vers)
    return linhas


def marca_logo(linhas: list[dict]) -> str:
    texto = "|".join((l["m"] or "").upper() for l in linhas)
    if re.search(r"TIGGO|ARRIZO", texto):
        return "chery"
    if re.search(r"C928|S202|C655", texto):
        return "changan"
    return "caoa"


# ---------------------------------------------------------------- Code 128
_P = ("212222 222122 222221 121223 121322 131222 122213 122312 132212 221213 221312 231212 "
      "112232 122132 122231 113222 123122 123221 223211 221132 221231 213212 223112 312131 "
      "311222 321122 321221 312212 322112 322211 212123 212321 232121 111323 131123 131321 "
      "112313 132113 132311 211313 231113 231311 112133 112331 132131 113123 113321 133121 "
      "313121 211331 231131 213113 213311 213131 311123 311321 331121 312113 312311 332111 "
      "314111 221411 431111 111224 111422 121124 121421 141122 141221 112214 112412 122114 "
      "122411 142112 142211 241211 221114 413111 241112 134111 111242 121142 121241 114212 "
      "124112 124211 411212 421112 421211 212141 214121 412121 111143 111341 131141 114113 "
      "114311 411113 411311 113141 114131 311141 411131 211412 211214 211232 2331112").split()


def code128_padrao(texto: str) -> str:
    vals = [104]
    soma = 104
    for i, ch in enumerate(texto, start=1):
        v = ord(ch) - 32
        if v < 0 or v > 95:
            v = 0
        vals.append(v)
        soma += v * i
    vals += [soma % 103, 106]
    return "".join(_P[v] for v in vals)


def modulos_code128(texto: str) -> int:
    return sum(int(c) for c in code128_padrao(texto)) + 20  # + zona de silêncio


def _alinhar_bc(a: str) -> str:
    return {"flex-start": "left", "left": "left", "start": "left", "flex-end": "right", "right": "right",
            "end": "right"}.get(a, "center")


def desenhar_code128(d: ImageDraw.ImageDraw, x: float, y: float, area: float, altura: float, texto: str,
                     alinhar: str = "center", largura_max: float | None = None) -> tuple[int, int]:
    """Code 128 com módulo de largura inteira (nítido). Devolve (x_inicial, largura_total)."""
    pat = code128_padrao(texto)
    mods = sum(int(c) for c in pat) + 20  # 10 módulos de silêncio de cada lado
    mw = max(1, int((largura_max or area) // mods))
    total = mods * mw
    al = _alinhar_bc(alinhar)
    x0 = x if al == "left" else (x + area - total if al == "right" else x + (area - total) / 2)
    cx = int(round(x0)) + 10 * mw
    escuro = True
    for ch in pat:
        w = int(ch) * mw
        if escuro:
            d.rectangle([cx, int(y), cx + w - 1, int(y + altura) - 1], fill=0)
        cx += w
        escuro = not escuro
    return int(round(x0)), total


# ------------------------------------------------------------------- QR Code
def matriz_qr(texto: str) -> list[list[bool]]:
    import qrcode  # pip install qrcode
    q = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, border=0, box_size=1)
    q.add_data(texto)
    q.make(fit=True)
    return [[bool(c) for c in linha] for linha in q.get_matrix()]


def desenhar_qr(d: ImageDraw.ImageDraw, x: float, y: float, lado: float, texto: str, quiet: int = 2) -> None:
    m = matriz_qr(texto)
    n = len(m)
    mod = max(1, int(lado // (n + 2 * quiet)))
    total = mod * (n + 2 * quiet)
    x0 = int(x + (lado - total) / 2) + quiet * mod
    y0 = int(y + (lado - total) / 2) + quiet * mod
    for r in range(n):
        for c in range(n):
            if m[r][c]:
                d.rectangle([x0 + c * mod, y0 + r * mod, x0 + (c + 1) * mod - 1, y0 + (r + 1) * mod - 1], fill=0)


def imagem_qr(texto: str, modulo_px: int = 8, quiet: int = 2) -> Image.Image:
    m = matriz_qr(texto)
    n = len(m)
    N = (n + 2 * quiet) * modulo_px
    img = Image.new("RGB", (N, N), "white")
    d = ImageDraw.Draw(img)
    for r in range(n):
        for c in range(n):
            if m[r][c]:
                x, y = (c + quiet) * modulo_px, (r + quiet) * modulo_px
                d.rectangle([x, y, x + modulo_px - 1, y + modulo_px - 1], fill=0)
    return img


# ============================================================ PLATAFORMA
# Padrão do arquivo .lbx (IDENTIFICAÇÃO DE PLATAFORMA WH01): folha de 596,2 x 102,4 pt
PW, PH = 596.2, 102.4
PLAT_MM = (210.3, 36.0)


def tam_plataforma(nome: str, codigo: str, linhas: list[str]) -> dict:
    """Tamanhos (pt) dos textos: 24 / 40 / 12, reduzidos só se não couberem."""
    w24 = em(nome) * 24
    s1 = 24 * 400 / w24 if w24 > 400 else 24
    w40 = em(codigo) * 40
    s2 = 40 * 284 / w40 if w40 > 284 else 40
    mw = max([em(l) for l in linhas] + [0.001])
    s3 = min(12, 68 / mw, 82 / (max(len(linhas), 1) * 1.17))
    w1 = max(20, min(400, round(em(nome) * s1 * 1.04 + 6)))
    return {"s1": s1, "s2": s2, "s3": s3, "w1": w1}


def render_plataforma(nome: str, codigo: str, linhas: list[str], dpi: int = 360, qr: bool = True) -> Image.Image:
    W = round(mm_px(PLAT_MM[0], dpi))
    H = round(mm_px(PLAT_MM[1], dpi))
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    sx, sy = W / PW, H / PH
    T = tam_plataforma(nome, codigo, linhas)

    def caixa(x, y, w, h):
        return x * sx, y * sy, (x + w) * sx, (y + h) * sy

    x0, y0, x1, y1 = caixa(10.8, 29.8, T["w1"], 27.4)
    d.text((x0, (y0 + y1) / 2), nome, font=fonte("arial", pt_px(T["s1"], dpi)), fill=0, anchor="lm")
    x0, y0, x1, y1 = caixa(10.8, 53.8, 284, 46.7)
    d.text((x0, (y0 + y1) / 2), codigo, font=fonte("arial", pt_px(T["s2"], dpi)), fill=0, anchor="lm")
    bx0, by0, bx1, by1 = caixa(420.8, 7.8, 68, 82)
    f3 = fonte("arial", pt_px(T["s3"], dpi))
    lh = T["s3"] * 1.17 / 72 * dpi
    y = (by0 + by1) / 2 - lh * len(linhas) / 2 + lh / 2
    for l in linhas:
        d.text(((bx0 + bx1) / 2, y), l, font=f3, fill=0, anchor="mm")
        y += lh
    if qr and codigo:
        qx0, qy0, qx1, qy1 = caixa(502, 5.8, 91.4, 90.8)
        desenhar_qr(d, qx0, qy0, min(qx1 - qx0, qy1 - qy0), codigo)
    return img


# ----------------------------------------------------------- arquivo .lbx
def _fpt(n: float) -> str:
    return f"{round(n, 1):g}pt"


def _x_text(nm, x, y, w, h, sz, org, ctl, asp, shr, alf, ah, av, il, data) -> str:
    n = len(data.replace("\r\n", "\n"))
    fi = ('<text:ptFontInfo><text:logFont name="Arial" width="0" italic="false" weight="700" charSet="0" '
          'pitchAndFamily="34"/><text:fontExt effect="NOEFFECT" underline="0" strikeout="0" size="%s" '
          'orgSize="%spt" textColor="#000000" textPrintColorNumber="1"/></text:ptFontInfo>' % (_fpt(sz), org))
    return ('<text:text><pt:objectStyle x="%s" y="%s" width="%s" height="%s" backColor="#FFFFFF" '
            'backPrintColorNumber="0" ropMode="COPYPEN" angle="0" anchor="TOPLEFT" flip="NONE">'
            '<pt:pen style="NULL" widthX="0.5pt" widthY="0.5pt" color="#000000" printColorNumber="1"/>'
            '<pt:brush style="NULL" color="#000000" printColorNumber="1" id="0"/>'
            '<pt:expanded objectName="%s" ID="0" lock="2" templateMergeTarget="LABELLIST" '
            'templateMergeType="NONE" templateMergeID="0" linkStatus="NONE" linkID="0"/></pt:objectStyle>%s'
            '<text:textControl control="%s" clipFrame="false" aspectNormal="%s" shrink="%s" autoLF="%s" '
            'avoidImage="false"/><text:textAlign horizontalAlignment="%s" verticalAlignment="%s" '
            'inLineAlignment="%s"/><text:textStyle vertical="false" nullBlock="false" charSpace="0" '
            'lineSpace="0" orgPoint="%s" combinedChars="false"/><pt:data>%s</pt:data>'
            '<text:stringItem charLen="%d">%s</text:stringItem></text:text>'
            % (_fpt(x), _fpt(y), _fpt(w), _fpt(h), nm, fi, ctl, asp, shr, alf, ah, av, il, _fpt(sz),
               _esc(data), n, fi))


def _x_img(i: int, npx: int) -> str:
    return ('<image:image><pt:objectStyle x="502pt" y="5.8pt" width="91.4pt" height="90.8pt" backColor="#FFFFFF" '
            'backPrintColorNumber="0" ropMode="COPYPEN" angle="0" anchor="TOPLEFT" flip="NONE">'
            '<pt:pen style="NULL" widthX="0.5pt" widthY="0.5pt" color="#000000" printColorNumber="1"/>'
            '<pt:brush style="NULL" color="#000000" printColorNumber="1" id="0"/>'
            '<pt:expanded objectName="QRCode%d" ID="0" lock="2" templateMergeTarget="LABELLIST" '
            'templateMergeType="NONE" templateMergeID="0" linkStatus="NONE" linkID="0"/></pt:objectStyle>'
            '<image:imageStyle originalName="" alignInText="NONE" firstMerge="true" fileName="Object%d.bmp">'
            '<image:transparent flag="false" color="#FFFFFF"/><image:trimming flag="false" shape="RECTANGLE" '
            'trimOrgX="0pt" trimOrgY="0pt" trimOrgWidth="%s" trimOrgHeight="%s"/>'
            '<image:orgPos x="502pt" y="5.8pt" width="91.4pt" height="90.8pt"/>'
            '<image:effect effect="NONE" brightness="50" contrast="50" photoIndex="4"/>'
            '<image:mono operationKind="BINARY" reverse="0" ditherKind="MESH" threshold="128" gamma="100" '
            'ditherEdge="0" rgbconvProportionRed="30" rgbconvProportionGreen="59" rgbconvProportionBlue="11" '
            'rgbconvProportionReversed="0"/></image:imageStyle></image:image>'
            % (i + 1, i, _fpt(npx / 10), _fpt(npx / 10)))


_LBX_PAPEL = ('<style:paper media="0" width="102.4pt" height="596.2pt" marginLeft="5.8pt" marginTop="2.8pt" '
              'marginRight="5.8pt" marginBottom="2.8pt" orientation="landscape" autoLength="false" '
              'monochromeDisplay="true" printColorDisplay="false" printColorsID="0" paperColor="#FFFFFF" '
              'paperInk="#000000" split="1" format="262" backgroundTheme="0" printerID="28464" '
              'printerName="Brother PT-P900W"/><style:cutLine regularCut="0pt" freeCut=""/>'
              '<style:backGround x="2.8pt" y="5.8pt" width="590.6pt" height="90.8pt" brushStyle="NULL" '
              'brushId="0" userPattern="NONE" userPatternId="0" color="#000000" printColorNumber="1" '
              'backColor="#FFFFFF" backPrintColorNumber="0"/>')


def gerar_lbx(itens: list[dict], modelo: Path = ASSETS / "PLATAFORMA_WH01.lbx") -> bytes:
    """
    Gera um .lbx (uma folha por item) no padrão do seu arquivo WH01.
    itens: [{'nome':..., 'codigo':..., 'linhas':[...]}]
    O cabeçalho e o prop.xml vêm do próprio arquivo modelo.
    """
    if not itens:
        raise ValueError("Nenhum item para gerar.")
    with zipfile.ZipFile(modelo) as z:
        xml_modelo = z.read("label.xml").decode("utf-8")
        prop = z.read("prop.xml").decode("utf-8")
    cabecalho = xml_modelo[:xml_modelo.index("<pt:body")] + '<pt:body currentSheet="@@" direction="LTR">'
    folhas, arquivos, usados, primeira = "", [], set(), ""
    for i, it in enumerate(itens):
        nome, cod, linhas = it["nome"].upper(), it["codigo"].upper(), [l.upper() for l in it["linhas"]]
        T = tam_plataforma(nome, cod, linhas)
        bmp = io.BytesIO()
        qr = imagem_qr(cod)
        qr.save(bmp, "BMP")
        titulo = re.sub(r"[^A-Z0-9_\- ]", "", cod)[:30] or f"ETIQUETA{i + 1}"
        if titulo in usados:
            titulo += f"_{i + 1}"
        usados.add(titulo)
        primeira = primeira or titulo
        folhas += ('<style:sheet name="%s">%s<pt:objects>' % (_esc(titulo), _LBX_PAPEL)
                   + _x_text("Texto1", 10.8, 29.8, T["w1"], 27.4, T["s1"], 28.8, "FREE", "false", "false",
                             "false", "LEFT", "CENTER", "CENTER", nome)
                   + _x_text("Texto2", 10.8, 53.8, 284, 46.7, T["s2"], 40, "LONGTEXTFIXED", "true", "true",
                             "true", "JUSTIFY", "CENTER", "BASELINE", cod)
                   + _x_text("Texto3", 420.8, 7.8, 68, 82, T["s3"], 28.8, "LONGTEXTFIXED", "true", "true",
                             "true", "CENTER", "CENTER", "BASELINE", "\r\n".join(linhas))
                   + _x_img(i, qr.width) + "</pt:objects></style:sheet>")
        arquivos.append((f"Object{i}.bmp", bmp.getvalue()))
    xml = cabecalho.replace("@@", _esc(primeira)) + folhas + "</pt:body></pt:document>"
    agora = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    for tag in ("dcterms:created", "dcterms:modified", "meta:lastPrinted"):
        prop = re.sub(r"(<%s>)[^<]*" % tag, r"\g<1>" + agora, prop)
    saida = io.BytesIO()
    with zipfile.ZipFile(saida, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("label.xml", xml.encode("utf-8"))
        z.writestr("prop.xml", prop.encode("utf-8"))
        for nome_arq, dados in arquivos:
            z.writestr(nome_arq, dados)
    return saida.getvalue()


# ============================================================== WH180 (Pulmão)
LAYOUT_PULMAO = {
    "1": dict(W=100, H=50, local_size=14, local_align="left", local2_size=10, codigo_size=26,
              codigo_align="center", desc_size=9, desc_align="center", bc_h=11, bc_w=55, bc_align="center"),
    "2": dict(W=100, H=55, local_size=14, local_align="left", local2_size=10, codigo_size=28,
              codigo_align="center", desc_size=9, desc_align="center", bc_h=20, bc_w=90, bc_align="center"),
}


def _layout_pulmao(c: dict, fmt: str, dpi: int) -> dict:
    """Retângulos (em pixels/pontos da impressora) usados pela imagem e pelo ZPL."""
    W, H = round(mm_px(c["W"], dpi)), round(mm_px(c["H"], dpi))
    borda = round(mm_px(1.0 if fmt == "1" else 1.6, dpi))
    x0, y0, x1, y1 = borda, borda, W - borda, H - borda
    pad = round(mm_px(2.5, dpi))
    L = {"W": W, "H": H, "borda": borda, "x0": x0, "x1": x1, "pad": pad}
    y = y0
    if fmt == "1":
        y += round(mm_px(4, dpi))
        bl = round(mm_px(max(c["local_size"], c["local2_size"]) * PT_MM * 1.1 + 2, dpi))
        bd = round(mm_px(c["desc_size"] * PT_MM * 1.1 + 2, dpi))
        bc_bloco = round(mm_px(c["bc_h"] + 3, dpi))
        L["band_local"] = (y, y + bl)
        L["codebox"] = (y + bl, y1 - bd - bc_bloco)
        L["band_desc"] = (y1 - bd - bc_bloco, y1 - bc_bloco)
        L["bc_y"] = y1 - bc_bloco + round(mm_px(1.5, dpi))
    else:
        bc_bloco = round(mm_px(c["bc_h"] + 3.5, dpi))
        L["codebox"] = (y0, y1 - bc_bloco)
        L["bc_y"] = y1 - bc_bloco
    L["bc_h"] = round(mm_px(c["bc_h"], dpi))
    L["bc_largura"] = (x1 - x0) - 2 * round(mm_px(2, dpi))
    L["bc_x"] = x0 + round(mm_px(2, dpi))
    return L


def _texto_ajustado(d, texto, familia, pt, dpi, largura_max, x_ini, x_fim, alinhar, yc, cor):
    px = pt_px(pt, dpi)
    f = fonte(familia, px)
    while f.getlength(texto) > largura_max and px > 6:
        px *= 0.96
        f = fonte(familia, px)
    ancora = {"left": ("l", x_ini), "center": ("m", (x_ini + x_fim) / 2), "right": ("r", x_fim)}[alinhar]
    d.text((ancora[1], yc), texto, font=f, fill=cor, anchor=ancora[0] + "m")


def render_wh180(local: str, local2: str, codigo: str, desc: str, fmt: str = "1",
                 cfg: dict | None = None, dpi: int = 203) -> Image.Image:
    c = dict(LAYOUT_PULMAO[fmt])
    c.update(cfg or {})
    L = _layout_pulmao(c, fmt, dpi)
    img = Image.new("RGB", (L["W"], L["H"]), "black")
    d = ImageDraw.Draw(img)
    d.rectangle([L["borda"], L["borda"], L["W"] - L["borda"] - 1, L["H"] - L["borda"] - 1], fill="white")
    x0, x1, pad = L["x0"], L["x1"], L["pad"]
    local, local2, codigo, desc = local.upper(), local2.upper(), codigo.upper(), desc.upper()
    if fmt == "1":
        ya, yb = L["band_local"]
        d.rectangle([x0, ya, x1 - 1, yb - 1], fill="black")
        _texto_ajustado(d, local, "calibri", c["local_size"], dpi, (x1 - x0) * 0.55, x0 + pad, x1 - pad,
                        c["local_align"], (ya + yb) / 2, "white")
        if local2:
            f2 = fonte("calibri", pt_px(c["local2_size"], dpi))
            d.text((x1 - pad, (ya + yb) / 2), local2, font=f2, fill="white", anchor="rm")
        ya, yb = L["band_desc"]
        d.rectangle([x0, ya, x1 - 1, yb - 1], fill="black")
        _texto_ajustado(d, desc, "calibri", c["desc_size"], dpi, (x1 - x0) - 2 * pad, x0 + pad, x1 - pad,
                        c["desc_align"], (ya + yb) / 2, "white")
    ya, yb = L["codebox"]
    _texto_ajustado(d, codigo, "calibri", c["codigo_size"], dpi, (x1 - x0) - 2 * pad, x0 + pad, x1 - pad,
                    c["codigo_align"], (ya + yb) / 2, "black")
    if codigo:
        larg = round(L["bc_largura"] * c["bc_w"] / 100)
        desenhar_code128(d, L["bc_x"], L["bc_y"], L["bc_largura"], L["bc_h"], codigo, c["bc_align"], larg)
    return img


def gerar_zpl(local: str, local2: str, codigo: str, desc: str, fmt: str = "1", cfg: dict | None = None,
              dpi: int = 203, copias: int = 1) -> str:
    """ZPL para a Zebra (ZT411), com a mesma geometria da imagem."""
    c = dict(LAYOUT_PULMAO[fmt])
    c.update(cfg or {})
    L = _layout_pulmao(c, fmt, dpi)
    local, local2, codigo, desc = local.upper(), local2.upper(), codigo.upper(), desc.upper()
    W, H, b = L["W"], L["H"], L["borda"]
    z = [f"^XA", "^CI28", f"^PW{W}", f"^LL{H}", "^LH0,0", f"^FO0,0^GB{W},{H},{b}^FS"]
    al = {"left": "L", "center": "C", "right": "R"}
    x0, x1, pad = L["x0"], L["x1"], L["pad"]
    iw, avail = x1 - x0, (x1 - x0) - 2 * L["pad"]

    def texto(y_a, y_b, t, pt, alinhar, reverso, largura=None):
        h = max(8, round(pt_px(pt, dpi)))
        largura = largura or avail
        h = min(h, round(largura / (max(1, len(t)) * 0.62)), round((y_b - y_a) * 0.9))
        y = y_a + round(((y_b - y_a) - h * 0.72) / 2)
        z.append(f"^FO{x0 + pad},{y}^A0N,{h},{h}^FB{largura},1,0,{al[alinhar]}"
                 f"{'^FR' if reverso else ''}^FD{t}^FS")

    if fmt == "1":
        ya, yb = L["band_local"]
        z.append(f"^FO{x0},{ya}^GB{iw},{yb - ya},{yb - ya}^FS")
        texto(ya, yb, local, c["local_size"], c["local_align"], True, int(avail * 0.55))
        if local2:
            h2 = max(8, round(pt_px(c["local2_size"], dpi)))
            z.append(f"^FO{x0 + pad},{ya + round(((yb - ya) - h2 * 0.72) / 2)}^A0N,{h2},{h2}"
                     f"^FB{avail},1,0,R^FR^FD{local2}^FS")
        ya, yb = L["band_desc"]
        z.append(f"^FO{x0},{ya}^GB{iw},{yb - ya},{yb - ya}^FS")
        texto(ya, yb, desc, c["desc_size"], c["desc_align"], True)
    ya, yb = L["codebox"]
    texto(ya, yb, codigo, c["codigo_size"], c["codigo_align"], False)
    if codigo:
        larg = round(L["bc_largura"] * c["bc_w"] / 100)
        mods = 11 * (len(codigo) + 3) + 13
        mw = max(1, larg // mods)
        total = mw * mods
        al = _alinhar_bc(c["bc_align"])
        bx = L["bc_x"] if al == "left" else (L["bc_x"] + L["bc_largura"] - total if al == "right"
                                              else L["bc_x"] + (L["bc_largura"] - total) // 2)
        z.append(f"^BY{mw},3,{L['bc_h']}")
        z.append(f"^FO{bx},{L['bc_y']}^BCN,{L['bc_h']},N,N,N,N^FD>:{codigo}^FS")
    z += [f"^PQ{max(1, int(copias))}", "^XZ"]
    return "\n".join(z) + "\n"


# ===================================================================== CHÃO
def _quebrar(texto: str, f: ImageFont.FreeTypeFont, largura: float) -> list[str]:
    linhas, atual = [], ""
    for palavra in texto.split():
        teste = (atual + " " + palavra).strip()
        if f.getlength(teste) <= largura or not atual:
            atual = teste
        else:
            linhas.append(atual)
            atual = palavra
    if atual:
        linhas.append(atual)
    return linhas or [""]


def _logo(marca: str) -> Image.Image | None:
    arq = ASSETS / f"logo_{marca}.png"
    return Image.open(arq).convert("RGBA") if arq.exists() else None


def render_chao(desc: str, versoes: str, codigo: str, marca: str = "caoa", qr: bool = True,
                dpi: int = 200) -> Image.Image:
    """Folha A4 paisagem: logo, descrição, versões, código e QR (Calibri 66 pt)."""
    W, H = round(mm_px(297, dpi)), round(mm_px(210, dpi))
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    mx, my = round(W * 0.03), round(H * 0.03)
    topo = my
    lg = _logo(marca)
    if lg:
        alt = round(H * {"chery": 0.053, "changan": 0.067, "caoa": 0.10}[marca])
        lg = lg.resize((round(lg.width * alt / lg.height), alt), Image.LANCZOS)
        img.paste(lg, (mx, my), lg)
        topo = my + alt
    desc, versoes, codigo = desc.upper(), versoes.upper(), codigo.upper()

    def bloco(texto, max_linhas, largura):
        px = pt_px(66, dpi)
        while True:
            f = fonte("calibri", px)
            linhas = _quebrar(texto, f, largura)
            if len(linhas) <= max_linhas or px < 20:
                return f, linhas
            px *= 0.95

    f1, l1 = bloco(desc, 2, W * 0.94)
    f2, l2 = bloco(versoes, 2, W * 0.94) if versoes else (fonte("calibri", 20), [])
    px = pt_px(66, dpi)
    f3 = fonte("calibri", px)
    while f3.getlength(codigo) > W * 0.5 and px > 20:
        px *= 0.96
        f3 = fonte("calibri", px)
    h1, h2, h3 = (len(l1) * f1.size * 1.05, len(l2) * f2.size * 1.05, f3.size * 1.05)
    blocos = [(f1, l1, h1)] + ([(f2, l2, h2)] if l2 else []) + [(f3, [codigo], h3)]
    livre = (H - my) - topo - sum(b[2] for b in blocos)
    gap = max(0, livre / (len(blocos) + 1))
    y = topo + gap
    for f, linhas, h in blocos:
        yy = y
        for l in linhas:
            d.text((W / 2, yy + f.size * 0.525), l, font=f, fill=0, anchor="mm")
            yy += f.size * 1.05
        y += h + gap
    if qr and codigo:
        lado = round(H * 0.26)
        desenhar_qr(d, W - round(W * 0.05) - lado, H - round(H * 0.06) - lado, lado, codigo)
    return img


# ========================================================= PDF e impressão
def imagens_para_pdf(imagens: list[Image.Image], dpi: int) -> bytes:
    buf = io.BytesIO()
    primeira, *resto = [i.convert("RGB") for i in imagens]
    primeira.save(buf, "PDF", save_all=True, append_images=resto, resolution=float(dpi))
    return buf.getvalue()


def enviar_zpl_rede(zpl: str, host: str, porta: int = 9100, timeout: float = 5.0) -> None:
    """Envia o ZPL direto para a Zebra pela rede (porta RAW 9100)."""
    with socket.create_connection((host, int(porta)), timeout=timeout) as s:
        s.sendall(zpl.encode("utf-8"))


def enviar_raw_windows(impressora: str, dados: bytes) -> None:
    """Envia dados RAW (ZPL) para uma impressora instalada no Windows (pip install pywin32)."""
    import win32print  # type: ignore
    h = win32print.OpenPrinter(impressora)
    try:
        win32print.StartDocPrinter(h, 1, ("Etiqueta", None, "RAW"))
        win32print.StartPagePrinter(h)
        win32print.WritePrinter(h, dados)
        win32print.EndPagePrinter(h)
        win32print.EndDocPrinter(h)
    finally:
        win32print.ClosePrinter(h)


def imprimir_pdf(caminho: str | Path, impressora: str | None = None, sumatra: str | None = None) -> None:
    """
    Imprime um PDF mantendo o tamanho da página.
    Melhor opção no Windows: SumatraPDF (imprime em silêncio e sem redimensionar).
    """
    caminho = str(caminho)
    if sumatra and Path(sumatra).exists():
        cmd = [sumatra, "-print-to", impressora] if impressora else [sumatra, "-print-to-default"]
        cmd += ["-print-settings", "noscale", "-silent", caminho]
        subprocess.run(cmd, check=True)
    elif sys.platform.startswith("win"):
        os.startfile(caminho, "print")  # impressora padrão do Windows (sem controle de escala)
    else:
        cmd = ["lp"] + (["-d", impressora] if impressora else []) + ["-o", "scaling=100", caminho]
        subprocess.run(cmd, check=True)


def imprimir_bpac(itens: list[dict], impressora: str, copias: int = 1) -> None:
    """
    Imprime a plataforma DIRETO no P-touch (Brother b-PAC), idêntico ao P-touch Editor.
    Requer Windows, P-touch Editor 5.x, Brother b-PAC Client Component e `pip install pywin32`.
    """
    import win32com.client  # type: ignore
    for it in itens:
        lbx = gerar_lbx([it])
        with tempfile.NamedTemporaryFile(suffix=".lbx", delete=False) as f:
            f.write(lbx)
            caminho = f.name
        doc = win32com.client.Dispatch("bpac.Document")
        try:
            if not doc.Open(caminho):
                raise RuntimeError("O b-PAC não conseguiu abrir o arquivo .lbx gerado.")
            doc.SetPrinter(impressora, False)
            doc.StartPrint("", 0)
            doc.PrintOut(int(copias), 0)
            doc.EndPrint()
            doc.Close()
        finally:
            try:
                os.unlink(caminho)
            except OSError:
                pass


# --------------------------------------------------------------- teste rápido
def _teste() -> None:
    saida = Path("saida")
    saida.mkdir(exist_ok=True)
    banco = carregar_banco(ASSETS / "banco_embutido.csv")
    print("códigos no banco:", len(banco))
    lin = buscar(banco, "5512210CN06AB")
    l = lin[indice_melhor(lin)]
    img = render_plataforma(l["d"], "5512210CN06AB", bloco_modelo(l))
    img.save(saida / "plataforma.png")
    (saida / "plataforma.pdf").write_bytes(imagens_para_pdf([img], 360))
    (saida / "plataforma.lbx").write_bytes(gerar_lbx([{"nome": l["d"], "codigo": "5512210CN06AB",
                                                       "linhas": bloco_modelo(l)}]))
    w = buscar(banco, "0912205007S112")[0]
    render_wh180(w["l"], versoes_chao(w["m"], w["k"]).replace("/ ", " / "), "0912205007S112", w["d"]).save(
        saida / "wh180.png")
    (saida / "wh180.zpl").write_text(gerar_zpl(w["l"], versoes_chao(w["m"], w["k"]).replace("/ ", " / "),
                                               "0912205007S112", w["d"]), encoding="utf-8")
    c = buscar(banco, "4000020FM142")
    render_chao(c[0]["d"], versoes_chao(c[0]["m"], c[0]["k"]), "4000020FM142", marca_logo(c)).save(
        saida / "chao.png")
    print("exemplos gerados em", saida.resolve())


if __name__ == "__main__":
    if "--teste" in sys.argv:
        _teste()
