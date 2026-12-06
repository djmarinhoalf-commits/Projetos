# -*- coding: utf-8 -*-
"""
OCR para PDF escaneado (imagem).
Usa o Tesseract embutido no PyMuPDF + pré-processamento com OpenCV:
  1. endireita a página (detecta a inclinação pelas linhas da tabela/texto)
  2. remove ruído (pontinhos da copiadora)
  3. apaga as linhas da grade antes do OCR (as bordas confundem o Tesseract)
  4. usa as linhas da grade para montar as células da tabela
"""
import os
import re
import sys

import numpy as np
import cv2
import pymupdf

DPI = 300
IDIOMA = "por"


# ----------------------------------------------------------------------------
# Localização dos dados de idioma (tessdata)
# ----------------------------------------------------------------------------
def pasta_tessdata():
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    for p in (os.path.join(base, "tessdata"),
              os.path.join(os.path.dirname(sys.executable), "tessdata")):
        if os.path.exists(os.path.join(p, f"{IDIOMA}.traineddata")):
            return p
    return None


def disponivel():
    return pasta_tessdata() is not None


# ----------------------------------------------------------------------------
# Correção de placas (padrão antigo LLLNNNN e Mercosul LLLNLNN)
# ----------------------------------------------------------------------------
_P_LETRA = {"0": "O", "1": "I", "2": "Z", "5": "S", "6": "G", "8": "B", "4": "A"}
_P_DIGITO = {"O": "0", "Q": "0", "D": "0", "I": "1", "L": "1", "Z": "2", "S": "5",
             "G": "6", "B": "8", "T": "7", ")": "1", "|": "1"}
_RE_PLACA = re.compile(r"^[A-Z]{3}\d[A-Z0-9]\d{2}$")
_RE_RUIDO = re.compile(r"^[|!'`´:;.,_~°*]+$")  # sujeira solta da digitalização


def corrigir_placa(token):
    t = token.strip().upper().replace("-", "")
    if len(t) != 7 or sum(ch.isdigit() for ch in t) < 2:
        return token
    novo = list(t)
    for i in (0, 1, 2):
        novo[i] = _P_LETRA.get(novo[i], novo[i])
    for i in (3, 5, 6):
        novo[i] = _P_DIGITO.get(novo[i], novo[i])
    novo = "".join(novo)
    return novo if _RE_PLACA.match(novo) else token


# ----------------------------------------------------------------------------
# Pré-processamento
# ----------------------------------------------------------------------------
def _angulo(binaria):
    h, w = binaria.shape
    kern = cv2.getStructuringElement(cv2.MORPH_RECT, (max(w // 25, 20), 1))
    horiz = cv2.morphologyEx(binaria, cv2.MORPH_OPEN, kern)
    linhas = cv2.HoughLinesP(horiz, 1, np.pi / 1800, threshold=200,
                             minLineLength=w // 6, maxLineGap=20)
    angulos = []
    if linhas is not None:
        for x1, y1, x2, y2 in np.asarray(linhas).reshape(-1, 4):
            if x2 != x1:
                a = np.degrees(np.arctan2(y2 - y1, x2 - x1))
                if abs(a) < 10:
                    angulos.append(a)
    if angulos:
        return float(np.median(angulos))
    # sem linhas: usa as linhas de texto (borra na horizontal e mede)
    borrada = cv2.dilate(binaria, cv2.getStructuringElement(cv2.MORPH_RECT, (40, 3)))
    cont, _ = cv2.findContours(borrada, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    for c in cont:
        (cx, cy), (rw, rh), a = cv2.minAreaRect(c)
        if rw < rh:
            rw, rh, a = rh, rw, a - 90
        if rw > w / 5 and rh < 80:
            a = a if abs(a) < 45 else (a - 90 if a > 0 else a + 90)
            if abs(a) < 10:
                angulos.append(a)
    return float(np.median(angulos)) if angulos else 0.0


def analisar_pagina(pagina, corrigir_placas=True):
    """
    Faz o OCR de uma página. Retorna dict com:
      imagem   : página endireitada (np.uint8 em tons de cinza)
      palavras : [(x0,y0,x1,y1,texto)] em pixels (DPI 300)
      tabela   : lista de linhas (cada linha = lista de células) ou None
      fora     : palavras fora da tabela
      linhas_y / colunas_x : posição da grade (pixels)
    """
    pix = pagina.get_pixmap(dpi=DPI, colorspace=pymupdf.csRGB)  # RGB: em cinza o OCR falha
    img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)[:, :, :3]
    cinza = cv2.cvtColor(img, cv2.COLOR_RGB2GRAY)
    suave = cv2.medianBlur(cinza, 3)
    _, bin_ = cv2.threshold(suave, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)

    ang = _angulo(bin_)
    if abs(ang) > 0.1:
        h, w = cinza.shape
        M = cv2.getRotationMatrix2D((w / 2, h / 2), ang, 1.0)
        cinza = cv2.warpAffine(cinza, M, (w, h), flags=cv2.INTER_CUBIC, borderValue=255)
        bin_ = cv2.warpAffine(bin_, M, (w, h), flags=cv2.INTER_NEAREST, borderValue=0)

    h, w = bin_.shape
    horiz = cv2.morphologyEx(bin_, cv2.MORPH_OPEN,
                             cv2.getStructuringElement(cv2.MORPH_RECT, (max(w // 30, 25), 1)))
    vert = cv2.morphologyEx(bin_, cv2.MORPH_OPEN,
                            cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(h // 60, 25))))
    grade = cv2.dilate(cv2.bitwise_or(horiz, vert), np.ones((3, 3), np.uint8))
    texto = cv2.bitwise_and(bin_, cv2.bitwise_not(grade))
    texto = cv2.morphologyEx(texto, cv2.MORPH_OPEN, np.ones((2, 2), np.uint8))
    limpa = 255 - texto

    palavras = _ocr(limpa)
    if corrigir_placas:
        palavras = [(a, b, c, d, corrigir_placa(t)) for a, b, c, d, t in palavras]

    ys = _posicoes(horiz, 1, 0.15)
    xs = _posicoes(vert, 0, 0.05)
    tabela, fora = _montar_tabela(palavras, ys, xs)
    return {"imagem": cinza, "palavras": palavras, "tabela": tabela, "fora": fora,
            "linhas_y": ys, "colunas_x": xs, "angulo": ang}


def _ocr(limpa):
    tess = pasta_tessdata()
    if not tess:
        raise RuntimeError("Dados de OCR (tessdata) não encontrados junto do programa.")
    rgb = cv2.cvtColor(limpa, cv2.COLOR_GRAY2RGB)
    h, w = limpa.shape
    pix = pymupdf.Pixmap(pymupdf.csRGB, w, h, rgb.tobytes(), 0)
    pix.set_dpi(DPI, DPI)
    doc = pymupdf.open("pdf", pix.pdfocr_tobytes(language=IDIOMA, tessdata=tess))
    esc = DPI / 72.0
    return [(x0 * esc, y0 * esc, x1 * esc, y1 * esc, t)
            for x0, y0, x1, y1, t, *_ in doc[0].get_text("words")
            if not _RE_RUIDO.match(t)]


def _posicoes(mascara, eixo, minimo_frac):
    soma = (mascara > 0).sum(axis=eixo)
    idx = np.where(soma > mascara.shape[eixo] * minimo_frac)[0]
    grupos = []
    for i in idx:
        if grupos and i - grupos[-1][-1] <= 4:
            grupos[-1].append(i)
        else:
            grupos.append([i])
    return [int(np.mean(g)) for g in grupos]


def _montar_tabela(palavras, ys, xs):
    if len(ys) < 3 or len(xs) < 3:
        return None, palavras
    celulas = [[[] for _ in range(len(xs) - 1)] for _ in range(len(ys) - 1)]
    fora = []
    for p in palavras:
        cx, cy = (p[0] + p[2]) / 2, (p[1] + p[3]) / 2
        r = next((i for i in range(len(ys) - 1) if ys[i] <= cy < ys[i + 1]), None)
        c = next((j for j in range(len(xs) - 1) if xs[j] <= cx < xs[j + 1]), None)
        if r is None or c is None:
            fora.append(p)
        else:
            celulas[r][c].append(p)
    tabela = []
    for linha in celulas:
        textos = []
        for cel in linha:
            cel.sort(key=lambda p: (round(p[1] / 15), p[0]))
            textos.append(" ".join(p[4] for p in cel))
        if any(textos):
            tabela.append(textos)
    return (tabela or None), fora


# ----------------------------------------------------------------------------
# Agrupamento de palavras soltas em linhas (texto e tabelas sem grade)
# ----------------------------------------------------------------------------
def agrupar_linhas(palavras):
    """Agrupa palavras em linhas de texto. Retorna [(y, [palavras ordenadas por x])]."""
    if not palavras:
        return []
    alturas = sorted(p[3] - p[1] for p in palavras)
    tol = max(alturas[len(alturas) // 2] * 0.6, 8)
    linhas = []
    for p in sorted(palavras, key=lambda p: (p[1] + p[3]) / 2):
        cy = (p[1] + p[3]) / 2
        if linhas and abs(cy - linhas[-1][0]) <= tol:
            linhas[-1][1].append(p)
            n = len(linhas[-1][1])
            linhas[-1][0] = (linhas[-1][0] * (n - 1) + cy) / n
        else:
            linhas.append([cy, [p]])
    return [(y, sorted(ps, key=lambda p: p[0])) for y, ps in linhas]


def dividir_colunas(palavras_linha):
    """Separa uma linha em colunas quando o espaço entre palavras é grande."""
    if not palavras_linha:
        return []
    alt = np.median([p[3] - p[1] for p in palavras_linha])
    colunas, atual = [], [palavras_linha[0]]
    for ant, p in zip(palavras_linha, palavras_linha[1:]):
        if p[0] - ant[2] > alt * 1.5:
            colunas.append(atual)
            atual = [p]
        else:
            atual.append(p)
    colunas.append(atual)
    return [" ".join(p[4] for p in c) for c in colunas]


# ----------------------------------------------------------------------------
# PDF pesquisável (imagem + texto invisível selecionável)
# ----------------------------------------------------------------------------
def pagina_pesquisavel(doc_saida, pagina_origem, analise):
    larg, alt = pagina_origem.rect.width, pagina_origem.rect.height
    nova = doc_saida.new_page(width=larg, height=alt)
    img = analise["imagem"]
    img = cv2.resize(img, (img.shape[1] * 2 // 3, img.shape[0] * 2 // 3), interpolation=cv2.INTER_AREA)  # ~200 dpi
    ok, jpg = cv2.imencode(".jpg", img, [cv2.IMWRITE_JPEG_QUALITY, 70])
    nova.insert_image(nova.rect, stream=jpg.tobytes())
    esc_x = larg / analise["imagem"].shape[1]
    esc_y = alt / analise["imagem"].shape[0]
    for x0, y0, x1, y1, t in analise["palavras"]:
        bx0, by0, bx1, by1 = x0 * esc_x, y0 * esc_y, x1 * esc_x, y1 * esc_y
        tam = max((by1 - by0) * 0.85, 2)
        comp = pymupdf.get_text_length(t, fontname="helv", fontsize=tam)
        if comp > 0 and comp > (bx1 - bx0):
            tam = max(tam * (bx1 - bx0) / comp, 2)
        try:
            nova.insert_text((bx0, by1 - (by1 - by0) * 0.15), t, fontname="helv",
                             fontsize=tam, render_mode=3)
        except Exception:
            pass
    return nova
