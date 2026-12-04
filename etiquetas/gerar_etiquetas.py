#!/usr/bin/env python3
"""Gera etiquetas (PDF, uma etiqueta por página) para impressora térmica.

Uso:
    python3 gerar_etiquetas.py produtos.xlsx --largura 40 --altura 60 -o etiquetas.pdf
    python3 gerar_etiquetas.py produtos.csv  --mockup-tag   # prévia colada na tag 48x88

Colunas aceitas na planilha (o nome não precisa ser exato):
    nome / produto / descrição      -> nome do produto
    tamanho / tam                   -> tamanho
    código / cod / código de barras -> código numérico (vira o código de barras)
    quantidade / qtd / estoque      -> (opcional) quantas etiquetas imprimir
"""
import argparse
import sys
import unicodedata
from pathlib import Path

import pandas as pd
from reportlab.graphics.barcode.code128 import Code128
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

FONT_DIR = Path("/usr/share/fonts/truetype/dejavu")
pdfmetrics.registerFont(TTFont("Sans", FONT_DIR / "DejaVuSans.ttf"))
pdfmetrics.registerFont(TTFont("Sans-Bold", FONT_DIR / "DejaVuSans-Bold.ttf"))
pdfmetrics.registerFont(TTFont("Mono", FONT_DIR / "DejaVuSansMono.ttf"))

DPI = 203                       # resolução típica de impressora térmica
DOT = 25.4 / DPI * mm           # 1 ponto da cabeça de impressão
MODULO = 2 * DOT                # barra mais fina do código = 2 pontos (~0,25 mm)
MARGEM = 2.5 * mm               # área de segurança (variação de avanço do papel)


# --------------------------------------------------------------------------- dados
def _norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return s.strip().lower()


def _achar_coluna(colunas, chaves):
    for c in colunas:
        n = _norm(c)
        if any(k in n for k in chaves):
            return c
    return None


def ler_produtos(caminho):
    p = Path(caminho)
    if p.suffix.lower() in (".xlsx", ".xls"):
        df = pd.read_excel(p, dtype=str)
    else:
        df = pd.read_csv(p, dtype=str, sep=None, engine="python")
    df = df.fillna("")
    col_nome = _achar_coluna(df.columns, ["nome", "produto", "descri"])
    col_tam = _achar_coluna(df.columns, ["tamanho", "tam"])
    col_cod = _achar_coluna(df.columns, ["barra", "gtin", "ean"]) or _achar_coluna(
        df.columns, ["codigo", "cod"])
    col_qtd = _achar_coluna(df.columns, ["quant", "qtd", "estoque"])
    faltando = [n for n, c in [("nome", col_nome), ("tamanho", col_tam), ("código", col_cod)] if c is None]
    if faltando:
        sys.exit(f"Colunas não encontradas: {', '.join(faltando)}. Colunas da planilha: {list(df.columns)}")

    produtos, problemas = [], []
    for i, r in df.iterrows():
        codigo = str(r[col_cod]).strip().removesuffix(".0")
        if not codigo:
            problemas.append(f"linha {i + 2}: sem código ({r[col_nome]})")
            continue
        qtd = 1
        if col_qtd and str(r[col_qtd]).strip():
            try:
                qtd = max(0, int(float(str(r[col_qtd]).replace(",", "."))))
            except ValueError:
                problemas.append(f"linha {i + 2}: quantidade inválida '{r[col_qtd]}', usando 1")
        produtos.append({"nome": str(r[col_nome]).strip(), "tamanho": str(r[col_tam]).strip(),
                         "codigo": codigo, "qtd": qtd})

    vistos = {}
    for pr in produtos:
        chave = pr["codigo"]
        if chave in vistos and vistos[chave] != (pr["nome"], pr["tamanho"]):
            problemas.append(f"código {chave} repetido em produtos/tamanhos diferentes: "
                             f"{vistos[chave]} e {(pr['nome'], pr['tamanho'])}")
        vistos.setdefault(chave, (pr["nome"], pr["tamanho"]))
    return produtos, problemas


# ------------------------------------------------------------------------- desenho
def _quebrar(texto, fonte, tam, largura):
    palavras, linhas, atual = texto.split(), [], ""
    for p in palavras:
        teste = f"{atual} {p}".strip()
        if pdfmetrics.stringWidth(teste, fonte, tam) <= largura:
            atual = teste
        else:
            if atual:
                linhas.append(atual)
            atual = p
    if atual:
        linhas.append(atual)
    return linhas


def _texto_que_cabe(texto, fonte, largura, max_linhas, tam_max, tam_min):
    tam = tam_max
    while tam >= tam_min:
        linhas = _quebrar(texto, fonte, tam, largura)
        if len(linhas) <= max_linhas and all(
                pdfmetrics.stringWidth(l, fonte, tam) <= largura for l in linhas):
            return linhas, tam
        tam -= 0.25
    linhas = _quebrar(texto, fonte, tam_min, largura)[:max_linhas]
    ultima = linhas[-1]
    while pdfmetrics.stringWidth(ultima + "…", fonte, tam_min) > largura and ultima:
        ultima = ultima[:-1]
    linhas[-1] = ultima.rstrip() + "…"
    return linhas, tam_min


def desenhar_etiqueta(c, x0, y0, W, H, prod, avisos):
    """Desenha uma etiqueta com canto inferior esquerdo em (x0, y0)."""
    x, larg = x0 + MARGEM, W - 2 * MARGEM
    topo = y0 + H - MARGEM

    # 1) Nome do produto: até 3 linhas, encolhe de 9 pt até 6,5 pt
    linhas, tam = _texto_que_cabe(prod["nome"].upper(), "Sans-Bold", larg, 3, 9, 6.5)
    if linhas[-1].endswith("…"):
        avisos.append(f"nome cortado: {prod['nome']}")
    entre = tam * 1.15
    y = topo - tam * 0.8
    for l in linhas:
        c.setFont("Sans-Bold", tam)
        c.drawCentredString(x0 + W / 2, y, l)
        y -= entre
    base_nome = y + entre - tam * 0.3

    # 2) Bloco de código de barras + número, ancorado no rodapé
    tam_num = 8
    y_num = y0 + MARGEM + 0.4 * mm
    altura_barras = min(14 * mm, max(9 * mm, H * 0.24))
    y_barras = y_num + tam_num + 1.2 * mm

    bc = Code128(prod["codigo"], barWidth=MODULO, barHeight=altura_barras,
                 humanReadable=False, quiet=True,
                 lquiet=10 * MODULO, rquiet=10 * MODULO)  # zona de silêncio mínima da norma
    largura_bc = bc.width
    if largura_bc > W - 2 * 1 * mm:
        avisos.append(f"código {prod['codigo']} longo demais para {W / mm:.0f} mm de largura")
    bc.drawOn(c, x0 + (W - largura_bc) / 2, y_barras)

    c.setFont("Mono", tam_num)
    c.drawCentredString(x0 + W / 2, y_num, prod["codigo"])

    # 3) Tamanho: ocupa o espaço que sobra entre nome e código de barras
    # área do nome é reservada (3 linhas de 9 pt), assim o tamanho fica
    # sempre na mesma altura, não importa se o nome tem 1 ou 3 linhas
    reserva_nome = topo - 9 * 0.8 - 2 * 9 * 1.15 - 9 * 0.3
    topo_bloco = min(base_nome, reserva_nome) - 2 * mm
    base_bloco = y_barras + altura_barras + 2 * mm
    alt_bloco = topo_bloco - base_bloco
    if prod["tamanho"]:
        if alt_bloco < 7 * mm:
            avisos.append(f"pouco espaço para o tamanho: {prod['nome']}")
        rotulo = 5.5
        tam_tam = min(26, (alt_bloco - rotulo * 2.2) / 0.95)
        grupo = rotulo + 1.5 * mm + tam_tam * 0.95
        while pdfmetrics.stringWidth(prod["tamanho"].upper(), "Sans-Bold", tam_tam) > larg - 2 * mm and tam_tam > 8:
            tam_tam -= 0.5
        # posição fixa: rótulo sempre no mesmo lugar, valor logo abaixo
        # (o espaço acima das maiúsculas comporta acentos como Ú, Ã)
        y_rot = base_bloco + (alt_bloco + grupo) / 2 - rotulo * 0.75
        c.setFont("Sans", rotulo)
        c.drawCentredString(x0 + W / 2, y_rot, "TAMANHO")
        c.setFont("Sans-Bold", tam_tam)
        c.drawCentredString(x0 + W / 2, y_rot - 1.5 * mm - tam_tam * 0.95, prod["tamanho"].upper())


# ---------------------------------------------------------------------- saída PDF
def gerar_pdf(produtos, W, H, saida):
    c = canvas.Canvas(str(saida), pagesize=(W, H))
    c.setTitle("Etiquetas")
    avisos, total = [], 0
    for p in produtos:
        for _ in range(p["qtd"]):
            desenhar_etiqueta(c, 0, 0, W, H, p, avisos)
            c.showPage()
            total += 1
    c.save()
    return total, sorted(set(avisos))


def gerar_mockup(produtos, W, H, saida, tag_w=48 * mm, tag_h=88 * mm):
    """Prévia: etiqueta colada na tag, com furo e contorno da tag."""
    pad = 6 * mm
    c = canvas.Canvas(str(saida), pagesize=(tag_w + 2 * pad, tag_h + 2 * pad))
    avisos = []
    for p in produtos:
        c.setStrokeGray(0.6)
        c.setLineWidth(0.5)
        c.roundRect(pad, pad, tag_w, tag_h, 2 * mm)
        c.circle(pad + tag_w / 2, pad + tag_h - 7 * mm, 2.5 * mm)
        lx = pad + (tag_w - W) / 2
        ly = pad + 4 * mm
        c.setDash(2, 2)
        c.rect(lx, ly, W, H)
        c.setDash()
        c.setStrokeGray(0)
        desenhar_etiqueta(c, lx, ly, W, H, p, avisos)
        c.showPage()
    c.save()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("planilha")
    ap.add_argument("--largura", type=float, default=40, help="largura da etiqueta em mm")
    ap.add_argument("--altura", type=float, default=60, help="altura da etiqueta em mm")
    ap.add_argument("-o", "--saida", default="etiquetas.pdf")
    ap.add_argument("--mockup-tag", action="store_true", help="gera também prévia na tag 48x88 mm")
    a = ap.parse_args()

    W, H = a.largura * mm, a.altura * mm
    produtos, problemas = ler_produtos(a.planilha)
    total, avisos = gerar_pdf(produtos, W, H, a.saida)
    print(f"{total} etiquetas ({len(produtos)} produtos) -> {a.saida}")
    if a.mockup_tag:
        mock = Path(a.saida).with_name(Path(a.saida).stem + "_previa_tag.pdf")
        gerar_mockup(produtos, W, H, mock)
        print(f"prévia na tag -> {mock}")
    for msg in problemas + avisos:
        print("AVISO:", msg)


if __name__ == "__main__":
    main()
