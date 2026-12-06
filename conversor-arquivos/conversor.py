# -*- coding: utf-8 -*-
"""
Conversor de Arquivos - módulo de conversão
Todas as conversões rodam localmente no computador (nenhum arquivo sai da máquina).

Funções:
    pdf_para_word, word_para_pdf, pdf_para_excel, excel_para_pdf,
    pdf_pesquisavel (OCR), juntar_pdfs, dividir_pdf
"""
import os
import re
import sys
import shutil
import subprocess
from datetime import datetime

VERSAO = "1.1"


# ----------------------------------------------------------------------------
# Utilitários
# ----------------------------------------------------------------------------
def caminho_saida(arquivo_origem, nova_extensao, pasta_destino=None, sufixo=""):
    """Monta o caminho de saída sem sobrescrever arquivo existente."""
    pasta = pasta_destino or os.path.dirname(os.path.abspath(arquivo_origem))
    base = os.path.splitext(os.path.basename(arquivo_origem))[0] + sufixo
    destino = os.path.join(pasta, base + nova_extensao)
    n = 2
    while os.path.exists(destino):
        destino = os.path.join(pasta, f"{base}_{n}{nova_extensao}")
        n += 1
    return destino


def _libreoffice():
    """Procura o LibreOffice (usado só se o Office não estiver disponível)."""
    for nome in ("soffice", "libreoffice"):
        achado = shutil.which(nome)
        if achado:
            return achado
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


def _converter_libreoffice(origem, destino):
    exe = _libreoffice()
    if not exe:
        raise RuntimeError("Nem o Microsoft Office nem o LibreOffice foram encontrados.")
    import tempfile
    # Converte numa pasta temporária para nunca sobrescrever um PDF existente
    with tempfile.TemporaryDirectory() as pasta_tmp:
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", pasta_tmp, origem],
                       check=True, capture_output=True, timeout=300)
        gerado = os.path.join(pasta_tmp, os.path.splitext(os.path.basename(origem))[0] + ".pdf")
        shutil.move(gerado, destino)
    return destino


# ----------------------------------------------------------------------------
# PDF -> Word
# ----------------------------------------------------------------------------
def _paginas_sem_texto(pdf_path):
    """Índices das páginas que não têm texto (escaneadas)."""
    import pymupdf
    with pymupdf.open(pdf_path) as doc:
        return [i for i, pg in enumerate(doc) if not pg.get_text().strip()]


def pdf_para_word(pdf_path, pasta_destino=None, corrigir_placas=True, log=print):
    from pdf2docx import Converter
    import pymupdf
    destino = caminho_saida(pdf_path, ".docx", pasta_destino)
    with pymupdf.open(pdf_path) as d:
        total = len(d)
    sem_texto = _paginas_sem_texto(pdf_path)
    if sem_texto:
        import ocr
        if not ocr.disponivel():
            raise RuntimeError("PDF escaneado e os dados de OCR não foram encontrados.")
        log(f"  {len(sem_texto)} de {total} página(s) escaneada(s): usando OCR...")
        return _word_por_ocr(pdf_path, destino, sem_texto, corrigir_placas, log)
    cv = Converter(pdf_path)
    try:
        cv.convert(destino)
    finally:
        cv.close()
    return destino


def _word_por_ocr(pdf_path, destino, sem_texto, corrigir_placas, log):
    """Monta o Word a partir do OCR (texto em parágrafos + tabelas com grade).
    Páginas que já têm texto entram com o texto extraído direto."""
    import pymupdf
    import ocr
    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_BREAK

    doc = Document()
    estilo = doc.styles["Normal"]
    estilo.font.name = "Calibri"
    estilo.font.size = Pt(11)

    def add_paragrafos(palavras):
        linhas = ocr.agrupar_linhas(palavras)
        if not linhas:
            return
        alt = sorted(p[3] - p[1] for _, ps in linhas for p in ps)
        alt = alt[len(alt) // 2]
        paragrafo, y_ant, h_ant = [], None, None
        for y, ps in linhas:
            texto = " ".join(p[4] for p in ps)
            letras = [ch for ch in texto if ch.isalpha()]
            if len(letras) >= 4 and texto == texto.upper() and len(ps) <= 12:  # título em maiúsculas
                if paragrafo:
                    doc.add_paragraph(" ".join(paragrafo))
                    paragrafo = []
                doc.add_paragraph().add_run(texto).bold = True
                y_ant, h_ant = y, None
                continue
            h = sorted(p[3] - p[1] for p in ps)[len(ps) // 2]
            mudou_fonte = h_ant is not None and abs(h - h_ant) > 0.25 * min(h, h_ant)
            if paragrafo and (mudou_fonte or (y_ant is not None and y - y_ant > alt * 2.0)):
                doc.add_paragraph(" ".join(paragrafo))
                paragrafo = []
            paragrafo.append(texto)
            y_ant, h_ant = y, h
        if paragrafo:
            doc.add_paragraph(" ".join(paragrafo))

    with pymupdf.open(pdf_path) as pdf:
        for i, pagina in enumerate(pdf):
            if i > 0:
                doc.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE) if doc.paragraphs \
                    else doc.add_paragraph()
            if i not in sem_texto:
                for bloco in pagina.get_text("blocks"):
                    if bloco[4].strip():
                        doc.add_paragraph(" ".join(bloco[4].split()))
                continue
            log(f"  OCR página {i + 1}/{len(pdf)}...")
            a = ocr.analisar_pagina(pagina, corrigir_placas)
            if a["tabela"]:
                topo, base = a["linhas_y"][0], a["linhas_y"][-1]
                acima = [p for p in a["fora"] if p[3] <= topo]
                abaixo = [p for p in a["fora"] if p[3] > topo]
                add_paragrafos(acima)
                ncol = max(len(r) for r in a["tabela"])
                t = doc.add_table(rows=0, cols=ncol)
                t.style = "Table Grid"
                for r_i, linha in enumerate(a["tabela"]):
                    cels = t.add_row().cells
                    for c_i, v in enumerate(linha):
                        cels[c_i].text = v
                        if r_i == 0:
                            for run in cels[c_i].paragraphs[0].runs:
                                run.bold = True
                add_paragrafos(abaixo)
            else:
                add_paragrafos(a["palavras"])
    doc.save(destino)
    return destino


# ----------------------------------------------------------------------------
# Word -> PDF  (usa o Microsoft Word; se não houver, LibreOffice)
# ----------------------------------------------------------------------------
def word_para_pdf(doc_path, pasta_destino=None, log=print):
    destino = caminho_saida(doc_path, ".pdf", pasta_destino)
    if sys.platform == "win32":
        try:
            import win32com.client
            import pythoncom
            pythoncom.CoInitialize()
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            try:
                doc = word.Documents.Open(os.path.abspath(doc_path), ReadOnly=True)
                doc.ExportAsFixedFormat(os.path.abspath(destino), 17)  # 17 = PDF
                doc.Close(False)
            finally:
                word.Quit()
            return destino
        except ImportError:
            log("  pywin32 não instalado; tentando LibreOffice...")
        except Exception as e:
            log(f"  Word não conseguiu converter ({e}); tentando LibreOffice...")
    return _converter_libreoffice(doc_path, destino)


# ----------------------------------------------------------------------------
# Excel -> PDF  (usa o Microsoft Excel; se não houver, LibreOffice)
# ----------------------------------------------------------------------------
def excel_para_pdf(xls_path, pasta_destino=None, log=print):
    destino = caminho_saida(xls_path, ".pdf", pasta_destino)
    if sys.platform == "win32":
        try:
            import win32com.client
            import pythoncom
            pythoncom.CoInitialize()
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            try:
                wb = excel.Workbooks.Open(os.path.abspath(xls_path), ReadOnly=True)
                wb.ExportAsFixedFormat(0, os.path.abspath(destino))  # 0 = PDF, todas as abas
                wb.Close(False)
            finally:
                excel.Quit()
            return destino
        except ImportError:
            log("  pywin32 não instalado; tentando LibreOffice...")
        except Exception as e:
            log(f"  Excel não conseguiu converter ({e}); tentando LibreOffice...")
    return _converter_libreoffice(xls_path, destino)


# ----------------------------------------------------------------------------
# PDF -> Excel
# ----------------------------------------------------------------------------
_RE_NUM_BR = re.compile(r"^-?R?\$?\s?-?\d{1,3}(\.\d{3})*(,\d+)?$|^-?R?\$?\s?-?\d+(,\d+)?$")
_RE_DATA = re.compile(r"^(\d{2})/(\d{2})/(\d{4})$")


def _converter_valor(texto):
    """Converte '1.234,56' em 1234.56 e '05/12/2026' em data. Senão devolve o texto."""
    if texto is None:
        return None
    t = str(texto).strip()
    if t == "":
        return None
    m = _RE_DATA.match(t)
    if m:
        try:
            return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return t
    negativo = t.endswith("-") or (t.startswith("(") and t.endswith(")"))
    limpo = t.strip("()").rstrip("-").strip()
    # Não converte códigos com zero à esquerda (CNPJ, CPF, códigos de produto)
    if re.match(r"^0\d", limpo.replace("R$", "").strip()):
        return t
    if _RE_NUM_BR.match(limpo):
        num = limpo.replace("R$", "").replace("$", "").replace(" ", "")
        num = num.replace(".", "").replace(",", ".")
        try:
            v = float(num)
            return -abs(v) if negativo else v
        except ValueError:
            return t
    return t


def pdf_para_excel(pdf_path, pasta_destino=None, uma_aba=False, converter_numeros=True,
                   corrigir_placas=True, log=print):
    """
    Extrai as tabelas do PDF para Excel.
    uma_aba=True  -> todas as tabelas empilhadas numa única aba
    uma_aba=False -> uma aba por tabela (Pag1_Tab1, Pag1_Tab2...)
    Páginas escaneadas passam por OCR automaticamente (abas com sufixo _OCR).
    Se uma página não tiver tabela detectável, o texto dela vai linha a linha.
    """
    import pdfplumber
    import pymupdf
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    sem_texto = set(_paginas_sem_texto(pdf_path))
    if sem_texto:
        import ocr
        if not ocr.disponivel():
            raise RuntimeError("PDF escaneado e os dados de OCR não foram encontrados.")
        log(f"  {len(sem_texto)} página(s) escaneada(s): usando OCR...")

    destino = caminho_saida(pdf_path, ".xlsx", pasta_destino)
    wb = Workbook()
    wb.remove(wb.active)
    negrito = Font(bold=True, color="FFFFFF")
    fundo = PatternFill("solid", fgColor="1F4E78")

    def escrever(ws, linhas, linha_ini=1, cabecalho=True):
        for i, linha in enumerate(linhas):
            for j, valor in enumerate(linha):
                v = _converter_valor(valor) if (converter_numeros and not (cabecalho and i == 0)) else valor
                if isinstance(v, str):
                    v = v.replace("\n", " ")
                c = ws.cell(row=linha_ini + i, column=j + 1, value=v)
                if isinstance(v, float):
                    c.number_format = "#,##0.00"
                elif isinstance(v, datetime):
                    c.number_format = "DD/MM/YYYY"
                if cabecalho and i == 0:
                    c.font = negrito
                    c.fill = fundo
                    c.alignment = Alignment(wrap_text=True, vertical="center")
        return linha_ini + len(linhas)

    def ajustar_larguras(ws):
        larguras = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    tam = len(c.value.strftime("%d/%m/%Y")) if isinstance(c.value, datetime) else len(str(c.value))
                    larguras[c.column] = max(larguras.get(c.column, 0), min(tam, 60))
        for col, tam in larguras.items():
            ws.column_dimensions[get_column_letter(col)].width = tam + 2

    total_tabelas = 0
    ws_unica = wb.create_sheet("Dados") if uma_aba else None
    prox_linha = [1]

    def gravar(nome_aba, rotulo, linhas, cabecalho=True):
        if uma_aba:
            ws_unica.cell(row=prox_linha[0], column=1, value=rotulo).font = Font(bold=True, italic=True)
            prox_linha[0] = escrever(ws_unica, linhas, prox_linha[0] + 1, cabecalho) + 1
        else:
            ws = wb.create_sheet(nome_aba[:31])
            escrever(ws, linhas, cabecalho=cabecalho)
            if cabecalho:
                ws.freeze_panes = "A2"

    with pdfplumber.open(pdf_path) as pdf, pymupdf.open(pdf_path) as pdf_mu:
        for n_pag, pagina in enumerate(pdf.pages, start=1):
            if (n_pag - 1) in sem_texto:
                log(f"  OCR página {n_pag}/{len(pdf.pages)}...")
                a = ocr.analisar_pagina(pdf_mu[n_pag - 1], corrigir_placas)
                if a["tabela"]:
                    total_tabelas += 1
                    gravar(f"Pag{n_pag}_Tab1_OCR", f"Página {n_pag} - Tabela 1 (OCR)", a["tabela"])
                else:
                    linhas = [ocr.dividir_colunas(ps) for _, ps in ocr.agrupar_linhas(a["palavras"])]
                    if linhas:
                        multi = sum(1 for l in linhas if len(l) > 1) >= max(2, len(linhas) // 3)
                        if multi:
                            total_tabelas += 1
                        gravar(f"Pag{n_pag}_OCR", f"Página {n_pag} (OCR)", linhas, cabecalho=False)
                continue

            tabelas = pagina.extract_tables()
            if not tabelas:
                # tabela sem linhas de grade: agrupa as palavras por linha e separa
                # as colunas pelos espaços largos (não corta palavras ao meio)
                import ocr
                palavras = [(x0, y0, x1, y1, t) for x0, y0, x1, y1, t, *_ in
                            pdf_mu[n_pag - 1].get_text("words")]
                linhas = [ocr.dividir_colunas(ps) for _, ps in ocr.agrupar_linhas(palavras)]
                if sum(1 for l in linhas if len(l) > 1) >= max(2, len(linhas) // 3):
                    tabelas = [linhas]
            if tabelas:
                for n_tab, tab in enumerate(tabelas, start=1):
                    tab = [r for r in tab if any((c or "").strip() for c in r)]
                    if not tab:
                        continue
                    total_tabelas += 1
                    gravar(f"Pag{n_pag}_Tab{n_tab}", f"Página {n_pag} - Tabela {n_tab}", tab)
            else:
                texto = (pagina.extract_text() or "").splitlines()
                if texto:
                    gravar(f"Pag{n_pag}_Texto", f"Página {n_pag} - texto", [[l] for l in texto], cabecalho=False)

    if not wb.sheetnames:
        wb.create_sheet("Vazio").cell(row=1, column=1, value="Nenhum conteúdo encontrado.")
    for ws in wb.worksheets:
        ajustar_larguras(ws)
    wb.save(destino)
    log(f"  {total_tabelas} tabela(s) encontrada(s).")
    if sem_texto:
        log("  Atenção: texto vindo de OCR. Confira valores e totais antes de usar.")
    return destino


# ----------------------------------------------------------------------------
# OCR -> PDF pesquisável (dá para selecionar, copiar e buscar o texto)
# ----------------------------------------------------------------------------
def pdf_pesquisavel(pdf_path, pasta_destino=None, corrigir_placas=True, log=print):
    import pymupdf
    import ocr
    if not ocr.disponivel():
        raise RuntimeError("Os dados de OCR não foram encontrados junto do programa.")
    destino = caminho_saida(pdf_path, ".pdf", pasta_destino, sufixo="_OCR")
    with pymupdf.open(pdf_path) as origem, pymupdf.open() as saida:
        feitas = 0
        for i, pagina in enumerate(origem):
            if pagina.get_text().strip():
                saida.insert_pdf(origem, from_page=i, to_page=i)  # já tem texto: copia
                continue
            log(f"  OCR página {i + 1}/{len(origem)}...")
            ocr.pagina_pesquisavel(saida, pagina, ocr.analisar_pagina(pagina, corrigir_placas))
            feitas += 1
        if feitas == 0:
            log("  O PDF já tinha texto em todas as páginas; nada a fazer.")
        saida.save(destino, garbage=3, deflate=True)
    return destino


# ----------------------------------------------------------------------------
# Juntar / dividir PDF
# ----------------------------------------------------------------------------
def juntar_pdfs(lista_pdfs, destino, log=print):
    from pypdf import PdfWriter
    writer = PdfWriter()
    for p in lista_pdfs:
        writer.append(p)
    with open(destino, "wb") as f:
        writer.write(f)
    writer.close()
    return destino


def _interpretar_intervalos(texto, total):
    """'1-3, 5, 8-10' -> [[0,1,2],[4],[7,8,9]]  (cada grupo vira um arquivo)."""
    grupos = []
    for parte in texto.replace(";", ",").split(","):
        parte = parte.strip()
        if not parte:
            continue
        if "-" in parte:
            a, b = parte.split("-", 1)
            a, b = int(a), int(b)
        else:
            a = b = int(parte)
        if a < 1 or b > total or a > b:
            raise ValueError(f"Intervalo inválido: '{parte}' (o PDF tem {total} páginas).")
        grupos.append(list(range(a - 1, b)))
    return grupos


def dividir_pdf(pdf_path, intervalos="", pasta_destino=None, log=print):
    """
    intervalos vazio -> uma página por arquivo.
    intervalos '1-3, 5' -> um arquivo com págs 1 a 3 e outro com a pág 5.
    """
    from pypdf import PdfReader, PdfWriter
    reader = PdfReader(pdf_path)
    total = len(reader.pages)
    grupos = _interpretar_intervalos(intervalos, total) if intervalos.strip() else [[i] for i in range(total)]
    gerados = []
    for g in grupos:
        writer = PdfWriter()
        for i in g:
            writer.add_page(reader.pages[i])
        rotulo = f"_pag{g[0]+1}" if len(g) == 1 else f"_pag{g[0]+1}-{g[-1]+1}"
        destino = caminho_saida(pdf_path, ".pdf", pasta_destino, sufixo=rotulo)
        with open(destino, "wb") as f:
            writer.write(f)
        gerados.append(destino)
    return gerados
