# -*- coding: utf-8 -*-
"""
Conversor de Arquivos - módulo de conversão
Todas as conversões rodam localmente no computador (nenhum arquivo sai da máquina).

Funções:
    pdf_para_word, word_para_pdf, pdf_para_excel, excel_para_pdf,
    juntar_pdfs, dividir_pdf
"""
import os
import re
import sys
import shutil
import subprocess
from datetime import datetime

VERSAO = "1.0"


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


def _tem_texto(pdf_path, paginas_teste=3):
    """Retorna False quando o PDF parece ser só imagem (escaneado)."""
    import pdfplumber
    with pdfplumber.open(pdf_path) as pdf:
        for pagina in pdf.pages[:paginas_teste]:
            if (pagina.extract_text() or "").strip():
                return True
    return False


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
def pdf_para_word(pdf_path, pasta_destino=None, log=print):
    from pdf2docx import Converter
    if not _tem_texto(pdf_path):
        log("  Aviso: o PDF parece ser escaneado (imagem). O Word sairá com imagens, sem texto editável.")
    destino = caminho_saida(pdf_path, ".docx", pasta_destino)
    cv = Converter(pdf_path)
    try:
        cv.convert(destino)
    finally:
        cv.close()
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


def pdf_para_excel(pdf_path, pasta_destino=None, uma_aba=False, converter_numeros=True, log=print):
    """
    Extrai as tabelas do PDF para Excel.
    uma_aba=True  -> todas as tabelas empilhadas numa única aba
    uma_aba=False -> uma aba por tabela (Pag1_Tab1, Pag1_Tab2...)
    Se uma página não tiver tabela detectável, o texto dela vai linha a linha.
    """
    import pdfplumber
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    if not _tem_texto(pdf_path):
        raise RuntimeError("O PDF parece ser escaneado (imagem). Não há texto para extrair sem OCR.")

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
    prox_linha = 1
    with pdfplumber.open(pdf_path) as pdf:
        for n_pag, pagina in enumerate(pdf.pages, start=1):
            tabelas = pagina.extract_tables()
            if not tabelas:
                # tenta modo por alinhamento de texto (tabelas sem linhas de grade)
                tabelas = pagina.extract_tables({"vertical_strategy": "text",
                                                 "horizontal_strategy": "text"})
                tabelas = [t for t in tabelas if t and len(t) > 1 and max(len(r) for r in t) > 1]
            if tabelas:
                for n_tab, tab in enumerate(tabelas, start=1):
                    tab = [r for r in tab if any((c or "").strip() for c in r)]
                    if not tab:
                        continue
                    total_tabelas += 1
                    if uma_aba:
                        ws_unica.cell(row=prox_linha, column=1,
                                      value=f"Página {n_pag} - Tabela {n_tab}").font = Font(bold=True, italic=True)
                        prox_linha = escrever(ws_unica, tab, prox_linha + 1) + 1
                    else:
                        ws = wb.create_sheet(f"Pag{n_pag}_Tab{n_tab}"[:31])
                        escrever(ws, tab)
                        ws.freeze_panes = "A2"
            else:
                texto = (pagina.extract_text() or "").splitlines()
                if texto:
                    linhas = [[l] for l in texto]
                    if uma_aba:
                        ws_unica.cell(row=prox_linha, column=1,
                                      value=f"Página {n_pag} - texto").font = Font(bold=True, italic=True)
                        prox_linha = escrever(ws_unica, linhas, prox_linha + 1, cabecalho=False) + 1
                    else:
                        ws = wb.create_sheet(f"Pag{n_pag}_Texto"[:31])
                        escrever(ws, linhas, cabecalho=False)

    if not wb.sheetnames:
        wb.create_sheet("Vazio").cell(row=1, column=1, value="Nenhum conteúdo encontrado.")
    for ws in wb.worksheets:
        ajustar_larguras(ws)
    wb.save(destino)
    log(f"  {total_tabelas} tabela(s) encontrada(s).")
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
