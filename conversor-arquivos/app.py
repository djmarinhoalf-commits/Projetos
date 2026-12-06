# -*- coding: utf-8 -*-
"""
Conversor de Arquivos - interface gráfica
Execute com:  pythonw app.py   (ou dê dois cliques em ABRIR.bat)
"""
import os
import sys
import queue
import threading
import traceback
import warnings
import logging
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

warnings.filterwarnings("ignore")
logging.disable(logging.CRITICAL)   # silencia o log interno do pdf2docx

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import conversor as conv

TIPOS_PDF = [("Arquivos PDF", "*.pdf")]
TIPOS_WORD = [("Documentos Word", "*.docx *.doc *.rtf *.odt")]
TIPOS_EXCEL = [("Planilhas Excel", "*.xlsx *.xlsm *.xls *.csv *.ods")]


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Conversor de Arquivos  v{conv.VERSAO}")
        self.geometry("880x580")
        self.minsize(680, 500)
        self.fila = queue.Queue()
        self.ocupado = False
        self.ultima_pasta = None

        estilo = ttk.Style(self)
        try:
            estilo.theme_use("vista" if sys.platform == "win32" else "clam")
        except tk.TclError:
            pass
        estilo.configure("Grande.TButton", font=("Segoe UI", 10, "bold"), padding=6)

        topo = ttk.Frame(self, padding=(10, 10, 10, 0))
        topo.pack(fill="x")
        ttk.Label(topo, text="Conversor de Arquivos", font=("Segoe UI", 14, "bold")).pack(side="left")
        ttk.Label(topo, text="100% local — nenhum arquivo vai para a internet",
                  foreground="#555").pack(side="left", padx=10)

        self.abas = ttk.Notebook(self)
        self.abas.pack(fill="both", expand=False, padx=10, pady=10)

        self.var_placas = tk.BooleanVar(value=True)
        placas = lambda: {"corrigir_placas": self.var_placas.get()}
        self._aba_simples("PDF → Word", TIPOS_PDF, conv.pdf_para_word, placas,
                          "PDF escaneado é lido por OCR automaticamente.")
        self._aba_simples("Word → PDF", TIPOS_WORD, conv.word_para_pdf)
        self._aba_pdf_excel()
        self._aba_simples("Excel → PDF", TIPOS_EXCEL, conv.excel_para_pdf)
        self._aba_simples("OCR (PDF pesquisável)", TIPOS_PDF, conv.pdf_pesquisavel, placas,
                          "Transforma PDF escaneado em PDF com texto selecionável e pesquisável (Ctrl+F).")
        self._aba_juntar()
        self._aba_dividir()

        # Pasta de destino (comum a todas as abas)
        dest = ttk.Frame(self, padding=(10, 0))
        dest.pack(fill="x")
        ttk.Label(dest, text="Salvar em:").pack(side="left")
        self.var_destino = tk.StringVar(value="")
        ttk.Entry(dest, textvariable=self.var_destino).pack(side="left", fill="x", expand=True, padx=5)
        ttk.Button(dest, text="Escolher...", command=self._escolher_destino).pack(side="left")
        ttk.Button(dest, text="Limpar", command=lambda: self.var_destino.set("")).pack(side="left", padx=(5, 0))
        ttk.Checkbutton(dest, text="Corrigir placas no OCR", variable=self.var_placas).pack(side="left", padx=(12, 0))
        ttk.Label(self, text="(em branco = mesma pasta do arquivo original; nunca sobrescreve arquivo existente)",
                  foreground="#777", padding=(10, 0)).pack(anchor="w")

        # Log
        quadro_log = ttk.LabelFrame(self, text="Andamento", padding=5)
        quadro_log.pack(fill="both", expand=True, padx=10, pady=10)
        self.txt_log = tk.Text(quadro_log, height=8, font=("Consolas", 9), state="disabled", wrap="word")
        barra = ttk.Scrollbar(quadro_log, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=barra.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")

        rodape = ttk.Frame(self, padding=(10, 0, 10, 10))
        rodape.pack(fill="x")
        self.progresso = ttk.Progressbar(rodape, mode="determinate")
        self.progresso.pack(side="left", fill="x", expand=True)
        self.btn_abrir = ttk.Button(rodape, text="Abrir pasta do resultado",
                                    command=self._abrir_pasta, state="disabled")
        self.btn_abrir.pack(side="left", padx=(10, 0))

        self.after(100, self._ler_fila)

    # ------------------------------------------------------------------ abas
    def _lista_arquivos(self, pai, tipos, multiplos=True, com_ordem=False):
        quadro = ttk.Frame(pai)
        quadro.pack(fill="both", expand=True)
        lista = tk.Listbox(quadro, height=6, selectmode="extended")
        lista.pack(side="left", fill="both", expand=True)
        botoes = ttk.Frame(quadro)
        botoes.pack(side="left", fill="y", padx=(5, 0))

        def adicionar():
            arqs = filedialog.askopenfilenames(filetypes=tipos) if multiplos else \
                [filedialog.askopenfilename(filetypes=tipos)]
            if not multiplos:
                lista.delete(0, "end")
            for a in arqs:
                if a and a not in lista.get(0, "end"):
                    lista.insert("end", a)

        def remover():
            for i in reversed(lista.curselection()):
                lista.delete(i)

        def mover(d):
            sel = lista.curselection()
            if len(sel) != 1:
                return
            i = sel[0]
            j = i + d
            if 0 <= j < lista.size():
                v = lista.get(i)
                lista.delete(i)
                lista.insert(j, v)
                lista.selection_set(j)

        ttk.Button(botoes, text="Adicionar...", command=adicionar).pack(fill="x")
        ttk.Button(botoes, text="Remover", command=remover).pack(fill="x", pady=2)
        ttk.Button(botoes, text="Limpar", command=lambda: lista.delete(0, "end")).pack(fill="x")
        if com_ordem:
            ttk.Button(botoes, text="▲ Subir", command=lambda: mover(-1)).pack(fill="x", pady=(10, 2))
            ttk.Button(botoes, text="▼ Descer", command=lambda: mover(1)).pack(fill="x")
        return lista

    def _aba_simples(self, titulo, tipos, funcao, extras=None, dica=""):
        aba = ttk.Frame(self.abas, padding=10)
        self.abas.add(aba, text=titulo)
        ttk.Label(aba, text="Selecione um ou mais arquivos:").pack(anchor="w")
        lista = self._lista_arquivos(aba, tipos)
        rodape = ttk.Frame(aba)
        rodape.pack(fill="x", pady=(8, 0))
        if dica:
            ttk.Label(rodape, text=dica, foreground="#555").pack(side="left")
        ttk.Button(rodape, text=f"Converter  ({titulo})", style="Grande.TButton",
                   command=lambda: self._rodar_lote(lista, funcao, extras() if extras else {})
                   ).pack(side="right")

    def _aba_pdf_excel(self):
        aba = ttk.Frame(self.abas, padding=10)
        self.abas.add(aba, text="PDF → Excel")
        ttk.Label(aba, text="Selecione um ou mais PDFs (as tabelas viram planilhas):").pack(anchor="w")
        lista = self._lista_arquivos(aba, TIPOS_PDF)
        opcoes = ttk.Frame(aba)
        opcoes.pack(fill="x", pady=(8, 0))
        var_uma = tk.BooleanVar(value=False)
        var_num = tk.BooleanVar(value=True)
        ttk.Checkbutton(opcoes, text="Todas as tabelas numa única aba", variable=var_uma).pack(side="left")
        ttk.Checkbutton(opcoes, text="Converter 1.234,56 em número e dd/mm/aaaa em data",
                        variable=var_num).pack(side="left", padx=15)
        ttk.Button(aba, text="Converter  (PDF → Excel)", style="Grande.TButton",
                   command=lambda: self._rodar_lote(
                       lista, conv.pdf_para_excel,
                       {"uma_aba": var_uma.get(), "converter_numeros": var_num.get(),
                        "corrigir_placas": self.var_placas.get()})
                   ).pack(anchor="e", pady=(8, 0))

    def _aba_juntar(self):
        aba = ttk.Frame(self.abas, padding=10)
        self.abas.add(aba, text="Juntar PDFs")
        ttk.Label(aba, text="Adicione os PDFs na ordem desejada (use Subir/Descer):").pack(anchor="w")
        lista = self._lista_arquivos(aba, TIPOS_PDF, com_ordem=True)

        def juntar():
            arqs = list(lista.get(0, "end"))
            if len(arqs) < 2:
                messagebox.showwarning("Juntar PDFs", "Adicione pelo menos 2 arquivos.")
                return
            pasta = self.var_destino.get() or os.path.dirname(arqs[0])
            destino = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=TIPOS_PDF,
                                                   initialdir=pasta, initialfile="PDFs_juntados.pdf")
            if not destino:
                return
            self._rodar_tarefa(lambda log: [conv.juntar_pdfs(arqs, destino, log=log)],
                               f"Juntando {len(arqs)} PDFs")
        ttk.Button(aba, text="Juntar PDFs", style="Grande.TButton", command=juntar).pack(anchor="e", pady=(8, 0))

    def _aba_dividir(self):
        aba = ttk.Frame(self.abas, padding=10)
        self.abas.add(aba, text="Dividir PDF")
        ttk.Label(aba, text="Selecione o PDF:").pack(anchor="w")
        lista = self._lista_arquivos(aba, TIPOS_PDF, multiplos=False)
        linha = ttk.Frame(aba)
        linha.pack(fill="x", pady=(8, 0))
        ttk.Label(linha, text="Páginas:").pack(side="left")
        var_int = tk.StringVar()
        ttk.Entry(linha, textvariable=var_int, width=30).pack(side="left", padx=5)
        ttk.Label(linha, text="ex.: 1-3, 5, 8-10  (em branco = uma página por arquivo)",
                  foreground="#777").pack(side="left")

        def dividir():
            arqs = list(lista.get(0, "end"))
            if not arqs:
                messagebox.showwarning("Dividir PDF", "Selecione um arquivo.")
                return
            destino = self.var_destino.get() or None
            self._rodar_tarefa(lambda log: conv.dividir_pdf(arqs[0], var_int.get(), destino, log=log),
                               f"Dividindo {os.path.basename(arqs[0])}")
        ttk.Button(aba, text="Dividir PDF", style="Grande.TButton", command=dividir).pack(anchor="e", pady=(8, 0))

    # ------------------------------------------------------------- execução
    def _rodar_lote(self, lista, funcao, extras):
        arqs = list(lista.get(0, "end"))
        if not arqs:
            messagebox.showwarning("Conversor", "Adicione pelo menos um arquivo.")
            return
        destino = self.var_destino.get() or None

        def tarefa(log):
            gerados = []
            for i, a in enumerate(arqs, start=1):
                log(f"[{i}/{len(arqs)}] {os.path.basename(a)}")
                try:
                    r = funcao(a, destino, log=log, **extras)
                    gerados.append(r)
                    log(f"  OK -> {os.path.basename(r)}")
                except Exception as e:
                    log(f"  ERRO: {e}")
                self.fila.put(("progresso", i / len(arqs) * 100))
            return gerados
        self._rodar_tarefa(tarefa, f"Convertendo {len(arqs)} arquivo(s)")

    def _rodar_tarefa(self, tarefa, descricao):
        if self.ocupado:
            messagebox.showinfo("Conversor", "Aguarde a conversão atual terminar.")
            return
        self.ocupado = True
        self.progresso.configure(value=0)
        self._log(f"\n=== {descricao} ===")

        def executar():
            try:
                gerados = tarefa(lambda m: self.fila.put(("log", m)))
                gerados = [g for g in (gerados or []) if g]
                if gerados:
                    self.fila.put(("pasta", os.path.dirname(gerados[-1])))
                self.fila.put(("log", f"Concluído: {len(gerados)} arquivo(s) gerado(s)."))
            except Exception as e:
                self.fila.put(("log", f"ERRO: {e}"))
                self.fila.put(("log", traceback.format_exc(limit=2)))
            finally:
                self.fila.put(("progresso", 100))
                self.fila.put(("fim", None))
        threading.Thread(target=executar, daemon=True).start()

    def _ler_fila(self):
        try:
            while True:
                tipo, valor = self.fila.get_nowait()
                if tipo == "log":
                    self._log(valor)
                elif tipo == "progresso":
                    self.progresso.configure(value=valor)
                elif tipo == "pasta":
                    self.ultima_pasta = valor
                    self.btn_abrir.configure(state="normal")
                elif tipo == "fim":
                    self.ocupado = False
        except queue.Empty:
            pass
        self.after(100, self._ler_fila)

    def _log(self, msg):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def _escolher_destino(self):
        p = filedialog.askdirectory()
        if p:
            self.var_destino.set(p)

    def _abrir_pasta(self):
        if self.ultima_pasta and os.path.isdir(self.ultima_pasta):
            if sys.platform == "win32":
                os.startfile(self.ultima_pasta)
            else:
                import subprocess
                subprocess.Popen(["xdg-open", self.ultima_pasta])


def autoteste(pasta):
    """Usado na compilação: gera um PDF de exemplo e testa as conversões
    que não dependem do Office. Grava o resultado em autoteste.txt."""
    import fitz  # PyMuPDF (vem junto com o pdf2docx)
    os.makedirs(pasta, exist_ok=True)
    linhas = []
    try:
        pdf = os.path.join(pasta, "exemplo.pdf")
        doc = fitz.open()
        pg = doc.new_page()
        pg.insert_text((50, 60), "Relatório de Despesas - Ação, manutenção", fontsize=12)
        dados = [["Data", "Placa", "Descrição", "Valor"],
                 ["01/12/2026", "ABC1D23", "Troca de óleo", "1.234,56"],
                 ["05/12/2026", "XYZ9K88", "Pneu", "3.450,00"]]
        x0, y0, lw, lh = 50, 80, 120, 22
        for i, linha in enumerate(dados):
            for j, v in enumerate(linha):
                r = fitz.Rect(x0 + j * lw, y0 + i * lh, x0 + (j + 1) * lw, y0 + (i + 1) * lh)
                pg.draw_rect(r, color=(0, 0, 0), width=0.8)
                pg.insert_text((r.x0 + 4, r.y1 - 7), v, fontsize=10)
        doc.save(pdf)
        doc.close()
        r1 = conv.pdf_para_word(pdf, pasta, log=linhas.append)
        r2 = conv.pdf_para_excel(pdf, pasta, log=linhas.append)
        from openpyxl import load_workbook
        valor = load_workbook(r2).worksheets[0]["D2"].value
        assert abs(float(valor) - 1234.56) < 0.001, f"valor lido: {valor!r}"
        # OCR: transforma o PDF em imagem (como um escaneado) e lê de volta
        import ocr
        assert ocr.disponivel(), "tessdata não encontrado no pacote"
        scan = os.path.join(pasta, "escaneado.pdf")
        src = fitz.open(pdf)
        dsc = fitz.open()
        pix = src[0].get_pixmap(dpi=200, colorspace=fitz.csGRAY)
        nova = dsc.new_page(width=src[0].rect.width, height=src[0].rect.height)
        nova.insert_image(nova.rect, pixmap=pix)
        dsc.save(scan)
        dsc.close()
        src.close()
        r5 = conv.pdf_para_excel(scan, pasta, log=linhas.append)
        v_ocr = load_workbook(r5).worksheets[0]["D2"].value
        assert isinstance(v_ocr, float) and abs(v_ocr - 1234.56) < 0.001, f"OCR leu: {v_ocr!r}"
        r6 = conv.pdf_pesquisavel(scan, pasta, log=linhas.append)
        assert "1.234,56" in fitz.open(r6)[0].get_text(), "PDF pesquisável sem o texto"
        r7 = conv.pdf_para_word(scan, pasta, log=linhas.append)
        assert os.path.getsize(r7) > 0
        linhas.append(f"OCR OK (valor lido: {v_ocr})")
        r3 = conv.juntar_pdfs([pdf, pdf], os.path.join(pasta, "juntado.pdf"))
        r4 = conv.dividir_pdf(r3, "", pasta)
        assert len(r4) == 2
        for r in (r1, r2, r3):
            assert os.path.getsize(r) > 0
        linhas.append("AUTOTESTE OK")
        codigo = 0
    except Exception:
        linhas.append("AUTOTESTE FALHOU")
        linhas.append(traceback.format_exc())
        codigo = 1
    with open(os.path.join(pasta, "autoteste.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(str(l) for l in linhas))
    return codigo


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "--autoteste":
        sys.exit(autoteste(sys.argv[2]))
    App().mainloop()
