"""Seção Holerites (PDF): antigo app Streamlit integrado ao sistema.

Fluxo: carregar o PDF da folha -> conferir/filtrar funcionários ->
exportar páginas em PDF, exportar Excel ou enviar direto para o Depto Pessoal.
"""
import hashlib
import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import customtkinter as ctk

from core import holerites
from ui.tema import *  # noqa: F401,F403
from ui.tema import _normalizar_texto_busca
from ui.componentes import linha_cartoes

COLUNAS_TABELA = [
    ("sel", "✓", 36, "center"),
    ("Página", "Pág.", 50, "center"),
    ("Nome", "Nome", 260, "w"),
    ("Cargo", "Cargo", 150, "w"),
    ("CPF", "CPF", 120, "center"),
    ("Admissão", "Admissão", 90, "center"),
    ("Faltas", "Faltas", 60, "center"),
    ("FaltasSegSex", "Faltas DSR", 75, "center"),
    ("Empresa", "Empresa", 200, "w"),
]


class AbaHoleritesMixin:
    def _init_holerites(self):
        self.hol_pdf_bytes = None
        self.hol_pdf_nome = ""
        self.hol_registros = []
        self.hol_marcados = set()       # índices (iid) marcados
        self._hol_cache = {}            # sha1 do PDF -> resultado da leitura
        self._hol_after_busca = None
        self._hol_lendo = False

    # ------------------------------------------------------------------ layout
    def _setup_aba_holerites(self):
        aba = self.tab_holerites

        # Barra superior: arquivo + progresso
        topo = ctk.CTkFrame(aba, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA, corner_radius=10)
        topo.pack(fill="x", padx=14, pady=(14, 8))

        linha = ctk.CTkFrame(topo, fg_color="transparent")
        linha.pack(fill="x", padx=12, pady=(10, 4))
        self.btn_hol_abrir = ctk.CTkButton(
            linha, text="📄 Carregar PDF da folha", height=34, corner_radius=8,
            font=(FONTE_PADRAO, 13, "bold"), fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER,
            text_color="#ffffff", command=self._hol_escolher_pdf
        )
        self.btn_hol_abrir.pack(side="left")
        self.lbl_hol_arquivo = ctk.CTkLabel(
            linha, text="Nenhum PDF carregado", font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_SUAVE
        )
        self.lbl_hol_arquivo.pack(side="left", padx=12)

        self.barra_hol = ctk.CTkProgressBar(topo, height=8, corner_radius=4, progress_color=COR_PRIMARIA)
        self.barra_hol.set(0)
        self.barra_hol.pack(fill="x", padx=12, pady=(4, 4))
        self.lbl_hol_status = ctk.CTkLabel(
            topo, text="Os dados lidos podem ser enviados direto para o Depto Pessoal, sem salvar planilha.",
            font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w"
        )
        self.lbl_hol_status.pack(fill="x", padx=12, pady=(0, 8))

        cartoes, self._hol_cartoes = linha_cartoes(
            aba, ["Funcionários lidos", "Com faltas", "Com DSR descontado", "Marcados"]
        )
        cartoes.pack(fill="x", padx=14, pady=(0, 10))

        corpo = ctk.CTkFrame(aba, fg_color="transparent")
        corpo.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        corpo.grid_columnconfigure(0, weight=1)
        corpo.grid_columnconfigure(1, weight=0)
        corpo.grid_rowconfigure(0, weight=1)

        # Tabela
        card_tab = ctk.CTkFrame(corpo, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA, corner_radius=10)
        card_tab.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        busca = ctk.CTkFrame(card_tab, fg_color="transparent")
        busca.pack(fill="x", padx=10, pady=(10, 6))
        self.entry_busca_hol = ctk.CTkEntry(
            busca, placeholder_text="🔍 Pesquisar funcionário (ex: CAICK)", height=32, corner_radius=8,
            border_color=COR_BORDA, fg_color=COR_INPUT, text_color=COR_TEXTO_PRINCIPAL
        )
        self.entry_busca_hol.pack(side="left", fill="x", expand=True)
        self.entry_busca_hol.bind("<KeyRelease>", self._hol_agendar_filtro)
        for texto, cmd in (("Marcar visíveis", self._hol_marcar_visiveis), ("Desmarcar", self._hol_desmarcar_todos)):
            ctk.CTkButton(
                busca, text=texto, width=110, height=32, corner_radius=8, font=(FONTE_PADRAO, 12, "bold"),
                fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                command=cmd
            ).pack(side="left", padx=(8, 0))

        moldura = tk.Frame(card_tab, bd=0, highlightthickness=0)
        moldura.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.tree_hol = ttk.Treeview(
            moldura, columns=[c[0] for c in COLUNAS_TABELA], show="headings",
            selectmode="none", style="Hol.Treeview"
        )
        for chave, titulo, largura, ancora in COLUNAS_TABELA:
            self.tree_hol.heading(chave, text=titulo)
            self.tree_hol.column(chave, width=largura, minwidth=30, anchor=ancora, stretch=chave in ("Nome", "Empresa"))
        sb_y = ctk.CTkScrollbar(moldura, command=self.tree_hol.yview)
        sb_x = ctk.CTkScrollbar(moldura, orientation="horizontal", command=self.tree_hol.xview)
        self.tree_hol.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        self.tree_hol.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        moldura.grid_rowconfigure(0, weight=1)
        moldura.grid_columnconfigure(0, weight=1)
        self.tree_hol.bind("<Button-1>", self._hol_clique_linha)
        self._hol_moldura = moldura
        self._estilizar_tabela_holerites(ctk.get_appearance_mode())

        # Painel de ações
        painel = ctk.CTkFrame(corpo, width=270, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA, corner_radius=10)
        painel.grid(row=0, column=1, sticky="ns")
        painel.pack_propagate(False)

        self.lbl_hol_total = ctk.CTkLabel(painel, text="0")  # valor mostrado nos cartões de cima
        ctk.CTkLabel(painel, text="Ações", font=(FONTE_PADRAO, 15, "bold"), text_color=COR_TEXTO_PRINCIPAL,
                     anchor="w").pack(fill="x", padx=16, pady=(16, 0))
        self.lbl_hol_marcados = ctk.CTkLabel(
            painel, text="0 marcados", font=(FONTE_PADRAO, 13, "bold"), text_color=COR_TEXTO_PRINCIPAL
        )
        self.lbl_hol_marcados.pack(anchor="w", padx=16, pady=(0, 14))

        def botao(texto, cmd, cor=COR_PRIMARIA, hover=COR_PRIMARIA_HOVER):
            b = ctk.CTkButton(
                painel, text=texto, height=38, corner_radius=8, font=(FONTE_PADRAO, 12, "bold"),
                fg_color=cor, hover_color=hover, text_color="#ffffff", command=cmd
            )
            b.pack(fill="x", padx=14, pady=5)
            return b

        ctk.CTkLabel(painel, text="ENVIAR", font=(FONTE_PADRAO, 10, "bold"), text_color=COR_TEXTO_SUAVE).pack(anchor="w", padx=16)
        self.btn_hol_enviar_dp = botao("➡️  Enviar para Depto Pessoal", self._hol_enviar_dp, COR_SUCESSO, COR_SUCESSO_HOVER)
        ctk.CTkLabel(
            painel, text="Envia os marcados (ou todos, se nenhum\nestiver marcado) para a Folha de Ponto.",
            font=(FONTE_PADRAO, 10), text_color=COR_TEXTO_SUAVE, justify="left"
        ).pack(anchor="w", padx=16, pady=(0, 12))

        ctk.CTkLabel(painel, text="EXPORTAR", font=(FONTE_PADRAO, 10, "bold"), text_color=COR_TEXTO_SUAVE).pack(anchor="w", padx=16)
        self.btn_hol_word = botao("📝  Word dos marcados (.docx)", self._hol_exportar_word)
        self.btn_hol_pdf = botao("📄  PDF dos marcados", self._hol_exportar_pdf)
        self.btn_hol_excel = botao("📊  Excel completo (.xlsx)", self._hol_exportar_excel)

        self._hol_atualizar_botoes()

    def _estilizar_tabela_holerites(self, modo: str):
        if not hasattr(self, "tree_hol"):
            return
        escuro = str(modo).lower() == "dark"
        fundo, texto, cab, cab_txt, borda, alt = (
            ("#1e1e23", "#e4e4e7", "#32323a", "#f4f4f5", "#36363e", "#242429") if escuro else
            ("#ffffff", "#1e293b", "#e2e8f0", "#0f172a", "#cbd5e1", "#f8fafc")
        )
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.layout("Hol.Treeview", [("Hol.Treeview.treearea", {"sticky": "nswe"})])
        st.configure("Hol.Treeview", background=fundo, fieldbackground=fundo, foreground=texto,
                     rowheight=28, borderwidth=0, font=(FONTE_PADRAO, 10))
        st.configure("Hol.Treeview.Heading", background=cab, foreground=cab_txt, relief="flat",
                     font=(FONTE_PADRAO, 10, "bold"))
        st.map("Hol.Treeview.Heading", background=[("active", borda)])
        self.tree_hol.tag_configure("par", background=alt)
        self.tree_hol.tag_configure("marcado", background="#1d4ed8" if escuro else "#dbeafe")
        self._hol_moldura.configure(bg=fundo)

    # ---------------------------------------------------------------- leitura
    def _hol_escolher_pdf(self):
        if self._hol_lendo:
            return
        caminho = filedialog.askopenfilename(title="Selecione o PDF da folha", filetypes=[("PDF", "*.pdf")])
        if not caminho:
            return
        try:
            with open(caminho, "rb") as f:
                dados = f.read()
        except OSError as e:
            messagebox.showerror("Erro", f"Não foi possível abrir o PDF:\n{e}")
            return

        self.hol_pdf_bytes = dados
        self.hol_pdf_nome = os.path.basename(caminho)
        self.lbl_hol_arquivo.configure(text=self.hol_pdf_nome, text_color=COR_TEXTO_PRINCIPAL)

        chave = hashlib.sha1(dados).hexdigest()
        if chave in self._hol_cache:
            self._hol_leitura_concluida(self._hol_cache[chave])
            return

        self._hol_lendo = True
        self.btn_hol_abrir.configure(state="disabled")
        self.barra_hol.set(0)
        self.lbl_hol_status.configure(text="Lendo o PDF...", text_color=COR_TEXTO_SUAVE)

        def progresso(atual, total):
            self.after(0, lambda: (self.barra_hol.set(atual / max(total, 1)),
                                   self.lbl_hol_status.configure(text=f"Lendo página {atual} de {total}...")))

        def tarefa():
            try:
                res = holerites.ler_holerites(dados, progresso)
                self._hol_cache[chave] = res
                self.after(0, lambda: self._hol_leitura_concluida(res))
            except Exception as e:
                msg = str(e)
                self.after(0, lambda: self._hol_leitura_falhou(msg))

        threading.Thread(target=tarefa, daemon=True).start()

    def _hol_leitura_falhou(self, msg: str):
        self._hol_lendo = False
        self.btn_hol_abrir.configure(state="normal")
        self.barra_hol.set(0)
        self.lbl_hol_status.configure(text="Falha ao ler o PDF.", text_color=COR_ERRO_TEXTO)
        if hasattr(self, "_aloc_atualizar_status"):
            self._aloc_atualizar_status()
        messagebox.showerror("Erro", f"Falha ao ler o PDF:\n{msg}")

    def _hol_leitura_concluida(self, res: dict):
        self._hol_lendo = False
        self.btn_hol_abrir.configure(state="normal")
        self.barra_hol.set(1)
        self.hol_registros = res["registros"]
        self.hol_marcados = set()

        n = len(self.hol_registros)
        if n:
            txt = f"Leitura concluída: {n} funcionário(s) encontrado(s)."
            cor = COR_VERDE_TEXTO
        else:
            txt = "Nenhum funcionário encontrado neste PDF."
            cor = COR_ALERTA_TEXTO
        if res.get("paginas_sem_texto"):
            pags = ", ".join(map(str, res["paginas_sem_texto"][:10]))
            txt += f"  Páginas sem texto (escaneadas, sem OCR instalado): {pags}"
            cor = COR_ALERTA_TEXTO
        elif res.get("ocr_usado"):
            txt += "  Algumas páginas foram lidas por OCR; confira os dados."
        self.lbl_hol_status.configure(text=txt, text_color=cor)

        if self.entry_busca_hol.get():
            self.entry_busca_hol.delete(0, "end")
        self._hol_preencher_tabela()
        if hasattr(self, "_atualizar_info_lote"):
            self._atualizar_info_lote()  # aba "Gerar em Lote" mostra o PDF carregado
        if hasattr(self, "_aloc_holerites_lidos"):
            self._aloc_holerites_lidos()  # aba "Marcar por PDF"

    # ----------------------------------------------------------------- tabela
    def _hol_preencher_tabela(self):
        termo = _normalizar_texto_busca(self.entry_busca_hol.get())
        self.tree_hol.delete(*self.tree_hol.get_children())
        linha = 0
        for idx, reg in enumerate(self.hol_registros):
            if termo and termo not in _normalizar_texto_busca(reg["Nome"]):
                continue
            marcado = idx in self.hol_marcados
            valores = ["☑" if marcado else "☐"] + [reg.get(c[0], "") for c in COLUNAS_TABELA[1:]]
            tags = ("marcado",) if marcado else (("par",) if linha % 2 else ())
            self.tree_hol.insert("", "end", iid=str(idx), values=valores, tags=tags)
            linha += 1
        self._hol_atualizar_botoes()

    def _hol_agendar_filtro(self, event=None):
        if self._hol_after_busca:
            self.after_cancel(self._hol_after_busca)
        self._hol_after_busca = self.after(200, self._hol_preencher_tabela)

    def _hol_clique_linha(self, event):
        if self.tree_hol.identify_region(event.x, event.y) != "cell":
            return
        iid = self.tree_hol.identify_row(event.y)
        if not iid:
            return
        idx = int(iid)
        if idx in self.hol_marcados:
            self.hol_marcados.discard(idx)
        else:
            self.hol_marcados.add(idx)
        self._hol_preencher_tabela()
        self.tree_hol.see(iid)

    def _hol_marcar_visiveis(self):
        self.hol_marcados.update(int(i) for i in self.tree_hol.get_children())
        self._hol_preencher_tabela()

    def _hol_desmarcar_todos(self):
        self.hol_marcados.clear()
        self._hol_preencher_tabela()

    def _hol_atualizar_botoes(self):
        n = len(self.hol_registros)
        m = len(self.hol_marcados)
        self.lbl_hol_total.configure(text=str(n))
        if hasattr(self, "_hol_cartoes"):
            c = self._hol_cartoes
            c["Funcionários lidos"].configure(text=str(n))
            c["Com faltas"].configure(text=str(sum(1 for r in self.hol_registros if str(r.get("Faltas", "")).strip())))
            c["Com DSR descontado"].configure(text=str(sum(1 for r in self.hol_registros if str(r.get("FaltasSegSex", "")).strip())))
            c["Marcados"].configure(text=str(m))
        if hasattr(self, "_atualizar_inicio"):
            self._atualizar_inicio()
        self.lbl_hol_marcados.configure(text=f"{m} marcado(s)")
        self.btn_hol_enviar_dp.configure(state="normal" if n else "disabled")
        self.btn_hol_excel.configure(state="normal" if n else "disabled")
        self.btn_hol_word.configure(
            state="normal" if m else "disabled",
            text=f"📝  Word dos marcados ({m} pág.)" if m else "📝  Word dos marcados (.docx)"
        )
        self.btn_hol_pdf.configure(
            state="normal" if m else "disabled",
            text=f"📄  PDF dos marcados ({m} pág.)" if m else "📄  PDF dos marcados"
        )

    def _hol_registros_marcados(self) -> list:
        return [self.hol_registros[i] for i in sorted(self.hol_marcados)]

    # ----------------------------------------------------------------- ações
    def _hol_exportar_pdf(self):
        regs = self._hol_registros_marcados()
        if not regs or not self.hol_pdf_bytes:
            messagebox.showwarning("Aviso", "Marque ao menos 1 funcionário na tabela.")
            return
        destino = filedialog.asksaveasfilename(
            title="Salvar PDF dos selecionados", defaultextension=".pdf",
            initialdir=self.pasta_saida, initialfile="holerites_selecionados.pdf",
            filetypes=[("PDF", "*.pdf")]
        )
        if not destino:
            return
        try:
            paginas = [r["Página"] for r in regs]
            with open(destino, "wb") as f:
                f.write(holerites.extrair_paginas_pdf(self.hol_pdf_bytes, paginas))
            messagebox.showinfo("Sucesso", f"PDF com {len(paginas)} página(s) salvo em:\n{destino}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def _hol_exportar_word(self):
        """Separa só os holerites marcados e converte essas páginas para Word."""
        regs = self._hol_registros_marcados()
        if not regs or not self.hol_pdf_bytes:
            messagebox.showwarning("Aviso", "Marque ao menos 1 funcionário na tabela.")
            return
        destino = filedialog.asksaveasfilename(
            title="Salvar holerites selecionados em Word", defaultextension=".docx",
            initialdir=self.pasta_saida, initialfile="Holerites selecionados.docx",
            filetypes=[("Documento Word", "*.docx")]
        )
        if not destino:
            return
        paginas = [r["Página"] for r in regs]
        pdf_bytes = self.hol_pdf_bytes

        def tarefa(progresso):
            salvo = holerites.salvar_holerites_word(pdf_bytes, paginas, destino)
            return ("info", f"Word com {len(paginas)} holerite(s) salvo em:\n{salvo}",
                    f"Holerites em Word: {len(paginas)}")

        self.executar_em_segundo_plano("Salvando holerites em Word", tarefa)

    def _hol_exportar_excel(self):
        if not self.hol_registros:
            return
        destino = filedialog.asksaveasfilename(
            title="Salvar Excel", defaultextension=".xlsx", initialdir=self.pasta_saida,
            initialfile="folha_pagamento_completa.xlsx", filetypes=[("Excel", "*.xlsx")]
        )
        if not destino:
            return
        try:
            holerites.salvar_excel(self.hol_registros, destino)
            messagebox.showinfo("Sucesso", f"Planilha salva em:\n{destino}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def _hol_enviar_dp(self):
        regs = self._hol_registros_marcados() or self.hol_registros
        if not regs:
            return
        funcionarios = holerites.para_funcionarios_dp(regs)
        origem = f"{self.hol_pdf_nome} (holerites)"
        self.carregar_funcionarios_dp(funcionarios, origem)
        self.mostrar_secao("dp")
        try:
            self.sub_tabview_dp.set("Folha de Ponto")
        except Exception:
            pass
        com_faltas = sum(1 for f in funcionarios if f["faltas_totais"])
        messagebox.showinfo(
            "Enviado para o Depto Pessoal",
            f"{len(funcionarios)} funcionário(s) carregado(s) na Folha de Ponto "
            f"({com_faltas} com faltas).\nConfira o mês e o ano e clique em gerar."
        )
