"""Seletor de empresa no topo do menu lateral e janela "Empresas".

Cada empresa tem os próprios modelos, fichas de EPI, PGR/PCMSO, funcionários e saídas
(ver core/empresas.py). Trocar de empresa reabre o sistema já na pasta dela.
"""
import customtkinter as ctk
from tkinter import messagebox

from core import empresas
from ui.tema import *  # noqa: F401,F403


class EmpresasMixin:
    # ------------------------------------------------------------------ menu lateral
    def _criar_marca_empresa(self, sidebar):
        """Logo (sigla da empresa), nome do sistema e botão para trocar de empresa."""
        emp = empresas.ativa()
        marca = ctk.CTkFrame(sidebar, fg_color="transparent")
        marca.pack(fill="x", padx=18, pady=(22, 10))
        self.lbl_sigla_empresa = ctk.CTkLabel(
            marca, text=empresas.sigla_ativa(), width=36, height=36, corner_radius=9,
            fg_color=COR_PRIMARIA, text_color="#ffffff",
            font=(FONTE_PADRAO, 14 if len(empresas.sigla_ativa()) <= 2 else 11, "bold")
        )
        self.lbl_sigla_empresa.pack(side="left")
        textos = ctk.CTkFrame(marca, fg_color="transparent")
        textos.pack(side="left", padx=(10, 0))
        ctk.CTkLabel(textos, text=empresas.NOME_SISTEMA, font=(FONTE_PADRAO, 15, "bold"),
                     text_color=COR_MENU_TEXTO_ATIVO, anchor="w", height=18).pack(anchor="w")
        ctk.CTkLabel(textos, text=empresas.SUBTITULO_SISTEMA, font=(FONTE_PADRAO, 11),
                     text_color=COR_MENU_TEXTO, anchor="w", height=16).pack(anchor="w")

        ctk.CTkLabel(sidebar, text="EMPRESA", font=(FONTE_PADRAO, 10, "bold"),
                     text_color=COR_MENU_TEXTO, anchor="w").pack(fill="x", padx=24, pady=(4, 2))
        self.btn_empresa_ativa = ctk.CTkButton(
            sidebar, text=self._texto_botao_empresa(emp["nome"]), anchor="w", height=36,
            corner_radius=9, font=(FONTE_PADRAO, 12, "bold"), fg_color=COR_MENU_HOVER,
            hover_color=COR_PRIMARIA_HOVER, text_color=COR_MENU_TEXTO_ATIVO,
            command=self._abrir_janela_empresas
        )
        self.btn_empresa_ativa.pack(fill="x", padx=12, pady=(0, 16))

    @staticmethod
    def _texto_botao_empresa(nome: str) -> str:
        curto = nome if len(nome) <= 22 else nome[:21].rstrip() + "…"
        return f"{curto}  ▾"

    # ------------------------------------------------------------------ janela
    def _abrir_janela_empresas(self):
        if getattr(self, "_janela_empresas", None) is not None and self._janela_empresas.winfo_exists():
            self._janela_empresas.lift()
            self._janela_empresas.focus_force()
            return
        win = ctk.CTkToplevel(self)
        self._janela_empresas = win
        win.title("Empresas")
        win.geometry("560x560")
        win.minsize(500, 460)
        win.configure(fg_color=COR_FUNDO)
        win.transient(self)
        win.after(50, win.grab_set)

        ctk.CTkLabel(win, text="Empresas atendidas", font=(FONTE_PADRAO, 18, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL, anchor="w").pack(fill="x", padx=24, pady=(20, 2))
        ctk.CTkLabel(
            win, anchor="w", justify="left", wraplength=500, font=(FONTE_PADRAO, 12),
            text_color=COR_TEXTO_SUAVE,
            text=("Cada empresa tem os próprios funcionários, fichas de EPI, PGR/PCMSO, "
                  "modelos e pasta de saídas. Ao trocar, o sistema reabre já com os dados dela.")
        ).pack(fill="x", padx=24, pady=(0, 12))

        self._lista_empresas = ctk.CTkScrollableFrame(win, fg_color=COR_CARD, corner_radius=12,
                                                      border_width=1, border_color=COR_BORDA)
        self._lista_empresas.pack(fill="both", expand=True, padx=24)

        rodape = ctk.CTkFrame(win, fg_color="transparent")
        rodape.pack(fill="x", padx=24, pady=16)
        ctk.CTkButton(rodape, text="+ Nova empresa", height=38, corner_radius=10,
                      font=(FONTE_PADRAO, 13, "bold"), fg_color=COR_PRIMARIA,
                      hover_color=COR_PRIMARIA_HOVER, command=lambda: self._form_empresa(win)
                      ).pack(side="left")
        ctk.CTkButton(rodape, text="Fechar", height=38, corner_radius=10, font=(FONTE_PADRAO, 13),
                      fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER,
                      text_color=COR_TEXTO_SECUNDARIA, command=win.destroy).pack(side="right")
        self._preencher_lista_empresas()

    def _preencher_lista_empresas(self):
        for w in self._lista_empresas.winfo_children():
            w.destroy()
        id_ativa = empresas.ativa()["id"]
        for emp in empresas.listar():
            atual = emp["id"] == id_ativa
            card = ctk.CTkFrame(self._lista_empresas, fg_color=COR_CARD_INTERNO, corner_radius=10,
                                border_width=2 if atual else 1,
                                border_color=COR_PRIMARIA if atual else COR_BORDA)
            card.pack(fill="x", padx=6, pady=5)
            sigla = emp.get("sigla") or empresas.sigla_de(emp["nome"])
            ctk.CTkLabel(card, text=sigla, width=40, height=40, corner_radius=9,
                         fg_color=COR_PRIMARIA if atual else COR_SECUNDARIA,
                         text_color="#ffffff" if atual else COR_TEXTO_SECUNDARIA,
                         font=(FONTE_PADRAO, 13 if len(sigla) <= 2 else 11, "bold")
                         ).pack(side="left", padx=12, pady=10)
            textos = ctk.CTkFrame(card, fg_color="transparent")
            textos.pack(side="left", fill="x", expand=True)
            ctk.CTkLabel(textos, text=emp["nome"], font=(FONTE_PADRAO, 13, "bold"),
                         text_color=COR_TEXTO_PRINCIPAL, anchor="w").pack(fill="x")
            detalhe = "Aberta agora" if atual else (f"CNPJ {emp['cnpj']}" if emp.get("cnpj") else "")
            if detalhe:
                ctk.CTkLabel(textos, text=detalhe, font=(FONTE_PADRAO, 11),
                             text_color=COR_VERDE_TEXTO if atual else COR_TEXTO_SUAVE,
                             anchor="w").pack(fill="x")
            ctk.CTkButton(card, text="Editar", width=64, height=30, corner_radius=8,
                          font=(FONTE_PADRAO, 12), fg_color=COR_SECUNDARIA,
                          hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                          command=lambda e=emp: self._form_empresa(self._janela_empresas, e)
                          ).pack(side="right", padx=(4, 12))
            if not atual:
                ctk.CTkButton(card, text="Abrir", width=64, height=30, corner_radius=8,
                              font=(FONTE_PADRAO, 12, "bold"), fg_color=COR_PRIMARIA,
                              hover_color=COR_PRIMARIA_HOVER,
                              command=lambda e=emp: self._trocar_empresa(e)).pack(side="right")

    def _form_empresa(self, pai, emp=None):
        """Cadastro (emp=None) ou edição de uma empresa."""
        novo = emp is None
        win = ctk.CTkToplevel(pai)
        win.title("Nova empresa" if novo else "Editar empresa")
        win.geometry("460x420" if novo else "460x340")
        win.resizable(False, False)
        win.configure(fg_color=COR_FUNDO)
        win.transient(pai)
        win.after(50, win.grab_set)

        def campo(rotulo, valor="", largura=None):
            ctk.CTkLabel(win, text=rotulo, font=(FONTE_PADRAO, 12, "bold"),
                         text_color=COR_TEXTO_PRINCIPAL, anchor="w").pack(fill="x", padx=24, pady=(12, 2))
            e = ctk.CTkEntry(win, height=36, corner_radius=8, fg_color=COR_INPUT,
                             border_color=COR_BORDA, font=(FONTE_PADRAO, 13), width=largura or 0)
            e.pack(fill="x" if not largura else None, anchor="w", padx=24)
            if valor:
                e.insert(0, valor)
            return e

        e_nome = campo("Nome da empresa (razão social)", "" if novo else emp["nome"])
        e_sigla = campo("Sigla no menu (até 3 letras)", "" if novo else emp.get("sigla", ""), 100)
        e_cnpj = campo("CNPJ (opcional)", "" if novo else emp.get("cnpj", ""), 220)

        var_copiar = ctk.BooleanVar(value=True)
        if novo:
            ativa = empresas.ativa()
            ctk.CTkCheckBox(
                win, variable=var_copiar, font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_PRINCIPAL,
                text=f"Copiar os modelos de documentos da {ativa.get('sigla') or ativa['nome']}\n"
                     "(ASO, ficha, certificados, ponto, VR/VT, recibos; sem funcionários)"
            ).pack(fill="x", padx=24, pady=(16, 0))

        lbl_erro = ctk.CTkLabel(win, text="", font=(FONTE_PADRAO, 12), text_color=COR_ERRO_TEXTO, anchor="w")
        lbl_erro.pack(fill="x", padx=24, pady=(8, 0))

        def salvar():
            try:
                if novo:
                    criada = empresas.criar(e_nome.get(), e_sigla.get(), e_cnpj.get(),
                                            copiar_modelos_de=empresas.ativa()["id"] if var_copiar.get() else None)
                else:
                    criada = empresas.editar(emp["id"], e_nome.get(), e_sigla.get(), e_cnpj.get())
            except (ValueError, OSError) as erro:
                lbl_erro.configure(text=str(erro))
                return
            win.destroy()
            if novo:
                self.registrar_atividade(f"Empresa cadastrada: {criada['nome']}")
                if messagebox.askyesno("Empresa cadastrada",
                                       f"{criada['nome']} foi cadastrada.\n\nAbrir agora?", parent=pai):
                    self._trocar_empresa(criada)
                    return
            elif criada["id"] == empresas.ativa()["id"]:
                self._atualizar_marca_empresa()
            if pai.winfo_exists() and hasattr(self, "_lista_empresas"):
                self._preencher_lista_empresas()

        botoes = ctk.CTkFrame(win, fg_color="transparent")
        botoes.pack(side="bottom", fill="x", padx=24, pady=18)
        ctk.CTkButton(botoes, text="Cadastrar" if novo else "Salvar", height=38, corner_radius=10,
                      font=(FONTE_PADRAO, 13, "bold"), fg_color=COR_PRIMARIA,
                      hover_color=COR_PRIMARIA_HOVER, command=salvar).pack(side="right")
        ctk.CTkButton(botoes, text="Cancelar", height=38, corner_radius=10, font=(FONTE_PADRAO, 13),
                      fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER,
                      text_color=COR_TEXTO_SECUNDARIA, command=win.destroy).pack(side="right", padx=(0, 8))
        win.bind("<Return>", lambda _e: salvar())
        e_nome.focus_set()

    def _atualizar_marca_empresa(self):
        emp = empresas.ativa()
        sigla = empresas.sigla_ativa()
        self.lbl_sigla_empresa.configure(text=sigla, font=(FONTE_PADRAO, 14 if len(sigla) <= 2 else 11, "bold"))
        self.btn_empresa_ativa.configure(text=self._texto_botao_empresa(emp["nome"]))
        self.title(f"{empresas.NOME_SISTEMA} – {emp['nome']}")

    # ------------------------------------------------------------------ troca
    def _trocar_empresa(self, emp):
        if getattr(self, "_tarefa_ativa", None):
            messagebox.showinfo("Aguarde", f"Ainda estou terminando: {self._tarefa_ativa}.\n"
                                           "Troque de empresa quando acabar.")
            return
        try:
            empresas.definir_ativa(emp["id"])
            empresas.reiniciar_programa()
        except Exception as erro:
            messagebox.showerror("Erro", f"Não consegui abrir {emp['nome']}:\n{erro}")
            return
        self.destroy()
