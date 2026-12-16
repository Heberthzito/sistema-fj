"""Seção Início: resumo do dia, atalhos e atividade recente."""
import customtkinter as ctk

from ui.tema import *  # noqa: F401,F403
from ui.componentes import linha_cartoes


class AbaInicioMixin:
    def _setup_aba_inicio(self):
        aba = self.tab_inicio
        aba.configure(fg_color="transparent", border_width=0)

        grade, self._inicio_vals = linha_cartoes(
            aba, ["Funcionários no DP", "Fichas de EPI", "Holerites lidos", "Gerados nesta sessão"]
        )
        grade.pack(fill="x", pady=(0, 14))
        if hasattr(self, "_prog_montar_aviso_inicio"):
            self._prog_montar_aviso_inicio(aba)  # vencimento do PGR / PCMSO

        corpo = ctk.CTkFrame(aba, fg_color="transparent")
        corpo.pack(fill="both", expand=True)
        corpo.grid_columnconfigure(0, weight=3, uniform="ini")
        corpo.grid_columnconfigure(1, weight=2, uniform="ini")
        corpo.grid_rowconfigure(0, weight=1)

        atalhos = ctk.CTkFrame(corpo, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=12)
        atalhos.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
        ctk.CTkLabel(atalhos, text="O que você quer fazer?", font=(FONTE_PADRAO, 15, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL, anchor="w").pack(fill="x", padx=18, pady=(16, 8))
        self._inicio_atalhos = []
        for titulo, desc, chave in (
            ("Ler holerites do mês", "Abra o PDF da folha e envie as faltas direto para o ponto", "holerites"),
            ("Gerar folhas de ponto", "Ponto, VR/VT, relação e geração em lote", "dp"),
            ("Atualizar fichas de EPI", "Gera as fichas do mês em PDF para os marcados", "epi"),
            ("Documentos de admissão", "ASO, ficha de registro e certificados", "sst"),
        ):
            item = self._atalho_inicio(atalhos, titulo, desc, chave)
            self._inicio_atalhos.append((chave, item))
        self._inicio_reorganizar_atalhos()

        ativ = ctk.CTkFrame(corpo, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=12)
        ativ.grid(row=0, column=1, sticky="nsew", padx=(7, 0))
        ctk.CTkLabel(ativ, text="Atividade recente", font=(FONTE_PADRAO, 15, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL, anchor="w").pack(fill="x", padx=18, pady=(16, 8))
        self._inicio_lista_ativ = ctk.CTkFrame(ativ, fg_color="transparent")
        self._inicio_lista_ativ.pack(fill="both", expand=True, padx=18, pady=(0, 12))
        self._inicio_labels_ativ = []
        for _ in range(8):
            lbl = ctk.CTkLabel(self._inicio_lista_ativ, text="", font=(FONTE_PADRAO, 12),
                               text_color=COR_TEXTO_SUAVE, anchor="w", justify="left", wraplength=320)
            self._inicio_labels_ativ.append(lbl)
        self._atualizar_inicio()

    def _inicio_reorganizar_atalhos(self):
        """Atalhos seguem o menu: mesma ordem e somem quando a seção está oculta."""
        atalhos = getattr(self, "_inicio_atalhos", None)
        if not atalhos:
            return
        ordem = getattr(self, "menu_cfg", {}).get("ordem", [])
        for _, item in atalhos:
            item.pack_forget()
        for chave, item in sorted(atalhos, key=lambda a: ordem.index(a[0]) if a[0] in ordem else 99):
            if not hasattr(self, "secao_visivel") or self.secao_visivel(chave):
                item.pack(fill="x", padx=18, pady=5)

    def _atalho_inicio(self, parent, titulo, desc, chave):
        card = ctk.CTkFrame(parent, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA,
                            corner_radius=10, cursor="hand2")
        t = ctk.CTkLabel(card, text=titulo, font=(FONTE_PADRAO, 13, "bold"), text_color=COR_TEXTO_PRINCIPAL,
                         anchor="w", cursor="hand2")
        t.pack(fill="x", padx=14, pady=(10, 0))
        d = ctk.CTkLabel(card, text=desc, font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE,
                         anchor="w", cursor="hand2")
        d.pack(fill="x", padx=14, pady=(0, 10))
        seta = ctk.CTkLabel(card, text="›", font=(FONTE_PADRAO, 20), text_color=COR_TEXTO_SUAVE, cursor="hand2")
        seta.place(relx=1.0, rely=0.5, x=-16, anchor="e")

        def entrar(_e=None):
            card.configure(fg_color=COR_SECUNDARIA)

        def sair(_e=None):
            card.configure(fg_color=COR_CARD_INTERNO)

        for w in (card, t, d, seta):
            w.bind("<Button-1>", lambda _e, c=chave: self.mostrar_secao(c))
            w.bind("<Enter>", entrar)
            w.bind("<Leave>", sair)
        return card

    def _atualizar_inicio(self):
        if not hasattr(self, "_inicio_vals"):
            return
        v = self._inicio_vals
        v["Funcionários no DP"].configure(text=str(len(getattr(self, "itens_dp", []))))
        v["Fichas de EPI"].configure(text=str(len(getattr(self, "itens_epi", []))))
        v["Holerites lidos"].configure(text=str(len(getattr(self, "hol_registros", []))))
        v["Gerados nesta sessão"].configure(text=str(len(self.atividades)))
        if hasattr(self, "_prog_atualizar_aviso_inicio"):
            self._prog_atualizar_aviso_inicio()

        for lbl in self._inicio_labels_ativ:
            lbl.pack_forget()
        if not self.atividades:
            lbl = self._inicio_labels_ativ[0]
            lbl.configure(text="Nada gerado ainda nesta sessão. O que você gerar aparece aqui.")
            lbl.pack(fill="x", pady=4)
            return
        for lbl, (hora, texto) in zip(self._inicio_labels_ativ, self.atividades):
            lbl.configure(text=f"{hora}   {texto}")
            lbl.pack(fill="x", pady=4)
