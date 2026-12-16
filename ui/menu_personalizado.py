"""Menu lateral personalizável: ordem, ocultar itens e selos "beta" / "novo".

A janela "Organizar menu" abre pela engrenagem ao lado de MÓDULOS.
As regras (salvar, vencer o selo "novo" etc.) ficam em core/menu_config.py.
"""
import customtkinter as ctk

from core import menu_config
from ui.tema import *  # noqa: F401,F403
from ui.componentes import icone_menu, icone_menu_ativo, icone_tema

# (fundo, texto) de cada selo no menu lateral, que é escuro nos dois modos.
CORES_SELO = {
    "beta": ("#4a3410", "#fcd34d"),
    "novo": ("#123d27", "#6ee7b7"),
}
ROTULO_SELO = {"": "Sem selo", "beta": "Beta", "novo": "Novo"}


class MenuPersonalizadoMixin:
    # ------------------------------------------------------------------ montagem
    def _criar_menu_modulos(self, sidebar, secoes):
        """Cabeçalho MÓDULOS (com a engrenagem) + botões das seções."""
        self._secoes_menu = secoes
        self.menu_cfg = menu_config.carregar([s[0] for s in secoes])

        topo = ctk.CTkFrame(sidebar, fg_color="transparent")
        topo.pack(fill="x", padx=(24, 12), pady=(0, 4))
        ctk.CTkLabel(topo, text="MÓDULOS", font=(FONTE_PADRAO, 10, "bold"),
                     text_color=COR_MENU_TEXTO, anchor="w").pack(side="left")
        ctk.CTkButton(
            topo, text="", image=icone_menu("config", 16), width=28, height=24, corner_radius=7,
            fg_color="transparent", hover_color=COR_MENU_HOVER, command=self._abrir_organizar_menu
        ).pack(side="right")

        self._menu_lista = ctk.CTkFrame(sidebar, fg_color="transparent")
        self._menu_lista.pack(fill="x")

        self.botoes_menu = {}
        self._icones_menu = {}
        self._badges_menu = {}   # informação da seção (ex.: "47", "20d")
        self._selos_menu = {}    # selo escolhido por você ("beta" / "novo")
        for chave, rotulo, *_ in secoes:
            self._icones_menu[chave] = (icone_menu(chave), icone_menu_ativo(chave))
            btn = ctk.CTkButton(
                self._menu_lista, text=rotulo, image=self._icones_menu[chave][0], compound="left",
                anchor="w", height=42, corner_radius=9,
                font=(FONTE_PADRAO, 13), fg_color="transparent",
                hover_color=COR_MENU_HOVER, text_color=COR_MENU_TEXTO,
                command=lambda c=chave: self.mostrar_secao(c)
            )
            self.botoes_menu[chave] = btn
        self._aplicar_menu()
        # Se o sistema ficar aberto de um dia para o outro, o selo "novo" vence do mesmo jeito.
        self.after(60 * 60 * 1000, self._revisar_selos_menu)

    def _aplicar_menu(self):
        cfg = self.menu_cfg
        for btn in self.botoes_menu.values():
            btn.pack_forget()
        for chave in cfg["ordem"]:
            if chave not in cfg["ocultos"]:
                self.botoes_menu[chave].pack(fill="x", padx=12, pady=2)
        for chave in self.botoes_menu:
            self._definir_selo_menu(chave, cfg["selos"].get(chave, {}).get("tipo", ""))
        if hasattr(self, "_inicio_reorganizar_atalhos"):
            self._inicio_reorganizar_atalhos()

    def _revisar_selos_menu(self):
        cfg, mudou = menu_config.normalizar(self.menu_cfg, [s[0] for s in self._secoes_menu])
        if mudou:
            self.menu_cfg = cfg
            menu_config.salvar(cfg)
            self._aplicar_menu()
        self.after(60 * 60 * 1000, self._revisar_selos_menu)

    def secao_visivel(self, chave) -> bool:
        return chave not in self.menu_cfg["ocultos"]

    # ------------------------------------------------------------------ etiquetas do botão
    def _definir_badge_menu(self, chave, texto):
        """Etiqueta de informação (contagem, dias para vencer...). Texto vazio esconde."""
        self._etiqueta_menu(self._badges_menu, chave, texto, (COR_MENU_HOVER, COR_MENU_TEXTO_ATIVO))

    def _definir_selo_menu(self, chave, tipo):
        cores = CORES_SELO.get(tipo, CORES_SELO["beta"])
        self._etiqueta_menu(self._selos_menu, chave, tipo, cores)

    def _etiqueta_menu(self, onde, chave, texto, cores):
        btn = self.botoes_menu.get(chave)
        if btn is None:
            return
        lbl = onde.get(chave)
        if not texto:
            if lbl is not None:
                lbl.place_forget()
                lbl._fj_texto = ""
            self._posicionar_etiquetas_menu(chave)
            return
        if lbl is None:
            lbl = ctk.CTkLabel(btn, text="", height=18, corner_radius=9, font=(FONTE_PADRAO, 10, "bold"))
            onde[chave] = lbl
        lbl.configure(text=f" {texto} ", fg_color=cores[0], text_color=cores[1])
        lbl._fj_texto = texto
        self._posicionar_etiquetas_menu(chave)

    def _posicionar_etiquetas_menu(self, chave):
        """Informação fica na ponta direita; o selo vem logo antes dela."""
        x = -10
        for onde in (self._badges_menu, self._selos_menu):
            lbl = onde.get(chave)
            if lbl is None or not getattr(lbl, "_fj_texto", ""):
                continue
            lbl.place(relx=1.0, rely=0.5, x=x, anchor="e")
            lbl.update_idletasks()
            escala = lbl._get_widget_scaling() or 1
            x -= lbl.winfo_reqwidth() / escala + 5

    # ------------------------------------------------------------------ janela "Organizar menu"
    def _abrir_organizar_menu(self):
        if getattr(self, "_janela_menu", None) is not None and self._janela_menu.winfo_exists():
            self._janela_menu.lift()
            self._janela_menu.focus_force()
            return

        rotulos = {s[0]: s[1] for s in self._secoes_menu}
        cfg = self.menu_cfg
        estado = {
            "ordem": list(cfg["ordem"]),
            "ocultos": set(cfg["ocultos"]),
            "selos": {c: dict(s) for c, s in cfg["selos"].items()},
        }

        win = ctk.CTkToplevel(self)
        self._janela_menu = win
        win.title("Organizar menu")
        win.geometry("620x720")
        win.minsize(560, 520)
        win.configure(fg_color=COR_FUNDO)
        win.transient(self)
        win.after(100, win.grab_set)
        win.after(250, lambda: self._icone_janela(win))

        ctk.CTkLabel(win, text="Organizar menu", font=(FONTE_PADRAO, 17, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL, anchor="w").pack(fill="x", padx=22, pady=(18, 2))
        ctk.CTkLabel(
            win, font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_SUAVE, anchor="w", justify="left", wraplength=570,
            text=("Use as setas para mudar a ordem, desligue o que você não está usando e escolha um selo. "
                  f"O selo Beta fica até você tirar; o selo Novo some sozinho depois de {menu_config.DIAS_SELO_NOVO} dias."),
        ).pack(fill="x", padx=22, pady=(0, 12))

        lista = ctk.CTkScrollableFrame(win, fg_color="transparent")
        lista.pack(fill="both", expand=True, padx=12)

        linhas = {}

        def texto_dica(chave):
            selo = estado["selos"].get(chave)
            partes = []
            if chave in estado["ocultos"]:
                partes.append("Oculto no menu")
            if selo and selo["tipo"] == "novo":
                d = menu_config.dias_restantes_novo(selo)
                partes.append("Selo Novo some hoje" if d <= 1 else f"Selo Novo some em {d} dias")
            if chave in menu_config.FIXAS:
                partes.append("Sempre visível")
            return "  ·  ".join(partes)

        def atualizar_linha(chave):
            ln = linhas[chave]
            oculto = chave in estado["ocultos"]
            ln["nome"].configure(text_color=COR_TEXTO_SUAVE if oculto else COR_TEXTO_PRINCIPAL)
            ln["dica"].configure(text=texto_dica(chave))
            i = estado["ordem"].index(chave)
            ln["cima"].configure(state="disabled" if i == 0 else "normal")
            ln["baixo"].configure(state="disabled" if i == len(estado["ordem"]) - 1 else "normal")

        def redesenhar():
            for ln in linhas.values():
                ln["card"].pack_forget()
            for chave in estado["ordem"]:
                linhas[chave]["card"].pack(fill="x", padx=8, pady=4)
                atualizar_linha(chave)

        def mover(chave, passo):
            o = estado["ordem"]
            i = o.index(chave)
            j = i + passo
            if 0 <= j < len(o):
                o[i], o[j] = o[j], o[i]
                redesenhar()

        def trocar_visivel(chave, var):
            if var.get():
                estado["ocultos"].discard(chave)
            else:
                estado["ocultos"].add(chave)
            atualizar_linha(chave)

        def trocar_selo(chave, rotulo):
            tipo = next(t for t, r in ROTULO_SELO.items() if r == rotulo)
            atual = estado["selos"].get(chave)
            if not tipo:
                estado["selos"].pop(chave, None)
            elif not atual or atual["tipo"] != tipo:
                estado["selos"][chave] = {"tipo": tipo, "desde": menu_config._hoje().isoformat()}
            atualizar_linha(chave)

        def botao_seta(parent, texto, comando):
            return ctk.CTkButton(parent, text=texto, width=30, height=22, corner_radius=6,
                                 font=(FONTE_PADRAO, 11), fg_color=COR_SECUNDARIA,
                                 hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                                 text_color_disabled=COR_BORDA, command=comando)

        for chave in estado["ordem"]:
            card = ctk.CTkFrame(lista, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=10)
            setas = ctk.CTkFrame(card, fg_color="transparent")
            setas.pack(side="left", padx=(10, 6), pady=8)
            cima = botao_seta(setas, "▲", lambda c=chave: mover(c, -1))
            cima.pack(pady=(0, 2))
            baixo = botao_seta(setas, "▼", lambda c=chave: mover(c, 1))
            baixo.pack()

            ctk.CTkLabel(card, text="", image=icone_tema(chave), width=22).pack(side="left", padx=(4, 8))
            textos = ctk.CTkFrame(card, fg_color="transparent")
            textos.pack(side="left", fill="x", expand=True)
            nome = ctk.CTkLabel(textos, text=rotulos[chave], font=(FONTE_PADRAO, 13, "bold"), anchor="w", height=20)
            nome.pack(fill="x")
            dica = ctk.CTkLabel(textos, text="", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE,
                                anchor="w", height=16)
            dica.pack(fill="x")

            selo = ctk.CTkSegmentedButton(
                card, values=list(ROTULO_SELO.values()), height=28, font=(FONTE_PADRAO, 11),
                selected_color=COR_PRIMARIA, selected_hover_color=COR_PRIMARIA_HOVER,
                command=lambda r, c=chave: trocar_selo(c, r)
            )
            selo.set(ROTULO_SELO[estado["selos"].get(chave, {}).get("tipo", "")])
            selo.pack(side="right", padx=(6, 12))

            var = ctk.BooleanVar(value=chave not in estado["ocultos"])
            sw = ctk.CTkSwitch(card, text="", variable=var, width=44, progress_color=COR_PRIMARIA,
                               command=lambda c=chave, v=var: trocar_visivel(c, v))
            sw.pack(side="right", padx=(6, 0))
            if chave in menu_config.FIXAS:
                sw.configure(state="disabled")

            linhas[chave] = {"card": card, "nome": nome, "dica": dica, "cima": cima, "baixo": baixo,
                             "var": var, "selo": selo}
        redesenhar()

        rodape = ctk.CTkFrame(win, fg_color="transparent")
        rodape.pack(fill="x", padx=22, pady=(10, 18))

        def restaurar():
            p = menu_config.padrao([s[0] for s in self._secoes_menu])
            # Mantém a data de um selo "novo" que já estava contando.
            for c, s in p["selos"].items():
                antigo = estado["selos"].get(c)
                if antigo and antigo["tipo"] == s["tipo"]:
                    s["desde"] = antigo["desde"]
            estado["ordem"] = p["ordem"]
            estado["ocultos"] = set()
            estado["selos"] = p["selos"]
            for c, ln in linhas.items():
                ln["var"].set(True)
                ln["selo"].set(ROTULO_SELO[estado["selos"].get(c, {}).get("tipo", "")])
            redesenhar()

        def salvar():
            novo = {
                "ordem": list(estado["ordem"]),
                "ocultos": [c for c in estado["ordem"] if c in estado["ocultos"]],
                "selos": estado["selos"],
                "conhecidas": [s[0] for s in self._secoes_menu],
            }
            novo, _ = menu_config.normalizar(novo, novo["conhecidas"])
            self.menu_cfg = novo
            menu_config.salvar(novo)
            self._aplicar_menu()
            fechar()

        def fechar():
            self._janela_menu = None
            win.grab_release()
            win.destroy()

        win.protocol("WM_DELETE_WINDOW", fechar)
        ctk.CTkButton(rodape, text="Restaurar padrão", height=36, corner_radius=9, font=(FONTE_PADRAO, 12),
                      fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      command=restaurar).pack(side="left")
        ctk.CTkButton(rodape, text="Salvar", width=110, height=36, corner_radius=9,
                      font=(FONTE_PADRAO, 13, "bold"), fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER,
                      text_color="#ffffff", command=salvar).pack(side="right")
        ctk.CTkButton(rodape, text="Cancelar", width=100, height=36, corner_radius=9, font=(FONTE_PADRAO, 12),
                      fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      command=fechar).pack(side="right", padx=(0, 8))

    def _icone_janela(self, win):
        try:
            win.iconbitmap("icone.ico")
        except Exception:
            pass
