"""Depto Pessoal > Marcar por PDF.

Sobe a lista de alocados do mês (PDF) e os holerites (PDF): o programa monta
uma marcação por obra/empresa, mostra tudo para conferir (quem foi ligado por
nome parecido fica em amarelo) e salva como listas. As listas aparecem em
"Gerar em Lote" (DP) e na Ficha de EPI.
"""
import os
import threading

import customtkinter as ctk
from tkinter import filedialog, messagebox

from core import alocacao
from core.listas_empresas import normalizar_nome
from ui.tema import *  # noqa: F401,F403

SEM_OBRA = "SEM OBRA (tem holerite, não está na lista)"


class AbaAlocacaoMixin:
    # ------------------------------------------------------------------ tela
    def _setup_subaba_alocacao(self, parent):
        self.aloc_pdf_nome = ""
        self.aloc_linhas = []
        self.aloc_obras = {}          # obra -> [func]
        self.aloc_vars_salvar = {}    # obra -> BooleanVar
        self.aloc_obra_atual = None
        self._aloc_lendo = False
        self.aloc_salvas = True  # nada montado ainda

        # 1. PDFs
        card = ctk.CTkFrame(parent, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=10)
        card.pack(fill="x", padx=10, pady=(10, 6))
        ctk.CTkLabel(card, text="1. PDFs do mês", font=(FONTE_PADRAO, 14, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(anchor="w", padx=14, pady=(10, 2))

        def linha_pdf(texto, comando):
            linha = ctk.CTkFrame(card, fg_color="transparent")
            linha.pack(fill="x", padx=14, pady=3)
            ctk.CTkButton(linha, text=texto, width=250, height=30, fg_color=COR_SECUNDARIA,
                          hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                          font=(FONTE_PADRAO, 12, "bold"), corner_radius=8, command=comando).pack(side="left")
            lbl = ctk.CTkLabel(linha, text="", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w")
            lbl.pack(side="left", padx=10)
            return lbl

        self.lbl_aloc_lista = linha_pdf("📄 Abrir lista de alocados (PDF)", self._aloc_abrir_lista)
        self.lbl_aloc_hol = linha_pdf("📄 Abrir holerites do mês (PDF)", self._aloc_abrir_holerites)

        linha_btn = ctk.CTkFrame(card, fg_color="transparent")
        linha_btn.pack(fill="x", padx=14, pady=(6, 10))
        ctk.CTkButton(linha_btn, text="⚙ Montar marcações por obra", height=34, width=250,
                      fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER, text_color="#ffffff",
                      font=(FONTE_PADRAO, 12, "bold"), corner_radius=8,
                      command=self._aloc_montar).pack(side="left")
        ctk.CTkLabel(linha_btn, text="Salva sozinho em Gerar em Lote e na Ficha de EPI. Nomes parecidos "
                                     "ficam em amarelo para conferir.",
                     font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE).pack(side="left", padx=10)

        # 2. Conferência: obras à esquerda, pessoas à direita
        card2 = ctk.CTkFrame(parent, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=10)
        card2.pack(fill="both", expand=True, padx=10, pady=(0, 6))
        ctk.CTkLabel(card2, text="2. Conferir", font=(FONTE_PADRAO, 14, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(anchor="w", padx=14, pady=(10, 2))
        corpo = ctk.CTkFrame(card2, fg_color="transparent")
        corpo.pack(fill="both", expand=True, padx=14, pady=(0, 6))

        self.scroll_aloc_obras = ctk.CTkScrollableFrame(corpo, width=290, fg_color=COR_FUNDO, border_width=1,
                                                        border_color=COR_BORDA, corner_radius=8)
        self.scroll_aloc_obras.pack(side="left", fill="y", padx=(0, 8))

        direita = ctk.CTkFrame(corpo, fg_color="transparent")
        direita.pack(side="left", fill="both", expand=True)
        topo = ctk.CTkFrame(direita, fg_color="transparent")
        topo.pack(fill="x")
        self.entry_aloc_nome_obra = ctk.CTkEntry(
            topo, height=30, corner_radius=8, border_color=COR_BORDA, fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL, font=(FONTE_PADRAO, 12, "bold"),
            placeholder_text="Nome da obra / empresa", placeholder_text_color=COR_TEXTO_SUAVE)
        self.entry_aloc_nome_obra.pack(side="left", fill="x", expand=True)
        self.entry_aloc_nome_obra.bind("<Return>", lambda e: self._aloc_renomear_obra())
        ctk.CTkButton(topo, text="Renomear", width=90, height=30, fg_color=COR_SECUNDARIA,
                      hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      font=(FONTE_PADRAO, 11, "bold"), corner_radius=8,
                      command=self._aloc_renomear_obra).pack(side="left", padx=(6, 0))

        self.scroll_aloc_pessoas = ctk.CTkScrollableFrame(direita, fg_color=COR_FUNDO, border_width=1,
                                                          border_color=COR_BORDA, corner_radius=8)
        self.scroll_aloc_pessoas.pack(fill="both", expand=True, pady=6)

        add = ctk.CTkFrame(direita, fg_color="transparent")
        add.pack(fill="x")
        self.entry_aloc_add = ctk.CTkEntry(
            add, height=30, corner_radius=8, border_color=COR_BORDA, fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL, font=(FONTE_PADRAO, 12), placeholder_text_color=COR_TEXTO_SUAVE,
            placeholder_text="Adicionar alguém nesta obra (digite o nome e Enter)")
        self.entry_aloc_add.pack(side="left", fill="x", expand=True)
        self.entry_aloc_add.bind("<Return>", lambda e: self._aloc_adicionar_pessoa())
        ctk.CTkButton(add, text="➕ Adicionar", width=110, height=30, fg_color=COR_SECUNDARIA,
                      hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      font=(FONTE_PADRAO, 11, "bold"), corner_radius=8,
                      command=self._aloc_adicionar_pessoa).pack(side="left", padx=(6, 0))

        # 3. Salvar
        rodape = ctk.CTkFrame(parent, fg_color="transparent")
        rodape.pack(fill="x", padx=10, pady=(0, 10))
        self.lbl_aloc_resumo = ctk.CTkLabel(rodape, text="", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE,
                                            anchor="w", justify="left", wraplength=520)
        self.lbl_aloc_resumo.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(rodape, text="💾 Salvar marcações (DP e Ficha de EPI)", height=38, width=300,
                      fg_color=COR_SUCESSO, hover_color=COR_SUCESSO_HOVER, text_color="#ffffff",
                      font=(FONTE_PADRAO, 13, "bold"), corner_radius=8,
                      command=self._aloc_salvar).pack(side="right")

        self._aloc_atualizar_status()
        self._aloc_render_obras()

    # --------------------------------------------------------------- status
    def _aloc_atualizar_status(self):
        if not hasattr(self, "lbl_aloc_lista"):
            return
        if self._aloc_lendo:
            self.lbl_aloc_lista.configure(text="Lendo...", text_color=COR_TEXTO_SUAVE)
        elif self.aloc_linhas:
            self.lbl_aloc_lista.configure(text=f"✅ {self.aloc_pdf_nome}", text_color=COR_VERDE_TEXTO)
        else:
            self.lbl_aloc_lista.configure(text="Nenhum PDF aberto.", text_color=COR_ALERTA_TEXTO)

        if getattr(self, "_hol_lendo", False):
            txt, cor = "Lendo os holerites...", COR_TEXTO_SUAVE
        elif getattr(self, "hol_registros", None):
            txt = f"✅ {getattr(self, 'hol_pdf_nome', '')}: {len(self.hol_registros)} holerite(s)"
            cor = COR_VERDE_TEXTO
        else:
            txt, cor = "Nenhum PDF aberto (sem ele os nomes ficam como estão escritos na lista).", COR_ALERTA_TEXTO
        self.lbl_aloc_hol.configure(text=txt, text_color=cor)

    def _aloc_abrir_lista(self):
        if self._aloc_lendo:
            return
        caminho = filedialog.askopenfilename(title="Selecione o PDF da lista de alocados",
                                             filetypes=[("PDF", "*.pdf")])
        if not caminho:
            return
        try:
            with open(caminho, "rb") as f:
                dados = f.read()
        except OSError as e:
            messagebox.showerror("Erro", f"Não foi possível abrir o PDF:\n{e}")
            return
        self._aloc_lendo = True
        self._aloc_atualizar_status()

        def tarefa():
            try:
                linhas = alocacao.ler_linhas_pdf(dados)
                erro = None
            except Exception as e:  # PDF corrompido, protegido etc.
                linhas, erro = [], str(e)
            self.after(0, lambda: self._aloc_lista_lida(os.path.basename(caminho), linhas, erro))

        threading.Thread(target=tarefa, daemon=True).start()

    def _aloc_lista_lida(self, nome, linhas, erro):
        self._aloc_lendo = False
        if erro or not linhas:
            self._aloc_atualizar_status()
            messagebox.showerror("Erro", f"Não consegui ler o texto desse PDF.\n{erro or 'O PDF parece ser uma imagem.'}")
            return
        self.aloc_pdf_nome, self.aloc_linhas = nome, linhas
        self._aloc_atualizar_status()
        if getattr(self, "hol_registros", None) and not getattr(self, "_hol_lendo", False):
            self._aloc_montar()

    def _aloc_abrir_holerites(self):
        if getattr(self, "_hol_lendo", False):
            messagebox.showinfo("Aguarde", "Ainda estou lendo o PDF de holerites.")
            return
        self._hol_escolher_pdf()  # mesma leitura da seção Holerites (avisa aqui quando terminar)
        self._aloc_atualizar_status()

    def _aloc_holerites_lidos(self):
        """Chamado pela seção Holerites quando termina de ler um PDF."""
        self._aloc_atualizar_status()
        if self.aloc_linhas and not self.aloc_obras:
            self._aloc_montar()

    # ---------------------------------------------------------------- montar
    def _aloc_montar(self):
        if not self.aloc_linhas:
            messagebox.showwarning("Aviso", "Abra primeiro o PDF da lista de alocados.")
            return
        if getattr(self, "_hol_lendo", False):
            messagebox.showinfo("Aguarde", "Ainda estou lendo o PDF de holerites. Tente de novo em instantes.")
            return
        if self.aloc_obras and not messagebox.askyesno(
                "Montar de novo", "Montar as marcações de novo a partir dos PDFs?\nAs mudanças feitas aqui se perdem."):
            return
        res = alocacao.montar_alocacao(self.aloc_linhas, list(getattr(self, "hol_registros", []) or []))
        self.aloc_obras = {obra: list(funcs) for obra, funcs in res["obras"].items() if funcs}
        if res["sem_obra"]:
            self.aloc_obras[SEM_OBRA] = list(res["sem_obra"])
        self.aloc_vars_salvar = {obra: ctk.BooleanVar(value=obra != SEM_OBRA) for obra in self.aloc_obras}
        self.aloc_obra_atual = next(iter(self.aloc_obras), None)
        self.aloc_salvas = False
        self._aloc_render_obras()
        if not self.aloc_obras:
            messagebox.showwarning("Aviso", "Não achei nenhuma obra nem funcionário nesse PDF.")

    # ------------------------------------------------------------ renderizar
    @staticmethod
    def _aloc_conferir(func) -> bool:
        return func.get("_sem_holerite") or func.get("_nota", 1) < alocacao.LIMITE_EXATO

    def _aloc_render_obras(self):
        for w in self.scroll_aloc_obras.winfo_children():
            w.destroy()
        if not self.aloc_obras:
            ctk.CTkLabel(self.scroll_aloc_obras, text="Abra os dois PDFs e clique em\n'Montar marcações por obra'.",
                         font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_SUAVE, justify="center").pack(pady=20)
        for obra, funcs in self.aloc_obras.items():
            atual = obra == self.aloc_obra_atual
            linha = ctk.CTkFrame(self.scroll_aloc_obras, fg_color=COR_ABA_ATIVA if atual else "transparent",
                                 corner_radius=8)
            linha.pack(fill="x", padx=2, pady=2)
            var = self.aloc_vars_salvar.setdefault(obra, ctk.BooleanVar(value=obra != SEM_OBRA))
            ctk.CTkCheckBox(linha, text="", width=24, variable=var, fg_color=COR_PRIMARIA,
                            hover_color=COR_PRIMARIA_HOVER, border_color=COR_BORDA, corner_radius=6,
                            command=self._aloc_marcou_obra).pack(side="left", padx=(6, 0))
            conferir = sum(1 for f in funcs if self._aloc_conferir(f))
            texto = f"{obra}\n{len(funcs)} pessoa(s)" + (f"  ·  ⚠ {conferir} p/ conferir" if conferir else "")
            rotulo = ctk.CTkLabel(linha, text=texto, anchor="w", justify="left", wraplength=220, cursor="hand2",
                                  font=(FONTE_PADRAO, 11, "bold" if atual else "normal"),
                                  text_color=COR_ALERTA_TEXTO if obra == SEM_OBRA else COR_TEXTO_PRINCIPAL)
            rotulo.pack(side="left", fill="x", expand=True, padx=6, pady=4)
            for w in (linha, rotulo):
                w.bind("<Button-1>", lambda e, o=obra: self._aloc_selecionar_obra(o))
        self._aloc_render_pessoas()
        self._aloc_atualizar_resumo()
        if self.aloc_obras and not getattr(self, "aloc_salvas", True):
            self._aloc_salvar(automatico=True)

    def _aloc_marcou_obra(self):
        self.aloc_salvas = False
        self._aloc_salvar(automatico=True)
        self._aloc_atualizar_resumo()

    def _aloc_selecionar_obra(self, obra):
        self.aloc_obra_atual = obra
        self._aloc_render_obras()

    def _aloc_render_pessoas(self):
        for w in self.scroll_aloc_pessoas.winfo_children():
            w.destroy()
        self.entry_aloc_nome_obra.delete(0, "end")
        obra = self.aloc_obra_atual
        if obra is None or obra not in self.aloc_obras:
            return
        self.entry_aloc_nome_obra.insert(0, obra)
        destinos = [o for o in self.aloc_obras if o != obra]
        for idx, func in enumerate(self.aloc_obras[obra]):
            linha = ctk.CTkFrame(self.scroll_aloc_pessoas, fg_color=COR_CARD, corner_radius=8)
            linha.pack(fill="x", padx=4, pady=2)
            if func.get("_sem_holerite"):
                icone, cor, extra = "❓", COR_ERRO_TEXTO, "sem holerite: confira o nome ou exclua"
            elif self._aloc_conferir(func):
                icone, cor, extra = "⚠", COR_ALERTA_TEXTO, f"na lista estava: {func.get('_escrito', '').title()}"
            else:
                icone, cor, extra = "✅", COR_VERDE_TEXTO, ""
            detalhes = " · ".join(x for x in (func.get("cargo", "").title(), extra, func.get("_obs", "")) if x)
            textos = ctk.CTkFrame(linha, fg_color="transparent")
            ctk.CTkLabel(textos, text=f"{icone}  {func['nome']}", font=(FONTE_PADRAO, 12, "bold"),
                         text_color=cor, anchor="w").pack(fill="x")
            if detalhes:
                ctk.CTkLabel(textos, text=detalhes, font=(FONTE_PADRAO, 10), text_color=COR_TEXTO_SUAVE,
                             anchor="w", justify="left", wraplength=380).pack(fill="x")
            ctk.CTkButton(linha, text="✕", width=30, height=26, fg_color=COR_SECUNDARIA,
                          hover_color=COR_SECUNDARIA_HOVER, text_color=COR_ERRO_TEXTO, corner_radius=6,
                          command=lambda i=idx: self._aloc_remover(i)).pack(side="right", padx=(2, 6))
            if destinos:
                menu = ctk.CTkOptionMenu(linha, values=destinos, width=110, height=26, corner_radius=6,
                                         fg_color=COR_SECUNDARIA, button_color=COR_SECUNDARIA,
                                         button_hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                                         dropdown_fg_color=COR_CARD, dropdown_text_color=COR_TEXTO_PRINCIPAL,
                                         font=(FONTE_PADRAO, 10), dynamic_resizing=False,
                                         command=lambda destino, i=idx: self._aloc_mover(i, destino))
                menu.set("Mover para…")
                menu.pack(side="right", padx=2)
            textos.pack(side="left", fill="x", expand=True, padx=8, pady=3)

    def _aloc_atualizar_resumo(self):
        marcadas = [o for o, v in self.aloc_vars_salvar.items() if v.get() and o in self.aloc_obras]
        pessoas = sum(len(self.aloc_obras[o]) for o in marcadas)
        conferir = sum(1 for o in marcadas for f in self.aloc_obras[o] if self._aloc_conferir(f))
        txt = f"{len(marcadas)} obra(s), {pessoas} pessoa(s)."
        txt += " ✅ Salvas: já estão em Gerar em Lote e na Ficha de EPI." if getattr(self, "aloc_salvas", False) \
            else " Ainda não salvas."
        if conferir:
            txt += f"  ⚠ {conferir} nome(s) para conferir."
        self.lbl_aloc_resumo.configure(text=txt if self.aloc_obras else "")

    # ---------------------------------------------------------------- edição
    def _aloc_remover(self, idx):
        self.aloc_salvas = False
        del self.aloc_obras[self.aloc_obra_atual][idx]
        self._aloc_render_obras()

    def _aloc_mover(self, idx, destino):
        self.aloc_salvas = False
        if destino not in self.aloc_obras:
            return
        func = self.aloc_obras[self.aloc_obra_atual].pop(idx)
        self.aloc_obras[destino].append(func)
        self.aloc_obras[destino].sort(key=lambda f: f["nome"])
        self._aloc_render_obras()

    def _aloc_renomear_obra(self):
        self.aloc_salvas = False
        antigo = self.aloc_obra_atual
        novo = " ".join(self.entry_aloc_nome_obra.get().split()).upper()
        if not antigo or not novo or novo == antigo:
            return
        if novo in self.aloc_obras:
            # mesmo nome de outra obra: junta as duas
            self.aloc_obras[novo] += self.aloc_obras.pop(antigo)
        else:
            self.aloc_obras = {(novo if o == antigo else o): f for o, f in self.aloc_obras.items()}
        var = self.aloc_vars_salvar.pop(antigo, None)
        if var is not None and novo not in self.aloc_vars_salvar:
            if antigo == SEM_OBRA:
                var.set(True)
            self.aloc_vars_salvar[novo] = var
        self.aloc_obra_atual = novo
        self._aloc_render_obras()

    def _aloc_adicionar_pessoa(self):
        self.aloc_salvas = False
        nome = " ".join(self.entry_aloc_add.get().split())
        obra = self.aloc_obra_atual
        if not nome:
            return
        if obra is None:
            obra = "NOVA OBRA"
            self.aloc_obras[obra] = []
            self.aloc_obra_atual = obra
        # Já está em outra obra? Move para esta.
        for o, funcs in self.aloc_obras.items():
            for i, f in enumerate(funcs):
                if alocacao.nomes_batem(f["nome"], nome) or alocacao.nomes_batem(f.get("_escrito", ""), nome):
                    if o == obra:
                        messagebox.showinfo("Já está", f"{f['nome']} já está nesta obra.")
                        return
                    if messagebox.askyesno("Mover", f"{f['nome']} está em '{o}'.\nMover para '{obra}'?"):
                        self.entry_aloc_add.delete(0, "end")
                        self.aloc_obra_atual = o
                        self._aloc_mover(i, obra)
                        self.aloc_obra_atual = obra
                        self._aloc_render_obras()
                    return
        # Procura nos holerites (aceita nome parecido).
        registros = {normalizar_nome(r.get("Nome", "")): r for r in getattr(self, "hol_registros", []) or []}
        achado, nota = alocacao.mais_parecido(nome, list(registros))
        if achado:
            func = alocacao._novo_func(registros[achado], nome, max(nota, alocacao.LIMITE_EXATO))
        else:
            func = alocacao._novo_func(None, nome, 1.0)
            func["_sem_holerite"] = False  # foi você que digitou: não precisa de aviso
        self.aloc_obras[obra].append(func)
        self.aloc_obras[obra].sort(key=lambda f: f["nome"])
        self.entry_aloc_add.delete(0, "end")
        self._aloc_render_obras()

    # ---------------------------------------------------------------- salvar
    def _aloc_salvar(self, automatico: bool = False):
        """Grava as obras marcadas como listas (Gerar em Lote e Ficha de EPI).

        automatico=True: chamado sozinho depois de montar/editar, sem perguntas nem avisos.
        """
        marcadas = [o for o, v in self.aloc_vars_salvar.items() if v.get() and self.aloc_obras.get(o)]
        if automatico:
            marcadas = [o for o in marcadas if o != SEM_OBRA]
            if not marcadas:
                return
        elif not marcadas:
            messagebox.showwarning("Aviso", "Monte as marcações e deixe ao menos uma obra marcada.")
            return
        if not automatico and SEM_OBRA in marcadas:
            messagebox.showwarning("Aviso", f"Renomeie '{SEM_OBRA}' com o nome da obra antes de salvar, "
                                            "ou desmarque ela.")
            return
        listas = self._obter_listas_empresas()
        existentes = {normalizar_nome(n) for n in listas.nomes()}
        substituir = [o for o in marcadas if normalizar_nome(o) in existentes]
        conferir = sum(1 for o in marcadas for f in self.aloc_obras[o] if self._aloc_conferir(f))
        msg = f"Salvar {len(marcadas)} obra(s) como listas?\nElas aparecem em 'Gerar em Lote' e na Ficha de EPI."
        if substituir:
            msg += f"\n\nVão ser atualizadas (já existiam): {', '.join(substituir)}"
        if conferir:
            msg += f"\n\n⚠ Ainda há {conferir} nome(s) em amarelo/vermelho para conferir."
        if not automatico and not messagebox.askyesno("Salvar marcações", msg):
            return
        try:
            for obra in marcadas:
                listas.salvar(obra, self.aloc_obras[obra])
        except Exception as e:
            messagebox.showerror("Erro", f"Não consegui salvar as marcações:\n{e}")
            self.aloc_salvas = True  # não insiste a cada clique; o aviso já apareceu
            return
        self.aloc_salvas = True
        if hasattr(self, "_renderizar_listas_lote"):
            self._renderizar_listas_lote()
            for obra in marcadas:
                for nome, var in self.vars_listas_lote.items():
                    if normalizar_nome(nome) == normalizar_nome(obra):
                        var.set(True)
            self._atualizar_info_lote()
        if hasattr(self, "_epi_render_empresas"):
            self._epi_render_empresas()
        if hasattr(self, "lbl_aloc_resumo"):
            self._aloc_atualizar_resumo()
        if automatico:
            return
        self.registrar_atividade(f"Marcações por obra salvas: {len(marcadas)} obra(s)")
        messagebox.showinfo("Pronto", f"{len(marcadas)} lista(s) salva(s).\n"
                                      "Já estão marcadas em 'Gerar em Lote' e aparecem na Ficha de EPI.")
