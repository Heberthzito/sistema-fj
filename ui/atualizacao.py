"""Botão "Verificar atualizações" no rodapé do menu lateral."""
import threading

import customtkinter as ctk
from tkinter import messagebox

from ui.tema import *  # noqa: F401,F403
from core import atualizador
from core.versao import VERSAO


class AtualizacaoMixin:
    def _criar_area_atualizacao(self, parent):
        self._info_atualizacao = None
        self._atualizando = False
        self.btn_atualizar = ctk.CTkButton(
            parent, text="Verificar atualizações", anchor="w", height=30, corner_radius=8,
            font=(FONTE_PADRAO, 12), fg_color="transparent", hover_color=COR_MENU_HOVER,
            text_color=COR_MENU_TEXTO_ATIVO, command=self._clique_atualizar
        )
        self.btn_atualizar.pack(fill="x", pady=(0, 2))
        self.lbl_versao = ctk.CTkLabel(
            parent, text=f"Versão {VERSAO}", font=(FONTE_PADRAO, 10),
            text_color=COR_MENU_TEXTO, anchor="w", height=14
        )
        self.lbl_versao.pack(fill="x", padx=4, pady=(0, 10))
        # Verificação silenciosa alguns segundos depois de abrir.
        if atualizador.configurado() and atualizador.rodando_como_exe():
            self.after(4000, lambda: self._verificar_em_segundo_plano(silencioso=True))

    # ------------------------------------------------------------------
    def _verificar_em_segundo_plano(self, silencioso: bool):
        if self._atualizando:
            return
        if not silencioso:
            self.btn_atualizar.configure(text="Verificando...", state="disabled")

        def trabalho():
            try:
                info, erro = atualizador.verificar(), None
            except Exception as e:  # noqa: BLE001
                info, erro = None, str(e)
            self.after(0, lambda: self._resultado_verificacao(info, erro, silencioso))

        threading.Thread(target=trabalho, daemon=True).start()

    def _resultado_verificacao(self, info, erro, silencioso):
        self._info_atualizacao = info
        if info:
            self.btn_atualizar.configure(
                text=f"Atualizar para {info['versao']}", state="normal",
                fg_color=COR_SUCESSO, hover_color=COR_SUCESSO_HOVER, text_color="#ffffff"
            )
            if not silencioso:
                self._perguntar_atualizar(info)
            return
        self.btn_atualizar.configure(text="Verificar atualizações", state="normal")
        if silencioso:
            return
        if erro:
            messagebox.showwarning("Atualizações", f"Não foi possível verificar agora.\n\n{erro}")
        else:
            messagebox.showinfo("Atualizações", f"Você já está na versão mais nova ({VERSAO}).")

    def _clique_atualizar(self):
        if self._info_atualizacao:
            self._perguntar_atualizar(self._info_atualizacao)
        else:
            self._verificar_em_segundo_plano(silencioso=False)

    def _perguntar_atualizar(self, info):
        notas = info["notas"] or "Melhorias e correções."
        if len(notas) > 900:
            notas = notas[:900] + "..."
        if not atualizador.rodando_como_exe():
            messagebox.showinfo(
                "Atualizações",
                f"Existe a versão {info['versao']}.\n\nA atualização automática só funciona no "
                "programa instalado (.exe). Rodando pelo Python, atualize os arquivos do código."
            )
            return
        if not messagebox.askyesno(
            "Nova versão disponível",
            f"Versão atual: {VERSAO}\nVersão nova: {info['versao']}\n\nO que mudou:\n{notas}\n\n"
            "Atualizar agora? O programa fecha e abre de novo sozinho.\n"
            "Seus modelos, listas e planilhas não são alterados."
        ):
            return
        self._baixar_atualizacao(info)

    def _baixar_atualizacao(self, info):
        self._atualizando = True
        self.btn_atualizar.configure(text="Baixando... 0%", state="disabled")

        def progresso(feito, total):
            if total:
                pct = int(feito * 100 / total)
                self.after(0, lambda: self.btn_atualizar.configure(text=f"Baixando... {pct}%"))

        def trabalho():
            try:
                caminho, erro = atualizador.baixar(info, progresso), None
            except Exception as e:  # noqa: BLE001
                caminho, erro = None, str(e)
            self.after(0, lambda: self._download_concluido(caminho, erro))

        threading.Thread(target=trabalho, daemon=True).start()

    def _download_concluido(self, caminho, erro):
        self._atualizando = False
        if erro:
            self.btn_atualizar.configure(text="Tentar atualizar de novo", state="normal")
            messagebox.showerror("Atualização", erro)
            return
        tarefa = getattr(self, "_tarefa_ativa", None)
        if tarefa:
            messagebox.showinfo(
                "Atualização",
                "A versão nova já foi baixada. Espere terminar o que está sendo gerado "
                "e clique no botão de novo para reiniciar."
            )
            self.btn_atualizar.configure(text="Reiniciar e atualizar", state="normal",
                                         command=lambda: self._reiniciar_atualizado(caminho))
            return
        self._reiniciar_atualizado(caminho)

    def _reiniciar_atualizado(self, caminho):
        try:
            atualizador.aplicar_e_reiniciar(caminho)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Atualização", str(e))
            return
        self.destroy()
