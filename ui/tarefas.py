"""Execução de tarefas demoradas em segundo plano + barra de progresso.

Tudo que gera documentos passa por `executar_em_segundo_plano`, assim a
janela nunca congela. Mensagens e atualizações de tela sempre voltam para a
thread principal via `after()` (o tkinter não é seguro entre threads).
"""
import threading
import logging
import traceback
from datetime import datetime

import customtkinter as ctk
from tkinter import messagebox

from ui.tema import *  # noqa: F401,F403


class _Progresso:
    """Callback seguro entre threads: progresso(atual, total, texto='')."""

    def __init__(self, app):
        self._app = app

    def __call__(self, atual, total, texto=""):
        self._app.after(0, lambda: self._app._tarefa_atualizar(atual, total, texto))


def _com_init():
    try:
        import pythoncom  # pywin32
        pythoncom.CoInitialize()
        return pythoncom.CoUninitialize
    except Exception:
        pass
    try:
        import comtypes
        comtypes.CoInitialize()
        return comtypes.CoUninitialize
    except Exception:
        return lambda: None


class TarefasMixin:
    def _init_tarefas(self):
        self._tarefa_ativa = None
        self.atividades = []  # [(hora, texto)] mostradas no Início

    def _criar_barra_tarefa(self, parent):
        self.card_tarefa = ctk.CTkFrame(
            parent, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=12
        )
        linha = ctk.CTkFrame(self.card_tarefa, fg_color="transparent")
        linha.pack(fill="x", padx=16, pady=(10, 4))
        self.lbl_tarefa_titulo = ctk.CTkLabel(
            linha, text="", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL
        )
        self.lbl_tarefa_titulo.pack(side="left")
        self.lbl_tarefa_contagem = ctk.CTkLabel(
            linha, text="", font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_SUAVE
        )
        self.lbl_tarefa_contagem.pack(side="right")
        self.barra_tarefa = ctk.CTkProgressBar(
            self.card_tarefa, height=6, corner_radius=3, progress_color=COR_PRIMARIA
        )
        self.barra_tarefa.pack(fill="x", padx=16, pady=(0, 4))
        self.lbl_tarefa_texto = ctk.CTkLabel(
            self.card_tarefa, text="Roda em segundo plano, a tela continua livre.",
            font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w"
        )
        self.lbl_tarefa_texto.pack(fill="x", padx=16, pady=(0, 8))
        return self.card_tarefa

    # ------------------------------------------------------------------ API
    def executar_em_segundo_plano(self, titulo, funcao, ao_concluir=None, usa_word=False):
        """Roda `funcao(progresso)` numa thread.

        `funcao` devolve o texto de sucesso (ou None). Se lançar exceção, o
        erro aparece numa caixa de mensagem e vai para o log.
        `ao_concluir(resultado)` roda na thread principal depois do sucesso.
        """
        if self._tarefa_ativa:
            messagebox.showinfo(
                "Aguarde", f"Ainda estou terminando: {self._tarefa_ativa}.\nTente de novo em instantes."
            )
            return False

        self._tarefa_ativa = titulo
        self.lbl_tarefa_titulo.configure(text=f"{titulo}…")
        self.lbl_tarefa_contagem.configure(text="")
        self.lbl_tarefa_texto.configure(text="Roda em segundo plano, a tela continua livre.")
        self.barra_tarefa.configure(mode="indeterminate")
        self.barra_tarefa.start()
        self.card_tarefa.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        progresso = _Progresso(self)

        def alvo():
            liberar = _com_init() if usa_word else (lambda: None)
            try:
                resultado = funcao(progresso)
                self.after(0, lambda: self._tarefa_fim(titulo, resultado, None, ao_concluir))
            except Exception as e:
                logging.error(f"Falha em '{titulo}':\n{traceback.format_exc()}")
                msg = str(e) or e.__class__.__name__
                self.after(0, lambda: self._tarefa_fim(titulo, None, msg, None))
            finally:
                try:
                    liberar()
                except Exception:
                    pass

        threading.Thread(target=alvo, daemon=True).start()
        return True

    def registrar_atividade(self, texto):
        self.atividades.insert(0, (datetime.now().strftime("%H:%M"), texto))
        del self.atividades[8:]
        if hasattr(self, "_atualizar_inicio"):
            self._atualizar_inicio()

    # --------------------------------------------------------------- interno
    def _tarefa_atualizar(self, atual, total, texto):
        if not self._tarefa_ativa:
            return
        if total:
            if str(self.barra_tarefa.cget("mode")) != "determinate":
                self.barra_tarefa.stop()
                self.barra_tarefa.configure(mode="determinate")
            self.barra_tarefa.set(min(atual / total, 1))
            self.lbl_tarefa_contagem.configure(text=f"{atual} / {total}")
        if texto:
            self.lbl_tarefa_texto.configure(text=texto)

    def _tarefa_fim(self, titulo, resultado, erro, ao_concluir):
        self._tarefa_ativa = None
        self.barra_tarefa.stop()
        self.card_tarefa.grid_forget()
        if erro:
            messagebox.showerror("Erro", f"{titulo} falhou:\n{erro}")
            return
        if isinstance(resultado, tuple):  # (nivel, texto, atividade)
            nivel, texto, atividade = resultado
        else:
            nivel, texto, atividade = "info", resultado, titulo
        if atividade:
            self.registrar_atividade(atividade)
        if ao_concluir:
            ao_concluir(resultado)
        if texto:
            {"info": messagebox.showinfo, "aviso": messagebox.showwarning,
             "erro": messagebox.showerror}.get(nivel, messagebox.showinfo)(
                {"info": "Sucesso", "aviso": "Concluído com avisos", "erro": "Erro"}.get(nivel, "Sucesso"), texto
            )
