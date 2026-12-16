"""Aba 2: Fichas de EPI"""
import os
import re
import shutil
import calendar
import threading
from datetime import datetime, timedelta

import customtkinter as ctk
from tkinter import filedialog, messagebox
from tkcalendar import DateEntry
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Cm
import pandas as pd

from core.excel import ManipuladorExcel
from core.sst_logic import CalculosSST
from core.modelos_vigencia import modelo_vigente
from core.docx_handler import ManipuladorDocx
from core.gerador_ponto import GeradorFolhaPonto
from core.conversor_pdf import SessaoWord
from core.ficha_epi_nova import criar_ficha_epi_nova, FUNCOES_PADRAO, NOME_MODELO_BASE
from core import alocacao
from ui.tema import *  # noqa: F401,F403 (cores, fontes e helpers)
from ui.tema import _normalizar_texto_busca  # noqa: F401


class AbaEPIMixin:
    # =========================================================================
    # ABA 2: FICHAS DE EPI (Pool de Widgets + Prévia Rápida Estável)
    # =========================================================================
    def _setup_aba_epi(self):
        lbl = ctk.CTkLabel(
            self.tab_epi,
            text="Gerador de Fichas de EPI em Lote",
            font=(FONTE_PADRAO, 17, "bold"),
            text_color=COR_TEXTO_PRINCIPAL
        )
        lbl.pack(pady=(8, 4))

        frame_filtros = ctk.CTkFrame(
            self.tab_epi,
            fg_color=COR_CARD_INTERNO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        frame_filtros.pack(fill="x", padx=16, pady=4)

        meses_lista = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
        hoje = datetime.now()
        anos_lista = [str(y) for y in range(hoje.year - 1, hoje.year + 3)]

        self.combo_mes_epi = ctk.CTkComboBox(
            frame_filtros,
            values=meses_lista,
            width=125,
            corner_radius=8,
            border_color=COR_BORDA,
            fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL,
            dropdown_fg_color=COR_CARD,
            dropdown_text_color=COR_TEXTO_PRINCIPAL,
            dropdown_hover_color=COR_SECUNDARIA,
            button_color=COR_PRIMARIA,
            button_hover_color=COR_PRIMARIA_HOVER,
            font=(FONTE_PADRAO, 12)
        )
        self.combo_mes_epi.set(meses_lista[hoje.month - 1])
        self.combo_mes_epi.pack(side="left", padx=(12, 6), pady=8)

        self.combo_ano_epi = ctk.CTkComboBox(
            frame_filtros,
            values=anos_lista,
            width=90,
            corner_radius=8,
            border_color=COR_BORDA,
            fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL,
            dropdown_fg_color=COR_CARD,
            dropdown_text_color=COR_TEXTO_PRINCIPAL,
            dropdown_hover_color=COR_SECUNDARIA,
            button_color=COR_PRIMARIA,
            button_hover_color=COR_PRIMARIA_HOVER,
            font=(FONTE_PADRAO, 12)
        )
        self.combo_ano_epi.set(str(hoje.year))
        self.combo_ano_epi.pack(side="left", padx=6, pady=8)

        frame_cal = ctk.CTkFrame(frame_filtros, width=136, height=30, fg_color="transparent")
        frame_cal.pack_propagate(False)
        frame_cal.pack(side="left", padx=8, pady=8)
        self.data_epi = DateEntry(frame_cal, width=14, borderwidth=1, date_pattern='dd/mm/yyyy')
        self.data_epi.pack(fill="both", expand=True)
        self._aplicar_estilo_calendario(ctk.get_appearance_mode())

        self.lbl_contagem_epi = ctk.CTkLabel(
            frame_filtros,
            text="Selecionados: 0",
            font=(FONTE_PADRAO, 12, "bold"),
            text_color=COR_DESTAQUE
        )
        self.lbl_contagem_epi.pack(side="left", padx=12)

        btn_importar_modelo = ctk.CTkButton(
            frame_filtros,
            text="📤 Adicionar Fichas de EPI",
            fg_color=COR_PRIMARIA,
            hover_color=COR_PRIMARIA_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._importar_modelos_epi
        )
        btn_importar_modelo.pack(side="right", padx=(6, 12), pady=8)

        btn_novo_func_epi = ctk.CTkButton(
            frame_filtros,
            text="➕ Novo Funcionário",
            fg_color=COR_SUCESSO,
            hover_color=COR_SUCESSO_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._abrir_novo_funcionario_epi
        )
        btn_novo_func_epi.pack(side="right", padx=6, pady=8)

        frame_acoes_lista = ctk.CTkFrame(self.tab_epi, fg_color="transparent")
        frame_acoes_lista.pack(fill="x", padx=16, pady=(6, 4))

        ctk.CTkButton(
            frame_acoes_lista,
            text="✅ Marcar Todos",
            width=130,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._marcar_todos_epi
        ).pack(side="left", padx=(0, 5))

        ctk.CTkButton(
            frame_acoes_lista,
            text="❌ Desmarcar Todos",
            width=145,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._desmarcar_todos_epi
        ).pack(side="left", padx=5)

        # A lista mostra só as fichas marcadas; o interruptor mostra todas para procurar rolando.
        self.var_epi_mostrar_todas = ctk.BooleanVar(value=False)
        ctk.CTkSwitch(
            frame_acoes_lista,
            text="Mostrar todas",
            variable=self.var_epi_mostrar_todas,
            progress_color=COR_PRIMARIA,
            text_color=COR_TEXTO_PRINCIPAL,
            font=(FONTE_PADRAO, 12),
            command=self._alternar_mostrar_todas_epi
        ).pack(side="left", padx=(8, 0))

        self.entry_busca_epi = ctk.CTkEntry(
            frame_acoes_lista,
            height=32,
            corner_radius=8,
            border_color=COR_BORDA,
            fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL,
            placeholder_text_color=COR_TEXTO_SUAVE,
            font=(FONTE_PADRAO, 12),
            placeholder_text="🔍 Pesquisar colaborador (clique na prévia abaixo ou Enter para marcar)..."
        )
        self.entry_busca_epi.pack(side="left", fill="x", expand=True, padx=(10, 0))
        self.entry_busca_epi.bind("<KeyRelease>", self._agendar_filtro_epi)
        self.entry_busca_epi.bind("<Return>", self._selecionar_primeiro_preview_epi)

        self.frame_preview_epi = ctk.CTkFrame(
            self.tab_epi,
            height=38,
            fg_color=COR_CARD_INTERNO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=8
        )
        self.frame_preview_epi.pack_propagate(False)
        self.frame_preview_epi.pack(fill="x", padx=16, pady=(2, 4))

        # Empresas/obras salvas à esquerda (marcam as fichas de quem está nelas) + lista de fichas
        frame_listas_epi = ctk.CTkFrame(self.tab_epi, fg_color="transparent")
        frame_listas_epi.pack(fill="both", expand=True, padx=16, pady=4)
        self._setup_painel_empresas_epi(frame_listas_epi)

        self.scroll_epi = ctk.CTkScrollableFrame(
            frame_listas_epi,
            height=240,
            fg_color=COR_FUNDO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        self.scroll_epi.pack(side="left", fill="both", expand=True)

        self.lbl_vazio_epi = ctk.CTkLabel(
            self.scroll_epi,
            text="",
            text_color=COR_TEXTO_SUAVE,
            font=(FONTE_PADRAO, 12)
        )

        self._atualizar_lista_fichas_epi()

        btn_gerar_epi = ctk.CTkButton(
            self.tab_epi,
            text="GERAR FICHAS EM PDF",
            fg_color=COR_SUCESSO,
            hover_color=COR_SUCESSO_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 14, "bold"),
            corner_radius=8,
            height=42,
            command=self._gerar_epis
        )
        btn_gerar_epi.pack(fill="x", padx=16, pady=(6, 12))

    def _atualizar_contagem_epi(self):
        qtd = sum(1 for item in self.itens_epi if item["var"].get())
        if hasattr(self, "lbl_contagem_epi") and self.lbl_contagem_epi:
            self.lbl_contagem_epi.configure(text=f"Selecionados: {qtd}")

    def _atualizar_lista_fichas_epi(self):
        os.makedirs("modelos", exist_ok=True)
        self.arquivos_epi_disponiveis = sorted([
            f for f in os.listdir("modelos")
            if f.lower().endswith('.docx') and not f.startswith('~') and 'modelo' not in f.lower()
            # fora a Relação de Funcionários (mesmo com o acento estragado, ex.: "Rela├º├úo ... FJSP")
            and (f.upper().startswith('FICHA EPI') or ('fjsp' not in f.lower() and not ('rela' in f.lower() and 'func' in f.lower())))
        ])

        estados_previos = {item["arquivo"]: item["var"].get() for item in self.itens_epi}

        # Reaproveita os checkboxes já criados (criar widgets é a parte lenta).
        if not hasattr(self, "_pool_chk_epi"):
            self._pool_chk_epi = []
        for item in self.itens_epi:
            item["widget"].pack_forget()
        self.itens_epi.clear()

        for i, arquivo in enumerate(self.arquivos_epi_disponiveis):
            nome_exibicao = arquivo.replace('.docx', '')
            var = ctk.BooleanVar(value=estados_previos.get(arquivo, False))
            if i < len(self._pool_chk_epi):
                chk = self._pool_chk_epi[i]
                chk.configure(text=nome_exibicao, variable=var)
            else:
                chk = ctk.CTkCheckBox(
                    self.scroll_epi,
                    text=nome_exibicao,
                    variable=var,
                    fg_color=COR_PRIMARIA,
                    hover_color=COR_PRIMARIA_HOVER,
                    border_color=COR_BORDA,
                    text_color=COR_TEXTO_PRINCIPAL,
                    corner_radius=6,
                    font=(FONTE_PADRAO, 12),
                    command=self._ao_clicar_ficha_epi
                )
                self._pool_chk_epi.append(chk)
            chk.pack(anchor="w", pady=4, padx=10)
            self.itens_epi.append({
                "arquivo": arquivo,
                "nome_exibicao": nome_exibicao,
                "nome_norm": _normalizar_texto_busca(nome_exibicao),
                "var": var,
                "widget": chk,
                "visivel": True
            })

        self._filtrar_lista_epi()
        self._atualizar_contagem_epi()
        if hasattr(self, "scroll_epi_pessoas"):
            self._epi_render_pessoas()
        if hasattr(self, "_definir_badge_menu"):
            n = len(self.itens_epi)
            self._definir_badge_menu("epi", str(n) if n else "")

    def _ao_clicar_ficha_epi(self):
        self._atualizar_contagem_epi()
        if not self.var_epi_mostrar_todas.get():
            # desmarcada some da lista (com um respiro para ver o clique)
            if self._after_busca_epi is not None:
                self.after_cancel(self._after_busca_epi)
            self._after_busca_epi = self.after(350, self._filtrar_lista_epi)

    def _alternar_mostrar_todas_epi(self):
        self._filtrar_lista_epi()

    def _agendar_filtro_epi(self, event=None):
        if event and event.keysym == "Return":
            return
        if self._after_busca_epi is not None:
            self.after_cancel(self._after_busca_epi)
        self._after_busca_epi = self.after(110, self._filtrar_lista_epi)

    def _toggle_item_preview_epi(self, item: dict):
        item["var"].set(not item["var"].get())
        if hasattr(self, 'entry_busca_epi') and self.entry_busca_epi:
            self.entry_busca_epi.delete(0, 'end')
            self.entry_busca_epi.focus_set()
        self._filtrar_lista_epi()
        self._atualizar_contagem_epi()

    def _selecionar_primeiro_preview_epi(self, event=None):
        if self._after_busca_epi is not None:
            self.after_cancel(self._after_busca_epi)
            self._after_busca_epi = None
        termo = _normalizar_texto_busca(self.entry_busca_epi.get()) if hasattr(self, 'entry_busca_epi') else ""
        if not termo:
            return
        for item in self.itens_epi:
            if termo in item["nome_norm"]:
                self._toggle_item_preview_epi(item)
                break

    def _renderizar_preview_epi(self, termo: str, filtrados: list):
        for w in self.frame_preview_epi.winfo_children():
            w.destroy()

        if not termo:
            ctk.CTkLabel(
                self.frame_preview_epi,
                text="💡 Digite o nome acima para ver a prévia clicável ou pressione Enter para marcar.",
                font=(FONTE_PADRAO, 11),
                text_color=COR_TEXTO_SUAVE
            ).pack(side="left", padx=12)
            return

        if not filtrados:
            ctk.CTkLabel(
                self.frame_preview_epi,
                text="Ninguém com esse nome.",
                font=(FONTE_PADRAO, 11, "bold"),
                text_color=COR_ALERTA_TEXTO
            ).pack(side="left", padx=12)
            digitado = self.entry_busca_epi.get().strip()
            ctk.CTkButton(
                self.frame_preview_epi,
                text=f"➕ Criar ficha para \"{digitado[:30]}\"",
                height=26,
                corner_radius=6,
                fg_color=COR_SUCESSO,
                hover_color=COR_SUCESSO_HOVER,
                text_color="#ffffff",
                font=(FONTE_PADRAO, 11, "bold"),
                command=lambda n=digitado: self._abrir_novo_funcionario_epi(nome_inicial=n)
            ).pack(side="left", padx=4, pady=5)
            return

        ctk.CTkLabel(
            self.frame_preview_epi,
            text="Prévia:",
            font=(FONTE_PADRAO, 11, "bold"),
            text_color=COR_DESTAQUE
        ).pack(side="left", padx=(10, 6))

        for item in filtrados[:5]:
            marcado = item["var"].get()
            nome_curto = item["nome_exibicao"].replace("FICHA EPI ", "").strip()
            if len(nome_curto) > 26:
                nome_curto = nome_curto[:24] + "..."
            icone = "✅" if marcado else "➕"
            btn_chip = ctk.CTkButton(
                self.frame_preview_epi,
                text=f"{icone} {nome_curto}",
                height=26,
                corner_radius=6,
                fg_color=COR_ABA_ATIVA if marcado else COR_SECUNDARIA,
                hover_color=COR_SECUNDARIA_HOVER,
                text_color=COR_VERDE_TEXTO if marcado else COR_TEXTO_SECUNDARIA,
                font=(FONTE_PADRAO, 11, "bold"),
                command=lambda it=item: self._toggle_item_preview_epi(it)
            )
            btn_chip.pack(side="left", padx=4, pady=5)

    def _filtrar_lista_epi(self):
        self._after_busca_epi = None
        termo = _normalizar_texto_busca(self.entry_busca_epi.get()) if hasattr(self, 'entry_busca_epi') and self.entry_busca_epi else ""

        if not self.itens_epi:
            self._renderizar_preview_epi("", [])
            self.lbl_vazio_epi.configure(text="Nenhuma ficha encontrada na pasta 'modelos'. Clique em 'Adicionar Fichas de EPI'.")
            self.lbl_vazio_epi.pack(pady=14)
            return

        filtrados = []  # batem com a pesquisa (vão para a prévia)
        visiveis = []   # aparecem na lista: só as marcadas, ou todas com "Mostrar todas"
        mudou_visibilidade = False
        mostrar_todas = bool(getattr(self, "var_epi_mostrar_todas", None) and self.var_epi_mostrar_todas.get())

        for item in self.itens_epi:
            bate = (not termo) or (termo in item["nome_norm"])
            if bate:
                filtrados.append(item)
            deve_mostrar = (bate if mostrar_todas else item["var"].get())
            if deve_mostrar:
                visiveis.append(item)
            if item["visivel"] != deve_mostrar:
                mudou_visibilidade = True
                item["visivel"] = deve_mostrar

        if mudou_visibilidade:
            for item in self.itens_epi:
                item["widget"].pack_forget()
            for item in visiveis:
                item["widget"].pack(anchor="w", pady=4, padx=10)

        if not visiveis:
            if mostrar_todas:
                texto = "Nenhum colaborador encontrado para essa pesquisa."
            else:
                texto = ("Nenhuma ficha marcada.\nPesquise o nome acima e clique na prévia, "
                         "ou marque uma empresa ao lado.")
            self.lbl_vazio_epi.configure(text=texto, justify="center")
            self.lbl_vazio_epi.pack(pady=14)
        else:
            self.lbl_vazio_epi.pack_forget()

        self._renderizar_preview_epi(termo, filtrados)

    def _marcar_todos_epi(self):
        termo = _normalizar_texto_busca(self.entry_busca_epi.get()) if hasattr(self, 'entry_busca_epi') and self.entry_busca_epi else ""
        for item in self.itens_epi:
            if not termo or termo in item["nome_norm"]:
                item["var"].set(True)
        self._filtrar_lista_epi()
        self._atualizar_contagem_epi()

    def _desmarcar_todos_epi(self):
        termo = _normalizar_texto_busca(self.entry_busca_epi.get()) if hasattr(self, 'entry_busca_epi') and self.entry_busca_epi else ""
        for item in self.itens_epi:
            if not termo or termo in item["nome_norm"]:
                item["var"].set(False)
        self._filtrar_lista_epi()
        self._atualizar_contagem_epi()

    def _importar_modelos_epi(self):
        arquivos = filedialog.askopenfilenames(
            title="Selecione o(s) modelo(s) de Ficha de EPI (.docx)",
            filetypes=[("Documentos Word", "*.docx")]
        )
        if not arquivos:
            return

        sucesso_count = 0
        for arquivo_path in arquivos:
            try:
                nome_arquivo = os.path.basename(arquivo_path)
                destino = os.path.join("modelos", nome_arquivo)
                shutil.copy(arquivo_path, destino)
                sucesso_count += 1
            except Exception as e:
                print(f"Erro ao copiar {arquivo_path}: {e}")

        if sucesso_count > 0:
            self._atualizar_lista_fichas_epi()
            messagebox.showinfo("Sucesso", f"{sucesso_count} arquivo(s) de Ficha de EPI adicionado(s) com sucesso!")

    # ------------------------------------------------------------------
    # Novo funcionário: cria a ficha a partir da ficha base
    # ------------------------------------------------------------------
    def _caminho_ficha_base_epi(self):
        base = os.path.join("modelos", NOME_MODELO_BASE)
        if os.path.exists(base):
            return base
        # Sem a ficha base, usa qualquer ficha existente (o layout é o mesmo)
        for arquivo in self.arquivos_epi_disponiveis:
            return os.path.join("modelos", arquivo)
        return None

    def _abrir_novo_funcionario_epi(self, nome_inicial: str = ""):
        if getattr(self, "_janela_novo_epi", None) is not None and self._janela_novo_epi.winfo_exists():
            self._janela_novo_epi.lift()
            self._janela_novo_epi.focus_force()
            return

        janela = ctk.CTkToplevel(self)
        self._janela_novo_epi = janela
        janela.title("Nova Ficha de EPI")
        try:
            x = self.winfo_rootx() + (self.winfo_width() - 440) // 2
            y = self.winfo_rooty() + (self.winfo_height() - 330) // 3
            janela.geometry(f"440x330+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            janela.geometry("440x330")
        janela.resizable(False, False)
        janela.configure(fg_color=COR_FUNDO)
        janela.transient(self)
        janela.after(150, janela.grab_set)

        card = ctk.CTkFrame(janela, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=12)
        card.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(
            card, text="➕ Novo funcionário", font=(FONTE_PADRAO, 16, "bold"), text_color=COR_TEXTO_PRINCIPAL
        ).pack(anchor="w", padx=18, pady=(14, 0))
        ctk.CTkLabel(
            card, text="A ficha é criada a partir do modelo e já entra na lista de EPI.",
            font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE
        ).pack(anchor="w", padx=18, pady=(0, 10))

        ctk.CTkLabel(card, text="Nome completo", font=(FONTE_PADRAO, 12, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(anchor="w", padx=18, pady=(6, 2))
        entry_nome = ctk.CTkEntry(
            card, height=32, corner_radius=8, border_color=COR_BORDA, fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL, font=(FONTE_PADRAO, 12), placeholder_text="Ex.: JOÃO DA SILVA",
            placeholder_text_color=COR_TEXTO_SUAVE
        )
        entry_nome.pack(fill="x", padx=18)
        if nome_inicial:
            entry_nome.insert(0, nome_inicial.upper())

        linha = ctk.CTkFrame(card, fg_color="transparent")
        linha.pack(fill="x", padx=18, pady=(8, 0))
        col_data = ctk.CTkFrame(linha, fg_color="transparent")
        col_data.pack(side="left")
        col_funcao = ctk.CTkFrame(linha, fg_color="transparent")
        col_funcao.pack(side="left", fill="x", expand=True, padx=(12, 0))

        ctk.CTkLabel(col_data, text="Data de admissão", font=(FONTE_PADRAO, 12, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(anchor="w", pady=(0, 2))
        frame_cal = ctk.CTkFrame(col_data, width=130, height=30, fg_color="transparent")
        frame_cal.pack_propagate(False)
        frame_cal.pack(anchor="w")
        data_adm = DateEntry(frame_cal, width=13, borderwidth=1, date_pattern='dd/mm/yyyy')
        data_adm.pack(fill="both", expand=True)

        ctk.CTkLabel(col_funcao, text="Função", font=(FONTE_PADRAO, 12, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(anchor="w", pady=(0, 2))
        combo_funcao = ctk.CTkComboBox(
            col_funcao, values=FUNCOES_PADRAO, height=30, corner_radius=8, border_color=COR_BORDA,
            fg_color=COR_INPUT, text_color=COR_TEXTO_PRINCIPAL, dropdown_fg_color=COR_CARD,
            dropdown_text_color=COR_TEXTO_PRINCIPAL, dropdown_hover_color=COR_SECUNDARIA,
            button_color=COR_PRIMARIA, button_hover_color=COR_PRIMARIA_HOVER, font=(FONTE_PADRAO, 12)
        )
        combo_funcao.set(FUNCOES_PADRAO[0])
        combo_funcao.pack(fill="x")

        lbl_erro = ctk.CTkLabel(card, text="", font=(FONTE_PADRAO, 11, "bold"), text_color=COR_ERRO_TEXTO)
        lbl_erro.pack(anchor="w", padx=18, pady=(8, 0))

        def fechar():
            try:
                janela.grab_release()
            except Exception:
                pass
            janela.destroy()
            self._janela_novo_epi = None

        def salvar(event=None):
            nome = entry_nome.get().strip()
            funcao = combo_funcao.get().strip()
            if not nome:
                lbl_erro.configure(text="Digite o nome do funcionário.")
                entry_nome.focus_set()
                return
            base = self._caminho_ficha_base_epi()
            if not base:
                lbl_erro.configure(text="Nenhuma ficha base na pasta 'modelos'.")
                return
            try:
                try:
                    destino = criar_ficha_epi_nova(nome, data_adm.get(), funcao, base, "modelos")
                except FileExistsError:
                    if not messagebox.askyesno(
                        "Ficha já existe",
                        f"Já existe uma ficha para {nome.upper()}.\nDeseja substituir?",
                        parent=janela
                    ):
                        return
                    destino = criar_ficha_epi_nova(nome, data_adm.get(), funcao, base, "modelos", sobrescrever=True)
            except Exception as e:
                lbl_erro.configure(text=f"Erro: {e}")
                return

            arquivo = os.path.basename(destino)
            fechar()
            self._atualizar_lista_fichas_epi()
            for item in self.itens_epi:
                if item["arquivo"] == arquivo:
                    item["var"].set(True)
            if getattr(self, "entry_busca_epi", None) and self.entry_busca_epi.get():
                self.entry_busca_epi.delete(0, "end")
            self._filtrar_lista_epi()
            self._atualizar_contagem_epi()
            messagebox.showinfo(
                "Ficha criada",
                f"Ficha de EPI criada para {nome.upper()} ({funcao.upper()}).\n"
                f"Ela já está na lista e foi marcada para a próxima geração."
            )

        botoes = ctk.CTkFrame(card, fg_color="transparent")
        botoes.pack(fill="x", side="bottom", padx=18, pady=(4, 16))
        ctk.CTkButton(
            botoes, text="Cancelar", width=110, fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA, font=(FONTE_PADRAO, 12, "bold"), corner_radius=8,
            command=fechar
        ).pack(side="right")
        ctk.CTkButton(
            botoes, text="Criar ficha", width=130, fg_color=COR_SUCESSO, hover_color=COR_SUCESSO_HOVER,
            text_color="#ffffff", font=(FONTE_PADRAO, 12, "bold"), corner_radius=8, command=salvar
        ).pack(side="right", padx=(0, 8))

        janela.protocol("WM_DELETE_WINDOW", fechar)
        entry_nome.bind("<Return>", salvar)
        janela.after(200, entry_nome.focus_set)

    def _gerar_epis(self):
        selecionados = [item["arquivo"] for item in self.itens_epi if item["var"].get()]
        if not selecionados:
            messagebox.showwarning("Aviso", "Selecione ao menos um funcionário na lista.")
            return

        mes_ref = f"{self.combo_mes_epi.get()} de {self.combo_ano_epi.get()}"
        data_entrega = self.data_epi.get()
        pasta_saida = self.pasta_saida

        def tarefa(progresso):
            sucessos, sem_pdf, erros = 0, 0, []
            total = len(selecionados)
            with SessaoWord() as word:
                for i, arq in enumerate(selecionados, start=1):
                    nome_func = arq.replace('.docx', '').strip()
                    # Os modelos se chamam "FICHA EPI NOME -.docx": limpa para não repetir no arquivo final
                    nome_limpo = re.sub(r"^FICHA\s+EPI\s+", "", nome_func, flags=re.IGNORECASE).rstrip(" -").strip()
                    progresso(i - 1, total, nome_limpo)
                    caminho_mod = os.path.join("modelos", arq)
                    if not os.path.exists(caminho_mod):
                        erros.append(f"{nome_func}: modelo não encontrado")
                        continue
                    try:
                        doc = DocxTemplate(modelo_vigente(caminho_mod, data_entrega or mes_ref))  # modelo conforme a data de entrega
                        doc.render({
                            "NOME": nome_func.title(),
                            "NOME_MAIUSCULO": nome_func.upper(),
                            "MES": mes_ref,
                            "MES_REF": mes_ref,
                            "DATA": data_entrega,
                            "DATA_ENTREGA": data_entrega,
                            "DATA_GERACAO": datetime.now().strftime("%d/%m/%Y %H:%M")
                        })
                        nome_final = f"FICHA EPI {nome_limpo.upper()} - ({mes_ref.replace(' ', '_')})"
                        caminho_docx = os.path.join(pasta_saida, f"{nome_final}.docx")
                        caminho_pdf = os.path.join(pasta_saida, f"{nome_final}.pdf")
                        doc.save(caminho_docx)
                        if word.converter(caminho_docx, caminho_pdf):
                            try:
                                os.remove(caminho_docx)
                            except OSError:
                                pass
                        else:
                            sem_pdf += 1
                        sucessos += 1
                    except Exception as e:
                        erros.append(f"{nome_func}: {e}")
                progresso(total, total, "Concluído")

            texto = f"{sucessos} ficha(s) de EPI gerada(s) na pasta:\n{pasta_saida}"
            if sem_pdf:
                texto += f"\n\n{sem_pdf} ficou(aram) em .docx porque o Word não converteu para PDF."
            if erros:
                texto += "\n\nErros:\n" + "\n".join(f"• {e}" for e in erros[:10])
            return ("aviso" if erros or sem_pdf else "info", texto, f"Fichas EPI {mes_ref}: {sucessos} arquivo(s)")

        self.executar_em_segundo_plano("Gerando fichas de EPI", tarefa, usa_word=True)
