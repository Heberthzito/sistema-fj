"""Aba 3: Departamento Pessoal"""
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
from core.docx_handler import ManipuladorDocx
from core.modelos_vigencia import modelo_vigente
from core.gerador_ponto import GeradorFolhaPonto
from core.listas_empresas import nome_arquivo, caminho_sem_sobrescrever
from ui.tema import *  # noqa: F401,F403 (cores, fontes e helpers)
from ui.tema import _normalizar_texto_busca  # noqa: F401


class AbaDPMixin:
    # =========================================================================
    # ABA 3: DEPARTAMENTO PESSOAL (Pool de Widgets + Prévia Rápida Estável)
    # =========================================================================
    def _setup_aba_dp(self):
        lbl = ctk.CTkLabel(
            self.tab_dp,
            text="Painel de Automação DP",
            font=(FONTE_PADRAO, 17, "bold"),
            text_color=COR_TEXTO_PRINCIPAL
        )  # o título agora fica no cabeçalho da janela

        self.sub_tabview_dp = ctk.CTkTabview(
            self.tab_dp,
            width=880,
            height=620,
            fg_color=COR_CARD_INTERNO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10,
            segmented_button_fg_color=COR_FUNDO,
            segmented_button_selected_color=COR_ABA_ATIVA,
            segmented_button_selected_hover_color=COR_ABA_ATIVA_HOVER,
            segmented_button_unselected_color=COR_SECUNDARIA,
            segmented_button_unselected_hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_ABA_TEXTO,
            command=self._ao_mudar_subaba_dp
        )
        self.sub_tabview_dp.pack(fill="both", expand=True, padx=10, pady=(2, 8))

        self.sub_ponto = self.sub_tabview_dp.add("Folha de Ponto")
        self.sub_vrvt = self.sub_tabview_dp.add("Declaração VR/VT")
        self.sub_relacao = self.sub_tabview_dp.add("Relação Alocados")
        self.sub_alocacao = self.sub_tabview_dp.add("📥 Marcar por PDF")
        self.sub_lote = self.sub_tabview_dp.add("⚡ Gerar em Lote")

        # Comprovante Pix e Recibo ficam numa seção própria do menu ("Pix & Recibos").
        self.sub_tabview_rec = ctk.CTkTabview(
            self.tab_recibos,
            width=880,
            height=620,
            fg_color=COR_CARD_INTERNO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10,
            segmented_button_fg_color=COR_FUNDO,
            segmented_button_selected_color=COR_ABA_ATIVA,
            segmented_button_selected_hover_color=COR_ABA_ATIVA_HOVER,
            segmented_button_unselected_color=COR_SECUNDARIA,
            segmented_button_unselected_hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_ABA_TEXTO,
        )
        self.sub_tabview_rec.pack(fill="both", expand=True, padx=10, pady=(2, 8))
        self.sub_pix = self.sub_tabview_rec.add("Comprovante Pix")
        self.sub_recibo = self.sub_tabview_rec.add("Recibo Pgto")

        # --- DP 1: Ponto ---
        frame_dp_topo = ctk.CTkFrame(
            self.sub_ponto,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        frame_dp_topo.pack(fill="x", padx=10, pady=(10, 6))

        ctk.CTkButton(
            frame_dp_topo,
            text="📂 Importar Funcionários",
            font=(FONTE_PADRAO, 12, "bold"),
            fg_color=COR_PRIMARIA,
            hover_color=COR_PRIMARIA_HOVER,
            text_color="#ffffff",
            corner_radius=8,
            command=self._carregar_planilha_dp
        ).pack(side="left", padx=10, pady=8)

        self.lbl_excel_dp = ctk.CTkLabel(
            frame_dp_topo,
            text="Nenhum arquivo importado",
            text_color=COR_TEXTO_SUAVE,
            font=(FONTE_PADRAO, 11)
        )
        self.lbl_excel_dp.pack(side="left", padx=8)

        self.lbl_contagem_dp = ctk.CTkLabel(
            frame_dp_topo,
            text="Selecionados: 0",
            font=(FONTE_PADRAO, 12, "bold"),
            text_color=COR_DESTAQUE
        )
        self.lbl_contagem_dp.pack(side="right", padx=14)

        frame_busca_dp = ctk.CTkFrame(self.sub_ponto, fg_color="transparent")
        frame_busca_dp.pack(fill="x", padx=10, pady=(0, 4))

        self.entry_busca_dp = ctk.CTkEntry(
            frame_busca_dp,
            height=32,
            corner_radius=8,
            border_color=COR_BORDA,
            fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL,
            placeholder_text_color=COR_TEXTO_SUAVE,
            font=(FONTE_PADRAO, 12),
            placeholder_text="🔍 Pesquisar colaborador (clique na prévia abaixo ou Enter para marcar)..."
        )
        self.entry_busca_dp.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.entry_busca_dp.bind("<KeyRelease>", self._agendar_filtro_dp)
        self.entry_busca_dp.bind("<Return>", self._selecionar_primeiro_preview_dp)

        ctk.CTkButton(
            frame_busca_dp,
            text="✅ Todos",
            width=90,
            height=32,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._marcar_todos_dp
        ).pack(side="left", padx=3)

        ctk.CTkButton(
            frame_busca_dp,
            text="❌ Limpar",
            width=90,
            height=32,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._desmarcar_todos_dp
        ).pack(side="left", padx=(3, 0))

        self.frame_preview_dp = ctk.CTkFrame(
            self.sub_ponto,
            height=38,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=8
        )
        self.frame_preview_dp.pack_propagate(False)
        self.frame_preview_dp.pack(fill="x", padx=10, pady=(2, 4))

        self.scroll_dp = ctk.CTkScrollableFrame(
            self.sub_ponto,
            height=190,
            fg_color=COR_FUNDO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        self.scroll_dp.pack(fill="both", expand=True, padx=10, pady=4)

        self.lbl_vazio_dp = ctk.CTkLabel(
            self.scroll_dp,
            text="",
            text_color=COR_TEXTO_SUAVE,
            font=(FONTE_PADRAO, 12)
        )
        self._renderizar_preview_dp("", [])

        frame_rodape_ponto = ctk.CTkFrame(
            self.sub_ponto,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        frame_rodape_ponto.pack(fill="x", padx=10, pady=(6, 8))

        frame_mes_ponto = ctk.CTkFrame(frame_rodape_ponto, fg_color="transparent")
        frame_mes_ponto.pack(pady=8)
        ctk.CTkLabel(frame_mes_ponto, text="Mês Ref:", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=6)

        self.combo_mes_dp = ctk.CTkComboBox(
            frame_mes_ponto,
            values=[f"{i:02d}" for i in range(1, 13)],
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
            command=self._atualizar_periodo_vrvt
        )
        self.combo_mes_dp.set(f"{datetime.now().month:02d}")
        self.combo_mes_dp.pack(side="left", padx=6)

        ctk.CTkLabel(frame_mes_ponto, text="Ano:", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=(10, 6))
        ano_atual = datetime.now().year
        self.combo_ano_dp = ctk.CTkComboBox(
            frame_mes_ponto,
            values=[str(a) for a in range(ano_atual - 2, ano_atual + 2)],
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
            command=self._atualizar_periodo_vrvt
        )
        self.combo_ano_dp.set(str(ano_atual))
        self.combo_ano_dp.pack(side="left", padx=6)

        ctk.CTkButton(
            frame_mes_ponto,
            text="Gerar Folhas de Ponto Unificadas",
            fg_color=COR_SUCESSO,
            hover_color=COR_SUCESSO_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 13, "bold"),
            corner_radius=8,
            height=38,
            width=270,
            command=self._gerar_ponto
        ).pack(side="left", padx=(16, 6))

        # --- DP 2: VR/VT ---
        frame_vr = ctk.CTkFrame(
            self.sub_vrvt,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=12
        )
        frame_vr.pack(pady=50, padx=40, fill="x")
        ctk.CTkLabel(
            frame_vr,
            text="Período de Referência (VR / VT):",
            font=(FONTE_PADRAO, 15, "bold"),
            text_color=COR_DESTAQUE
        ).pack(pady=(24, 8))
        self.ent_vr_per = ctk.CTkEntry(
            frame_vr,
            width=360,
            height=36,
            corner_radius=8,
            border_color=COR_BORDA,
            fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL,
            font=(FONTE_PADRAO, 13),
            justify="center"
        )
        self.ent_vr_per.pack(pady=8)
        ctk.CTkButton(
            frame_vr,
            text="Gerar Declarações (VR e VT)",
            fg_color=COR_SUCESSO,
            hover_color=COR_SUCESSO_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 14, "bold"),
            corner_radius=8,
            height=44,
            width=300,
            command=self._gerar_vrvt
        ).pack(pady=(12, 26))

        self._atualizar_periodo_vrvt()

        # --- DP 3: Comprovante Pix ---
        scroll_pix = ctk.CTkScrollableFrame(
            self.sub_pix,
            height=380,
            fg_color=COR_FUNDO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        scroll_pix.pack(fill="both", expand=True, padx=12, pady=(10, 6))
        self.campos_pix_ents = {}
        for label_text, chave in [("Data:", "data"), ("Horas:", "hora"), ("Nome:", "nome"), ("CPF:", "cpf"), ("Valor:", "valor"), ("Banco:", "banco"), ("Chave PIX:", "chave_pix")]:
            f = ctk.CTkFrame(scroll_pix, fg_color="transparent")
            f.pack(fill="x", padx=16, pady=6)
            ctk.CTkLabel(f, text=label_text, width=160, anchor="w", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=8)
            ent = ctk.CTkEntry(
                f,
                width=420,
                height=34,
                corner_radius=8,
                border_color=COR_BORDA,
                fg_color=COR_INPUT,
                text_color=COR_TEXTO_PRINCIPAL,
                font=(FONTE_PADRAO, 12)
            )
            ent.pack(side="left", fill="x", expand=True, padx=6)
            self.campos_pix_ents[chave] = ent
        ctk.CTkButton(
            self.sub_pix,
            text="Gerar Comprovante de Pagamento",
            fg_color=COR_SUCESSO,
            hover_color=COR_SUCESSO_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 14, "bold"),
            corner_radius=8,
            height=42,
            command=self._gerar_pix
        ).pack(fill="x", padx=12, pady=(4, 10))

        # --- DP 4: Recibo ---
        scroll_rec = ctk.CTkScrollableFrame(
            self.sub_recibo,
            height=380,
            fg_color=COR_FUNDO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        scroll_rec.pack(fill="both", expand=True, padx=12, pady=(10, 6))
        self.campos_recibo_ents = {}
        for label_text, chave in [("Nome:", "nome"), ("Função:", "funcao"), ("CBO:", "cbo"), ("Admissão:", "admissao"), ("Período:", "data")]:
            f = ctk.CTkFrame(scroll_rec, fg_color="transparent")
            f.pack(fill="x", padx=16, pady=6)
            ctk.CTkLabel(f, text=label_text, width=160, anchor="w", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=8)
            ent = ctk.CTkEntry(
                f,
                width=420,
                height=34,
                corner_radius=8,
                border_color=COR_BORDA,
                fg_color=COR_INPUT,
                text_color=COR_TEXTO_PRINCIPAL,
                font=(FONTE_PADRAO, 12)
            )
            ent.pack(side="left", fill="x", expand=True, padx=6)
            self.campos_recibo_ents[chave] = ent
        ctk.CTkButton(
            self.sub_recibo,
            text="Gerar Recibo de Pagamento",
            fg_color=COR_SUCESSO,
            hover_color=COR_SUCESSO_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 14, "bold"),
            corner_radius=8,
            height=42,
            command=self._gerar_recibo
        ).pack(fill="x", padx=12, pady=(4, 10))

        # --- DP 5: Relação de Funcionários Alocados (Saída Direta em PDF) ---
        frame_rel_container = ctk.CTkFrame(
            self.sub_relacao,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=12
        )
        frame_rel_container.pack(fill="both", expand=True, padx=14, pady=12)

        ctk.CTkLabel(
            frame_rel_container,
            text="Relação de Funcionários Alocados (PDF)",
            font=(FONTE_PADRAO, 16, "bold"),
            text_color=COR_TEXTO_PRINCIPAL
        ).pack(pady=(16, 4))

        self.lbl_resumo_relacao = ctk.CTkLabel(
            frame_rel_container,
            text="⚠️ Nenhum funcionário selecionado (importe e marque os nomes na aba 'Folha de Ponto').",
            font=(FONTE_PADRAO, 12, "bold"),
            text_color=COR_ALERTA_TEXTO
        )
        self.lbl_resumo_relacao.pack(pady=(0, 14))

        f_mod = ctk.CTkFrame(frame_rel_container, fg_color="transparent")
        f_mod.pack(fill="x", padx=26, pady=7)
        ctk.CTkLabel(f_mod, text="Modelo Word (.docx):", width=185, anchor="w", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left")
        ctk.CTkButton(
            f_mod,
            text="📄 Escolher Modelo",
            width=155,
            height=32,
            fg_color=COR_PRIMARIA,
            hover_color=COR_PRIMARIA_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._selecionar_modelo_relacao
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            f_mod,
            text="✏️ Editar modelo",
            width=130,
            height=32,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._editar_modelo_relacao
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            f_mod,
            text="↺ Padrão",
            width=90,
            height=32,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._usar_modelo_relacao_padrao
        ).pack(side="left", padx=(0, 12))
        texto_mod_inicial = os.path.basename(self.modelo_relacao_path) if self.modelo_relacao_path else "Nenhum modelo selecionado"
        cor_mod_inicial = COR_VERDE_TEXTO if self.modelo_relacao_path else COR_TEXTO_SUAVE
        self.lbl_modelo_relacao = ctk.CTkLabel(f_mod, text=texto_mod_inicial, text_color=cor_mod_inicial, font=(FONTE_PADRAO, 11))
        self.lbl_modelo_relacao.pack(side="left")

        f_emp = ctk.CTkFrame(frame_rel_container, fg_color="transparent")
        f_emp.pack(fill="x", padx=26, pady=7)
        ctk.CTkLabel(f_emp, text="Empresa / Obra Alocada:", width=185, anchor="w", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left")
        self.entry_empresa_relacao = ctk.CTkEntry(
            f_emp,
            placeholder_text="Ex: INCORPORACAO R78 SERRA DOURADA SPE LTDA",
            height=34,
            corner_radius=8,
            border_color=COR_BORDA,
            fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL,
            placeholder_text_color=COR_TEXTO_SUAVE,
            font=(FONTE_PADRAO, 12)
        )
        self.entry_empresa_relacao.pack(side="left", fill="x", expand=True)

        f_data = ctk.CTkFrame(frame_rel_container, fg_color="transparent")
        f_data.pack(fill="x", padx=26, pady=7)
        ctk.CTkLabel(f_data, text="Data do Relatório:", width=185, anchor="w", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left")
        self.entry_data_relacao = ctk.CTkEntry(
            f_data,
            width=165,
            height=34,
            corner_radius=8,
            border_color=COR_BORDA,
            fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL,
            placeholder_text_color=COR_TEXTO_SUAVE,
            font=(FONTE_PADRAO, 12),
            placeholder_text="DD/MM/AAAA"
        )
        self.entry_data_relacao.insert(0, datetime.now().strftime("%d/%m/%Y"))
        self.entry_data_relacao.pack(side="left", padx=(0, 10))
        ctk.CTkButton(
            f_data,
            text="📅 Data de Hoje",
            width=125,
            height=34,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8,
            command=self._definir_data_hoje_relacao
        ).pack(side="left")

        box_info_rel = ctk.CTkFrame(
            frame_rel_container,
            fg_color=COR_CARD_INTERNO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=8
        )
        box_info_rel.pack(fill="x", padx=26, pady=(14, 10))

        ctk.CTkLabel(
            box_info_rel,
            text="• Apenas os colaboradores marcados na lista serão incluídos, numerados automaticamente.\n• Linhas vazias excedentes na tabela do modelo serão removidas sem quebrar o layout da página.\n• O documento já será convertido e salvo diretamente em PDF após você renomear.",
            font=(FONTE_PADRAO, 11),
            text_color=COR_TEXTO_SUAVE,
            justify="left"
        ).pack(pady=10, padx=14, anchor="w")

        ctk.CTkButton(
            frame_rel_container,
            text="📕 GERAR RELAÇÃO EM PDF E RENOMEAR ANTES DE SALVAR",
            fg_color=COR_SUCESSO,
            hover_color=COR_SUCESSO_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 14, "bold"),
            corner_radius=8,
            height=44,
            command=self._gerar_relacao_alocados
        ).pack(fill="x", padx=26, pady=(8, 18))

        # --- DP 6: Gerar em lote por empresa (ui/aba_lote.py) ---
        self._setup_subaba_lote(self.sub_lote)

        # --- DP 7: Marcações por obra a partir dos PDFs do mês (ui/aba_alocacao.py) ---
        self._setup_subaba_alocacao(self.sub_alocacao)

    def _empresa_documento_dp(self, selecionados: list) -> str:
        """Empresa usada no nome do arquivo: a da Relação de Alocados ou, se todos forem da mesma, a da planilha."""
        empresa = self.entry_empresa_relacao.get().strip() if hasattr(self, "entry_empresa_relacao") else ""
        if not empresa:
            empresas = {str(f.get("empresa", "")).strip().upper() for f in selecionados} - {""}
            if len(empresas) == 1:
                empresa = empresas.pop()
        return empresa

    def _obter_funcionarios_dp_selecionados(self) -> list:
        return [item["func"] for item in self.itens_dp if item["var"].get()]

    def _atualizar_contagem_selecionados_dp(self):
        qtd = sum(1 for item in self.itens_dp if item["var"].get())
        if hasattr(self, 'lbl_contagem_dp') and self.lbl_contagem_dp:
            self.lbl_contagem_dp.configure(text=f"Selecionados: {qtd}")
        if hasattr(self, 'lbl_resumo_relacao') and self.lbl_resumo_relacao:
            if qtd > 0:
                self.lbl_resumo_relacao.configure(
                    text=f"🟢 {qtd} colaborador(es) selecionado(s) prontos para gerar o PDF.",
                    text_color=COR_VERDE_TEXTO
                )
            else:
                self.lbl_resumo_relacao.configure(
                    text="⚠️ Nenhum funcionário selecionado (importe e marque os nomes na aba 'Folha de Ponto').",
                    text_color=COR_ALERTA_TEXTO
                )

    def _ao_mudar_subaba_dp(self):
        self._atualizar_contagem_selecionados_dp()
        if hasattr(self, "_atualizar_info_lote"):
            self._atualizar_info_lote()

    def _selecionar_modelo_relacao(self):
        arquivo = filedialog.askopenfilename(
            title="Selecione o modelo Word (.docx) da Relação de Funcionários",
            initialdir="modelos" if os.path.exists("modelos") else ".",
            filetypes=[("Documentos Word", "*.docx")]
        )
        if arquivo:
            self.modelo_relacao_path = os.path.abspath(arquivo)
            self.lbl_modelo_relacao.configure(text=os.path.basename(arquivo), text_color=COR_VERDE_TEXTO)
            try:  # lembra a escolha para as próximas vezes
                with open("modelo_relacao_config.txt", "w", encoding="utf-8") as f:
                    f.write(self.modelo_relacao_path)
            except OSError:
                pass

    def _usar_modelo_relacao_padrao(self):
        try:
            if os.path.exists("modelo_relacao_config.txt"):
                os.remove("modelo_relacao_config.txt")
        except OSError:
            pass
        self.modelo_relacao_path = self._detectar_modelo_relacao_padrao(ignorar_escolhido=True)
        if self.modelo_relacao_path:
            self.lbl_modelo_relacao.configure(text=os.path.basename(self.modelo_relacao_path), text_color=COR_VERDE_TEXTO)
        else:
            self.lbl_modelo_relacao.configure(text="Modelo padrão não encontrado na pasta modelos", text_color=COR_ALERTA_TEXTO)

    def _editar_modelo_relacao(self):
        """Abre o modelo no Word. Depois de salvar no Word, a próxima relação já sai com a mudança."""
        caminho = self.modelo_relacao_path
        if not caminho or not os.path.exists(caminho):
            caminho = self._detectar_modelo_relacao_padrao()
            self.modelo_relacao_path = caminho
        if not caminho or not os.path.exists(caminho):
            messagebox.showwarning("Modelo", "Não achei o modelo. Clique em 'Escolher Modelo'.")
            return
        caminho = modelo_vigente(caminho)  # até 31/12/2026 abre o modelo antigo, que é o que está valendo
        try:
            if os.name == "nt":
                os.startfile(caminho)  # noqa: S606 (abre no programa padrão, o Word)
            else:
                import subprocess
                subprocess.Popen(["xdg-open", caminho])
        except Exception as e:
            messagebox.showerror("Erro", f"Não consegui abrir o modelo:\n{e}")
            return
        messagebox.showinfo(
            "Editar modelo",
            "O modelo abriu no Word.\n\nAltere o que quiser, salve (Ctrl+S) e feche o Word antes de gerar.\n"
            "Mantenha o título 'RELAÇÃO DE FUNCIONARIOS' (a linha de baixo recebe a empresa), "
            "a linha 'Goiânia – GO, ...' (recebe a data) e a tabela de nomes."
        )

    def _definir_data_hoje_relacao(self):
        self.entry_data_relacao.delete(0, 'end')
        self.entry_data_relacao.insert(0, datetime.now().strftime("%d/%m/%Y"))

    def _atualizar_periodo_vrvt(self, escolha=None):
        if hasattr(self, 'ent_vr_per') and self.ent_vr_per and hasattr(self, 'combo_mes_dp') and self.combo_mes_dp:
            try:
                mes = int(self.combo_mes_dp.get())
                ano = self._ano_dp()
                _, ultimo_dia = calendar.monthrange(ano, mes)
                periodo = f"01/{mes:02d}/{ano} a {ultimo_dia:02d}/{mes:02d}/{ano}"
                self.ent_vr_per.delete(0, 'end')
                self.ent_vr_per.insert(0, periodo)
            except Exception:
                pass

    def _ano_dp(self) -> int:
        try:
            return int(self.combo_ano_dp.get())
        except (AttributeError, ValueError):
            return datetime.now().year

    def _carregar_planilha_dp(self):
        caminho = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
        if caminho:
            try:
                funcionarios = ManipuladorExcel.ler_funcionarios_dp(caminho)
            except Exception as e:
                messagebox.showerror("Erro", str(e))
                return
            self.carregar_funcionarios_dp(funcionarios, os.path.basename(caminho))

    def carregar_funcionarios_dp(self, funcionarios: list, origem: str):
        """Preenche a lista do DP (usado pela planilha e pela seção Holerites)."""
        self.funcionarios_dp = funcionarios
        self.lbl_excel_dp.configure(text=origem, text_color=COR_TEXTO_PRINCIPAL)

        # Reaproveita os checkboxes já criados (criar widgets é a parte lenta).
        if not hasattr(self, "_pool_chk_dp"):
            self._pool_chk_dp = []
        for item in self.itens_dp:
            item["widget"].pack_forget()
        self.itens_dp.clear()

        for i, func in enumerate(self.funcionarios_dp):
            nome = func['nome']
            var = ctk.BooleanVar(value=True)
            if i < len(self._pool_chk_dp):
                chk = self._pool_chk_dp[i]
                chk.configure(text=nome, variable=var)
            else:
                chk = ctk.CTkCheckBox(
                    self.scroll_dp,
                    text=nome,
                    variable=var,
                    fg_color=COR_PRIMARIA,
                    hover_color=COR_PRIMARIA_HOVER,
                    border_color=COR_BORDA,
                    text_color=COR_TEXTO_PRINCIPAL,
                    corner_radius=6,
                    font=(FONTE_PADRAO, 12),
                    command=self._atualizar_contagem_selecionados_dp
                )
                self._pool_chk_dp.append(chk)
            chk.pack(anchor="w", pady=4, padx=10)
            self.itens_dp.append({
                "func": func,
                "nome": nome,
                "nome_norm": _normalizar_texto_busca(nome),
                "var": var,
                "widget": chk,
                "visivel": True
            })

        if hasattr(self, 'entry_busca_dp') and self.entry_busca_dp:
            self.entry_busca_dp.delete(0, 'end')
        self._filtrar_lista_dp()
        self._atualizar_contagem_selecionados_dp()
        if hasattr(self, "_atualizar_inicio"):
            self._atualizar_inicio()

    def _agendar_filtro_dp(self, event=None):
        if event and event.keysym == "Return":
            return
        if self._after_busca_dp is not None:
            self.after_cancel(self._after_busca_dp)
        self._after_busca_dp = self.after(110, self._filtrar_lista_dp)

    def _toggle_item_preview_dp(self, item: dict):
        item["var"].set(not item["var"].get())
        if hasattr(self, 'entry_busca_dp') and self.entry_busca_dp:
            self.entry_busca_dp.delete(0, 'end')
            self.entry_busca_dp.focus_set()
        self._filtrar_lista_dp()
        self._atualizar_contagem_selecionados_dp()

    def _selecionar_primeiro_preview_dp(self, event=None):
        if self._after_busca_dp is not None:
            self.after_cancel(self._after_busca_dp)
            self._after_busca_dp = None
        termo = _normalizar_texto_busca(self.entry_busca_dp.get()) if hasattr(self, 'entry_busca_dp') else ""
        if not termo:
            return
        for item in self.itens_dp:
            if termo in item["nome_norm"]:
                self._toggle_item_preview_dp(item)
                break

    def _renderizar_preview_dp(self, termo: str, filtrados: list):
        for w in self.frame_preview_dp.winfo_children():
            w.destroy()

        if not termo:
            ctk.CTkLabel(
                self.frame_preview_dp,
                text="💡 Digite o nome acima para ver a prévia clicável ou pressione Enter para marcar.",
                font=(FONTE_PADRAO, 11),
                text_color=COR_TEXTO_SUAVE
            ).pack(side="left", padx=12)
            return

        if not filtrados:
            ctk.CTkLabel(
                self.frame_preview_dp,
                text="Nenhum colaborador encontrado para essa pesquisa.",
                font=(FONTE_PADRAO, 11, "bold"),
                text_color=COR_ALERTA_TEXTO
            ).pack(side="left", padx=12)
            return

        ctk.CTkLabel(
            self.frame_preview_dp,
            text="Prévia:",
            font=(FONTE_PADRAO, 11, "bold"),
            text_color=COR_DESTAQUE
        ).pack(side="left", padx=(10, 6))

        for item in filtrados[:4]:
            marcado = item["var"].get()
            nome_curto = item["nome"]
            if len(nome_curto) > 26:
                nome_curto = nome_curto[:24] + "..."
            icone = "✅" if marcado else "➕"
            btn_chip = ctk.CTkButton(
                self.frame_preview_dp,
                text=f"{icone} {nome_curto}",
                height=26,
                corner_radius=6,
                fg_color=COR_ABA_ATIVA if marcado else COR_SECUNDARIA,
                hover_color=COR_SECUNDARIA_HOVER,
                text_color=COR_VERDE_TEXTO if marcado else COR_TEXTO_SECUNDARIA,
                font=(FONTE_PADRAO, 11, "bold"),
                command=lambda it=item: self._toggle_item_preview_dp(it)
            )
            btn_chip.pack(side="left", padx=4, pady=5)

    def _filtrar_lista_dp(self):
        self._after_busca_dp = None
        termo = _normalizar_texto_busca(self.entry_busca_dp.get()) if hasattr(self, 'entry_busca_dp') and self.entry_busca_dp else ""

        if not self.itens_dp:
            self._renderizar_preview_dp("", [])
            self.lbl_vazio_dp.pack_forget()
            return

        filtrados = []
        mudou_visibilidade = False

        for item in self.itens_dp:
            deve_mostrar = (not termo) or (termo in item["nome_norm"])
            if deve_mostrar:
                filtrados.append(item)
            if item["visivel"] != deve_mostrar:
                mudou_visibilidade = True
                item["visivel"] = deve_mostrar

        if mudou_visibilidade:
            for item in self.itens_dp:
                item["widget"].pack_forget()
            for item in filtrados:
                item["widget"].pack(anchor="w", pady=4, padx=10)

        if not filtrados:
            self.lbl_vazio_dp.configure(text="Nenhum funcionário encontrado para essa pesquisa.")
            self.lbl_vazio_dp.pack(pady=14)
        else:
            self.lbl_vazio_dp.pack_forget()

        self._renderizar_preview_dp(termo, filtrados)

    def _marcar_todos_dp(self):
        termo = _normalizar_texto_busca(self.entry_busca_dp.get()) if hasattr(self, 'entry_busca_dp') and self.entry_busca_dp else ""
        for item in self.itens_dp:
            if not termo or termo in item["nome_norm"]:
                item["var"].set(True)
        self._filtrar_lista_dp()
        self._atualizar_contagem_selecionados_dp()

    def _desmarcar_todos_dp(self):
        termo = _normalizar_texto_busca(self.entry_busca_dp.get()) if hasattr(self, 'entry_busca_dp') and self.entry_busca_dp else ""
        for item in self.itens_dp:
            if not termo or termo in item["nome_norm"]:
                item["var"].set(False)
        self._filtrar_lista_dp()
        self._atualizar_contagem_selecionados_dp()

    def _gerar_ponto(self):
        if not self.itens_dp:
            messagebox.showwarning("Aviso", "Importe a planilha na aba de Ponto primeiro.")
            return
        selecionados = self._obter_funcionarios_dp_selecionados()
        if not selecionados:
            messagebox.showwarning("Aviso", "Selecione ao menos um funcionário na lista.")
            return
        modelo = os.path.join("modelos", "modelo_folha.docx")
        mes = int(self.combo_mes_dp.get())
        gerador = GeradorFolhaPonto(ano=self._ano_dp(), mes=mes, empresa_filtro="", modelo_path=modelo, pasta_saida=self.pasta_saida)
        pasta = self.pasta_saida
        mes_ano = f"{mes:02d}/{self._ano_dp()}"
        destino = caminho_sem_sobrescrever(os.path.join(
            pasta, nome_arquivo("Folha de Ponto", self._empresa_documento_dp(selecionados), mes, ".docx")))

        def tarefa(progresso):
            gerador.executar(selecionados, progresso, nome_arquivo=os.path.basename(destino))
            return ("info", f"Folhas de Ponto geradas em:\n{destino}",
                    f"Folhas de Ponto {mes_ano}: {len(selecionados)} funcionário(s)")

        self.executar_em_segundo_plano("Gerando folhas de ponto", tarefa)

    def _gerar_vrvt(self):
        if not self.itens_dp:
            messagebox.showwarning("Aviso", "Importe a planilha na aba de Ponto primeiro.")
            return
        selecionados = self._obter_funcionarios_dp_selecionados()
        if not selecionados:
            messagebox.showwarning("Aviso", "Selecione ao menos um funcionário na lista.")
            return
        modelo = os.path.join("modelos", "modelo_vrvt.docx")
        ano, mes = self._ano_dp(), int(self.combo_mes_dp.get())
        destino = caminho_sem_sobrescrever(os.path.join(
            self.pasta_saida, nome_arquivo("Declaração VR e VT", self._empresa_documento_dp(selecionados), mes, ".docx")))

        def tarefa(progresso):
            ManipuladorDocx.gerar_vrvt_docx(modelo, destino, selecionados, ano, mes)
            return ("info", f"VR/VT gerado em:\n{destino}", f"Declaração VR/VT {mes:02d}/{ano}: {len(selecionados)} funcionário(s)")

        self.executar_em_segundo_plano("Gerando declarações VR/VT", tarefa)

    def _gerar_relacao_alocados(self):
        if not self.itens_dp:
            messagebox.showwarning("Aviso", "Importe a planilha na aba 'Folha de Ponto' primeiro.")
            return

        selecionados = self._obter_funcionarios_dp_selecionados()
        if not selecionados:
            messagebox.showwarning("Aviso", "Marque ao menos um funcionário na lista.")
            return

        if not self.modelo_relacao_path or not os.path.exists(self.modelo_relacao_path):
            self.modelo_relacao_path = self._detectar_modelo_relacao_padrao()
            if not self.modelo_relacao_path or not os.path.exists(self.modelo_relacao_path):
                messagebox.showinfo("Selecionar Modelo", "Selecione o arquivo Word (.docx) que servirá de modelo para a relação.")
                self._selecionar_modelo_relacao()
                if not self.modelo_relacao_path or not os.path.exists(self.modelo_relacao_path):
                    return

        data_str = self.entry_data_relacao.get().strip()
        if not data_str:
            data_str = datetime.now().strftime("%d/%m/%Y")
            self.entry_data_relacao.insert(0, data_str)

        try:
            datetime.strptime(data_str, "%d/%m/%Y")
        except ValueError:
            messagebox.showwarning("Data Inválida", "Informe a data no formato DD/MM/AAAA (ex: 07/12/2026).")
            return

        empresa_alvo = self.entry_empresa_relacao.get().strip()
        mes_relacao = datetime.strptime(data_str, "%d/%m/%Y").month
        nome_sugerido = nome_arquivo("Relação de Alocados", empresa_alvo, mes_relacao, ".pdf")

        destino = filedialog.asksaveasfilename(
            title="Renomear e Salvar Relação de Funcionários (PDF)",
            initialdir=self.pasta_saida,
            initialfile=nome_sugerido,
            defaultextension=".pdf",
            filetypes=[("Documento PDF", "*.pdf"), ("Documento Word", "*.docx")]
        )
        if not destino:
            return

        modelo = self.modelo_relacao_path

        def tarefa(progresso):
            arquivo_salvo = ManipuladorDocx.gerar_relacao_alocados_docx(
                modelo_path=modelo,
                destino_path=destino,
                funcionarios_selecionados=selecionados,
                data_str=data_str,
                empresa_alocada=empresa_alvo
            )
            return ("info", f"Relação gerada com {len(selecionados)} funcionário(s) em:\n{arquivo_salvo}",
                    f"Relação de alocados: {len(selecionados)} funcionário(s)")

        self.executar_em_segundo_plano("Gerando relação de alocados", tarefa, usa_word=True)

    def _gerar_pix(self):
        dados = {k: v.get().strip() for k, v in self.campos_pix_ents.items()}
        modelo = os.path.join("modelos", "modelo_comprovante.docx")
        destino = os.path.join(self.pasta_saida, f"Comprovante_Pix_{dados['nome']}.docx")
        def tarefa(progresso):
            ManipuladorDocx.gerar_comprovante_docx(modelo, destino, dados)
            return ("info", f"Comprovante gerado em:\n{destino}", f"Comprovante Pix: {dados.get('nome', '')}")

        self.executar_em_segundo_plano("Gerando comprovante pix", tarefa)

    def _gerar_recibo(self):
        dados = {k: v.get().strip() for k, v in self.campos_recibo_ents.items()}
        modelo = os.path.join("modelos", "modelo_recibo.docx")
        destino = os.path.join(self.pasta_saida, f"Recibo_{dados['nome']}.docx")
        def tarefa(progresso):
            ManipuladorDocx.gerar_recibo_docx(modelo, destino, dados)
            return ("info", f"Recibo gerado em:\n{destino}", f"Recibo: {dados.get('nome', '')}")

        self.executar_em_segundo_plano("Gerando recibo", tarefa)
