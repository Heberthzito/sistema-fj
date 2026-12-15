"""Aba 1: RH & SST"""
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
from ui.tema import *  # noqa: F401,F403 (cores, fontes e helpers)
from ui.tema import _normalizar_texto_busca  # noqa: F401


class AbaSSTMixin:
    # =========================================================================
    # ABA 1: RH / SST (Prévia Individual por Documento + Setas + Multi-Geração)
    # =========================================================================
    def _setup_aba_sst(self):
        frame_import = ctk.CTkFrame(
            self.tab_sst,
            fg_color=COR_CARD_INTERNO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        frame_import.pack(fill="x", padx=10, pady=(8, 4))

        btn_excel = ctk.CTkButton(
            frame_import,
            text="📂 Carregar Planilha",
            font=(FONTE_PADRAO, 12, "bold"),
            fg_color=COR_PRIMARIA,
            hover_color=COR_PRIMARIA_HOVER,
            text_color="#ffffff",
            corner_radius=8,
            command=self._carregar_excel_sst
        )
        btn_excel.pack(side="left", padx=10, pady=8)

        self.combo_pessoas_sst = ctk.CTkComboBox(
            frame_import,
            values=["Selecione uma pessoa..."],
            width=420,
            corner_radius=8,
            border_color=COR_BORDA,
            fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL,
            dropdown_fg_color=COR_CARD,
            dropdown_text_color=COR_TEXTO_PRINCIPAL,
            dropdown_hover_color=COR_SECUNDARIA,
            button_color=COR_PRIMARIA,
            button_hover_color=COR_PRIMARIA_HOVER,
            font=(FONTE_PADRAO, 12),
            command=self._selecionar_pessoa_sst
        )
        self.combo_pessoas_sst.pack(side="left", padx=(6, 10), pady=8, fill="x", expand=True)

        # Barra 1: Seleção de quais documentos gerar
        frame_docs_multi = ctk.CTkFrame(
            self.tab_sst,
            fg_color=COR_CARD_INTERNO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        frame_docs_multi.pack(fill="x", padx=10, pady=(2, 4))

        ctk.CTkLabel(
            frame_docs_multi,
            text="Gerar:",
            font=(FONTE_PADRAO, 12, "bold"),
            text_color=COR_DESTAQUE
        ).pack(side="left", padx=(12, 10), pady=7)

        self.docs_sst_vars = {}
        for doc_nome in DOCS_SST_ORDEM:
            var = ctk.BooleanVar(value=(doc_nome == "ASO"))
            self.docs_sst_vars[doc_nome] = var
            chk = ctk.CTkCheckBox(
                frame_docs_multi,
                text=doc_nome,
                variable=var,
                fg_color=COR_PRIMARIA,
                hover_color=COR_PRIMARIA_HOVER,
                border_color=COR_BORDA,
                text_color=COR_TEXTO_PRINCIPAL,
                corner_radius=6,
                font=(FONTE_PADRAO, 12, "bold"),
                command=self._ao_alterar_docs_sst
            )
            chk.pack(side="left", padx=8, pady=7)

        ctk.CTkButton(
            frame_docs_multi,
            text="✅ Todos",
            width=78,
            height=28,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 11, "bold"),
            corner_radius=7,
            command=self._marcar_todos_docs_sst
        ).pack(side="right", padx=(4, 10), pady=7)

        # Barra 2: Navegador de Prévia (Setas ◀ ▶ + Abas dos documentos marcados)
        self.frame_nav_preview_sst = ctk.CTkFrame(
            self.tab_sst,
            fg_color=COR_CARD_INTERNO,
            border_width=1,
            border_color=COR_PRIMARIA,
            corner_radius=10
        )
        self.frame_nav_preview_sst.pack(fill="x", padx=10, pady=(2, 4))

        self.frame_conteudo_sst = ctk.CTkScrollableFrame(
            self.tab_sst,
            height=310,
            fg_color=COR_FUNDO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        self.frame_conteudo_sst.pack(fill="both", expand=True, padx=10, pady=4)

        frame_rodape = ctk.CTkFrame(
            self.tab_sst,
            fg_color=COR_CARD_INTERNO,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        frame_rodape.pack(fill="x", padx=10, pady=(4, 8))

        frame_ass = ctk.CTkFrame(frame_rodape, fg_color="transparent")
        frame_ass.pack(fill="x", padx=8, pady=(7, 4))

        btn_ass = ctk.CTkButton(
            frame_ass,
            text="📷 Selecionar Assinatura",
            font=(FONTE_PADRAO, 12, "bold"),
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            corner_radius=8,
            command=self._selecionar_assinatura_sst,
            width=190
        )
        btn_ass.pack(side="left", padx=4, pady=2)

        self.lbl_assinatura_sst = ctk.CTkLabel(
            frame_ass,
            text="Nenhuma assinatura selecionada",
            text_color=COR_TEXTO_SUAVE,
            font=(FONTE_PADRAO, 11)
        )
        self.lbl_assinatura_sst.pack(side="left", padx=8)

        self.btn_gerar_sst = ctk.CTkButton(
            frame_rodape,
            text="⚡ GERAR DOCUMENTO(S) & REGISTRAR",
            fg_color=COR_SUCESSO,
            hover_color=COR_SUCESSO_HOVER,
            text_color="#ffffff",
            font=(FONTE_PADRAO, 14, "bold"),
            corner_radius=8,
            height=42,
            command=self._gerar_documento_sst
        )
        self.btn_gerar_sst.pack(fill="x", padx=10, pady=(4, 9))

        self._renderizar_preview_doc_sst()

    def _obter_docs_sst_selecionados(self) -> list:
        return [nome for nome in DOCS_SST_ORDEM if self.docs_sst_vars[nome].get()]

    def _salvar_estado_preview_atual(self):
        doc_atual = self.doc_preview_atual
        if doc_atual not in self.dados_por_doc:
            return

        alvo = self.dados_por_doc[doc_atual]
        for chave, entry in self.entries_sst.items():
            alvo[chave] = entry.get().strip()

        if self.var_funcao_sst:
            alvo["funcao"] = self.var_funcao_sst.get()
        if self.entry_salario_servente is not None:
            alvo["sal_servente"] = self.entry_salario_servente.get().strip()
        if self.entry_salario_pintor is not None:
            alvo["sal_pintor"] = self.entry_salario_pintor.get().strip()
        if self.entry_salario_encarregado is not None:
            alvo["sal_encarregado"] = self.entry_salario_encarregado.get().strip()

        # Sincroniza dados cadastrais compartilhados entre todos os documentos
        for outro_doc, dados_outro in self.dados_por_doc.items():
            if outro_doc == doc_atual:
                continue
            for campo in CAMPOS_COMPARTILHADOS_SST:
                dados_outro[campo] = alvo.get(campo, "")
            # Se não veio de Excel e o outro doc ainda não tem data, herda a data digitada
            if not self.data_admissao_real_sst:
                if not dados_outro.get("admissao") and alvo.get("admissao"):
                    dados_outro["admissao"] = alvo["admissao"]
                if not dados_outro.get("data_doc") and alvo.get("data_doc"):
                    dados_outro["data_doc"] = alvo["data_doc"]

        if self.entry_data_base_nr_sst is not None:
            self.dados_nrs_atual["data_base_nr"] = self.entry_data_base_nr_sst.get().strip()
        for nr_key, e_nr in self.entries_nrs_sst.items():
            self.dados_nrs_atual[nr_key] = e_nr.get().strip()

    def _ao_alterar_docs_sst(self):
        self._salvar_estado_preview_atual()
        docs_selecionados = self._obter_docs_sst_selecionados()
        if not docs_selecionados:
            self.docs_sst_vars["ASO"].set(True)
            docs_selecionados = ["ASO"]

        if self.doc_preview_atual not in docs_selecionados:
            self.doc_preview_atual = docs_selecionados[0]

        self._renderizar_preview_doc_sst()

    def _marcar_todos_docs_sst(self):
        self._salvar_estado_preview_atual()
        todos_marcados = all(var.get() for var in self.docs_sst_vars.values())
        novo_estado = not todos_marcados
        for var in self.docs_sst_vars.values():
            var.set(novo_estado)
        if not novo_estado:
            self.docs_sst_vars["ASO"].set(True)
            self.doc_preview_atual = "ASO"
        self._renderizar_preview_doc_sst()

    def _selecionar_preview_doc_sst(self, doc_nome: str):
        if doc_nome == self.doc_preview_atual:
            return
        self._salvar_estado_preview_atual()
        self.doc_preview_atual = doc_nome
        self._renderizar_preview_doc_sst()

    def _navegar_preview_sst(self, delta: int):
        docs_selecionados = self._obter_docs_sst_selecionados()
        if len(docs_selecionados) <= 1:
            return
        self._salvar_estado_preview_atual()
        idx_atual = docs_selecionados.index(self.doc_preview_atual) if self.doc_preview_atual in docs_selecionados else 0
        novo_idx = (idx_atual + delta) % len(docs_selecionados)
        self.doc_preview_atual = docs_selecionados[novo_idx]
        self._renderizar_preview_doc_sst()

    def _carregar_excel_sst(self):
        arquivo = filedialog.askopenfilename(title="Selecionar Planilha Excel", filetypes=[("Excel", "*.xlsx *.xls")])
        if not arquivo:
            return
        try:
            df = pd.read_excel(arquivo)
            df.columns = ManipuladorExcel.normalizar_colunas(df.columns)
            if 'nome' not in df.columns:
                messagebox.showerror("Erro", "A planilha precisa ter uma coluna 'nome' ou 'Nome'.")
                return
            df['nome'] = df['nome'].astype(str).apply(lambda x: re.sub(r'\s+', ' ', x).strip())
            self.df_importado_sst = df
            self.combo_pessoas_sst.configure(values=df['nome'].dropna().tolist())
            messagebox.showinfo("Sucesso", f"Planilha carregada! {len(df['nome'].dropna())} pessoas encontradas.")
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao ler Excel:\n{e}")

    def _detectar_funcao_excel(self, valor_funcao: str) -> str:
        val_norm = _normalizar_texto_busca(valor_funcao)
        if not val_norm or val_norm == "nan":
            return ""
        if "pintor" in val_norm:
            return "Pintor de Obras"
        if "encarregado" in val_norm or "mestre" in val_norm or "supervisor" in val_norm:
            return "Encarregado de Obras"
        if "servente" in val_norm or "ajudante" in val_norm or "auxiliar" in val_norm:
            return "Servente de Obras"
        return ""

    def _selecionar_pessoa_sst(self, nome_selec):
        if self.df_importado_sst is None:
            return
        filtrado = self.df_importado_sst[self.df_importado_sst['nome'].astype(str).str.strip() == nome_selec.strip()]
        if filtrado.empty:
            return
        linha = filtrado.iloc[0]

        self.dados_por_doc = self._criar_estrutura_dados_sst()
        self.dados_nrs_atual = {"data_base_nr": ""}
        self.data_admissao_real_sst = ""

        mapa_excel_para_tela = {
            "nome": "nome",
            "cpf": "cpf",
            "rg": "rg",
            "data_de_nascimento": "nascimento",
            "data_de_nacimento": "nascimento",
            "nascimento": "nascimento",
            "data_de_admissao": "admissao",
            "admissao": "admissao",
            "data_do_documento": "data_doc",
            "data_doc": "data_doc",
            "endereco": "endereco",
            "endereço": "endereco",
            "nome_do_pai": "pai",
            "pai": "pai",
            "nome_da_mae": "mae",
            "nome_da_mãe": "mae",
            "mae": "mae",
            "mãe": "mae",
            "naturalidade": "cidade",
            "cidade": "cidade",
            "uf": "estado",
            "estado": "estado",
            "nacionalidade": "nacionalidade",
            "estado_civil": "estado_civil",
            "cor": "cor",
            "salario": "salario",
            "salário": "salario"
        }

        valores_extraidos = {}
        funcao_detectada = ""
        salario_fmt = ""
        data_base_nr_excel = ""

        for col_excel, val_excel in linha.items():
            col_norm = _normalizar_texto_busca(col_excel)
            chave_tela = mapa_excel_para_tela.get(col_excel, mapa_excel_para_tela.get(col_norm, col_norm))

            if any(k in col_norm for k in ("funcao", "cargo", "ocupacao", "cbo")):
                achou = self._detectar_funcao_excel(str(val_excel))
                if achou:
                    funcao_detectada = achou

            elif chave_tela == "salario":
                if pd.isna(val_excel) or str(val_excel).strip() == "" or str(val_excel).lower() == 'nan':
                    continue
                try:
                    if isinstance(val_excel, (int, float)):
                        val_float = float(val_excel)
                        salario_fmt = f"{val_float:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                    else:
                        salario_fmt = str(val_excel).strip()
                except Exception:
                    salario_fmt = str(val_excel).strip()

            elif col_norm == "data_base_nrs":
                data_base_nr_excel = self._formatar_valor_celula("data_base_nrs", val_excel)

            else:
                val_fmt = self._formatar_valor_celula(chave_tela, val_excel)
                if val_fmt:
                    valores_extraidos[chave_tela] = val_fmt

        admissao_real = valores_extraidos.get("admissao", "")
        data_doc_excel = valores_extraidos.get("data_doc", "")
        self.data_admissao_real_sst = admissao_real

        # Calcula 1 dia útil antes da admissão exclusivamente para o ASO
        admissao_aso = admissao_real
        if admissao_real:
            dt_obj = CalculosSST.extrair_objeto_data(admissao_real)
            if dt_obj:
                dt_anterior = dt_obj - timedelta(days=1)
                while dt_anterior.weekday() >= 5:
                    dt_anterior -= timedelta(days=1)
                admissao_aso = dt_anterior.strftime("%d/%m/%Y")

        funcao_final = funcao_detectada or self.var_funcao_sst.get() or "Servente de Obras"
        self.var_funcao_sst.set(funcao_final)

        # Preenche TODOS os 4 documentos em memória com seus dados completos
        for doc_nome in DOCS_SST_ORDEM:
            d = self.dados_por_doc[doc_nome]
            for campo in CAMPOS_COMPARTILHADOS_SST:
                if campo in valores_extraidos:
                    d[campo] = valores_extraidos[campo]
            d["funcao"] = funcao_final
            if salario_fmt:
                d["sal_servente"] = salario_fmt
                d["sal_pintor"] = salario_fmt
                d["sal_encarregado"] = salario_fmt

            if doc_nome == "ASO":
                d["admissao"] = admissao_aso
                d["data_doc"] = admissao_aso or data_doc_excel
            else:
                d["admissao"] = admissao_real
                d["data_doc"] = data_doc_excel or admissao_real

        # Pré-calcula todas as NRs (padrão + Balancim) usando a data de admissão real
        data_base_nr = data_base_nr_excel or admissao_real
        self.dados_nrs_atual["data_base_nr"] = data_base_nr
        if data_base_nr:
            cronograma = CalculosSST.calcular_cronograma_nrs(data_base_nr, True)
            if cronograma:
                self.dados_nrs_atual.update(cronograma)

        self._renderizar_preview_doc_sst()

    def _selecionar_assinatura_sst(self):
        arquivo = filedialog.askopenfilename(title="Selecione a Imagem da Assinatura", filetypes=[("Imagens PNG", "*.png"), ("Todas", "*.*")])
        if arquivo:
            self.caminho_assinatura_sst = arquivo
            self.lbl_assinatura_sst.configure(text=f"✔ {os.path.basename(arquivo)}", text_color=COR_VERDE_TEXTO)

    def _executar_calculo_nrs(self, event=None):
        texto_data = self.entry_data_base_nr_sst.get().strip() if self.entry_data_base_nr_sst else ""
        if not texto_data and "admissao" in self.entries_sst:
            texto_data = self.entries_sst["admissao"].get().strip()
            if texto_data and self.entry_data_base_nr_sst:
                self.entry_data_base_nr_sst.delete(0, 'end')
                self.entry_data_base_nr_sst.insert(0, texto_data)

        self.dados_nrs_atual["data_base_nr"] = texto_data
        cronograma = CalculosSST.calcular_cronograma_nrs(texto_data, True)

        if not cronograma:
            for widget in self.entries_nrs_sst.values():
                widget.delete(0, 'end')
            if self.lbl_status_nr_sst:
                self.lbl_status_nr_sst.configure(text="❌ Data inválida.", text_color=COR_ERRO_TEXTO)
            return False

        self.dados_nrs_atual.update(cronograma)
        for chave, valor_data in cronograma.items():
            if chave in self.entries_nrs_sst:
                self.entries_nrs_sst[chave].delete(0, 'end')
                self.entries_nrs_sst[chave].insert(0, valor_data)

        if self.lbl_status_nr_sst:
            self.lbl_status_nr_sst.configure(text="🟢 NRs calculadas.", text_color=COR_VERDE_TEXTO)
        return True

    def _atualizar_barra_navegacao_preview_sst(self, docs_selecionados: list):
        for w in self.frame_nav_preview_sst.winfo_children():
            w.destroy()

        qtd = len(docs_selecionados)
        idx_atual = docs_selecionados.index(self.doc_preview_atual) if self.doc_preview_atual in docs_selecionados else 0

        ctk.CTkLabel(
            self.frame_nav_preview_sst,
            text=f"Prévia ({idx_atual + 1}/{qtd}):",
            font=(FONTE_PADRAO, 12, "bold"),
            text_color=COR_DESTAQUE
        ).pack(side="left", padx=(12, 6), pady=6)

        btn_ant = ctk.CTkButton(
            self.frame_nav_preview_sst,
            text="◀",
            width=34,
            height=28,
            corner_radius=7,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 12, "bold"),
            state="normal" if qtd > 1 else "disabled",
            command=lambda: self._navegar_preview_sst(-1)
        )
        btn_ant.pack(side="left", padx=(0, 6), pady=6)

        for i, doc_nome in enumerate(docs_selecionados, start=1):
            ativo = (doc_nome == self.doc_preview_atual)
            btn_pill = ctk.CTkButton(
                self.frame_nav_preview_sst,
                text=f"{i}. {doc_nome}",
                height=28,
                corner_radius=7,
                fg_color=COR_PRIMARIA if ativo else COR_SECUNDARIA,
                hover_color=COR_PRIMARIA_HOVER if ativo else COR_SECUNDARIA_HOVER,
                text_color="#ffffff" if ativo else COR_TEXTO_SECUNDARIA,
                font=(FONTE_PADRAO, 11.5, "bold"),
                command=lambda d=doc_nome: self._selecionar_preview_doc_sst(d)
            )
            btn_pill.pack(side="left", padx=3, pady=6)

        btn_prox = ctk.CTkButton(
            self.frame_nav_preview_sst,
            text="▶",
            width=34,
            height=28,
            corner_radius=7,
            fg_color=COR_SECUNDARIA,
            hover_color=COR_SECUNDARIA_HOVER,
            text_color=COR_TEXTO_SECUNDARIA,
            font=(FONTE_PADRAO, 12, "bold"),
            state="normal" if qtd > 1 else "disabled",
            command=lambda: self._navegar_preview_sst(1)
        )
        btn_prox.pack(side="left", padx=(6, 8), pady=6)

        if qtd > 1:
            ctk.CTkLabel(
                self.frame_nav_preview_sst,
                text="Use ◀ ▶ para conferir os dados de cada documento",
                font=(FONTE_PADRAO, 11),
                text_color=COR_TEXTO_SUAVE
            ).pack(side="right", padx=12)

    def _renderizar_preview_doc_sst(self):
        docs_selecionados = self._obter_docs_sst_selecionados()
        if not docs_selecionados:
            self.docs_sst_vars["ASO"].set(True)
            docs_selecionados = ["ASO"]

        if self.doc_preview_atual not in docs_selecionados:
            self.doc_preview_atual = docs_selecionados[0]

        doc_atual = self.doc_preview_atual
        dados_doc = self.dados_por_doc[doc_atual]

        self._atualizar_barra_navegacao_preview_sst(docs_selecionados)

        for widget in self.frame_conteudo_sst.winfo_children():
            widget.destroy()

        self.entries_sst.clear()
        self.entries_nrs_sst.clear()
        self.entry_salario_servente = None
        self.entry_salario_pintor = None
        self.entry_salario_encarregado = None
        self.entry_data_base_nr_sst = None
        self.lbl_status_nr_sst = None

        campos_por_doc = {
            "ASO": ["nome", "cpf", "rg", "funcao_cbo", "nascimento", "admissao", "data_doc"],
            "Ficha de Registro": [
                "nome", "cpf", "rg", "funcao_cbo", "nascimento",
                "nacionalidade", "estado_civil", "cor", "mae", "pai",
                "endereco", "cidade", "estado", "admissao", "data_doc"
            ],
            "Certificado": ["nome", "cpf", "funcao_cbo", "admissao", "data_doc"],
            "Certificado - Balancim": ["nome", "cpf", "funcao_cbo", "admissao", "data_doc"],
        }

        labels_campos = {
            "nome": "Nome Completo:",
            "cpf": "CPF:",
            "rg": "RG:",
            "funcao_cbo": "Função / CBO:",
            "nascimento": "Data Nascimento:",
            "nacionalidade": "Nacionalidade:",
            "estado_civil": "Estado Civil:",
            "cor": "Cor / Raça:",
            "mae": "Nome da Mãe:",
            "pai": "Nome do Pai:",
            "endereco": "Endereço Completo:",
            "cidade": "Naturalidade (Cidade):",
            "estado": "UF (Estado):",
            "admissao": "Data Exame / Admissão (ASO):" if doc_atual == "ASO" else "Data de Admissão:",
            "data_doc": "Data do Documento:",
        }

        campos_exibir = campos_por_doc.get(doc_atual, campos_por_doc["ASO"])

        frame_campos = ctk.CTkFrame(
            self.frame_conteudo_sst,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=10
        )
        frame_campos.pack(fill="x", padx=6, pady=6)

        subtitulo_doc = " (1 dia útil antes da admissão)" if doc_atual == "ASO" else ""
        ctk.CTkLabel(
            frame_campos,
            text=f"Prévia: {doc_atual}{subtitulo_doc}",
            font=(FONTE_PADRAO, 13, "bold"),
            text_color=COR_DESTAQUE
        ).pack(anchor="w", padx=14, pady=(10, 6))

        if dados_doc.get("funcao"):
            self.var_funcao_sst.set(dados_doc["funcao"])

        opcoes_funcao = {
            "Servente de Obras": "7170-20",
            "Pintor de Obras": "7166-10",
            "Encarregado de Obras": "7102-05"
        }

        for key in campos_exibir:
            label_text = labels_campos[key]
            sub_frame = ctk.CTkFrame(frame_campos, fg_color="transparent")
            sub_frame.pack(fill="x", padx=14, pady=3)
            ctk.CTkLabel(
                sub_frame,
                text=label_text,
                anchor="w",
                width=195,
                font=(FONTE_PADRAO, 12),
                text_color=COR_TEXTO_PRINCIPAL
            ).pack(side="left")

            if key == "funcao_cbo":
                frame_funcao_box = ctk.CTkFrame(sub_frame, fg_color="transparent")
                frame_funcao_box.pack(side="left", fill="x", expand=True)

                frame_radios = ctk.CTkFrame(frame_funcao_box, fg_color="transparent")
                frame_radios.pack(anchor="w", fill="x", pady=(0, 2))

                for func_nome, cbo_val in opcoes_funcao.items():
                    ctk.CTkRadioButton(
                        frame_radios,
                        text=f"{func_nome} ({cbo_val})",
                        value=func_nome,
                        variable=self.var_funcao_sst,
                        fg_color=COR_PRIMARIA,
                        hover_color=COR_PRIMARIA_HOVER,
                        border_color=COR_BORDA,
                        text_color=COR_TEXTO_PRINCIPAL,
                        font=(FONTE_PADRAO, 11.5)
                    ).pack(side="left", padx=(0, 12), pady=2)

                if doc_atual == "Ficha de Registro":
                    frame_salarios = ctk.CTkFrame(frame_funcao_box, fg_color="transparent")
                    frame_salarios.pack(anchor="w", fill="x", pady=(6, 2))

                    ctk.CTkLabel(frame_salarios, text="Sal. Servente:", font=(FONTE_PADRAO, 11, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=(0, 4))
                    self.entry_salario_servente = ctk.CTkEntry(
                        frame_salarios,
                        width=105,
                        corner_radius=8,
                        border_color=COR_BORDA,
                        fg_color=COR_INPUT,
                        text_color=COR_TEXTO_PRINCIPAL,
                        placeholder_text="1.800,00"
                    )
                    self.entry_salario_servente.pack(side="left", padx=(0, 10))
                    self.entry_salario_servente.bind("<KeyRelease>", self._mascara_moeda)
                    if dados_doc.get("sal_servente"):
                        self.entry_salario_servente.insert(0, dados_doc["sal_servente"])

                    ctk.CTkLabel(frame_salarios, text="Sal. Pintor:", font=(FONTE_PADRAO, 11, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=(0, 4))
                    self.entry_salario_pintor = ctk.CTkEntry(
                        frame_salarios,
                        width=105,
                        corner_radius=8,
                        border_color=COR_BORDA,
                        fg_color=COR_INPUT,
                        text_color=COR_TEXTO_PRINCIPAL,
                        placeholder_text="2.500,00"
                    )
                    self.entry_salario_pintor.pack(side="left", padx=(0, 10))
                    self.entry_salario_pintor.bind("<KeyRelease>", self._mascara_moeda)
                    if dados_doc.get("sal_pintor"):
                        self.entry_salario_pintor.insert(0, dados_doc["sal_pintor"])

                    ctk.CTkLabel(frame_salarios, text="Sal. Encarregado:", font=(FONTE_PADRAO, 11, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=(0, 4))
                    self.entry_salario_encarregado = ctk.CTkEntry(
                        frame_salarios,
                        width=105,
                        corner_radius=8,
                        border_color=COR_BORDA,
                        fg_color=COR_INPUT,
                        text_color=COR_TEXTO_PRINCIPAL,
                        placeholder_text="3.800,00"
                    )
                    self.entry_salario_encarregado.pack(side="left", padx=0)
                    self.entry_salario_encarregado.bind("<KeyRelease>", self._mascara_moeda)
                    if dados_doc.get("sal_encarregado"):
                        self.entry_salario_encarregado.insert(0, dados_doc["sal_encarregado"])

            else:
                entry = ctk.CTkEntry(
                    sub_frame,
                    width=460,
                    height=30,
                    corner_radius=8,
                    border_color=COR_BORDA,
                    fg_color=COR_INPUT,
                    text_color=COR_TEXTO_PRINCIPAL,
                    font=(FONTE_PADRAO, 12)
                )
                entry.pack(side="left", fill="x", expand=True, pady=1)
                if dados_doc.get(key):
                    entry.insert(0, dados_doc[key])
                self.entries_sst[key] = entry

        ctk.CTkFrame(frame_campos, fg_color="transparent", height=6).pack()

        if "Certificado" in doc_atual:
            frame_nrs = ctk.CTkFrame(
                self.frame_conteudo_sst,
                fg_color=COR_CARD,
                border_width=1,
                border_color=COR_BORDA,
                corner_radius=10
            )
            frame_nrs.pack(fill="x", padx=6, pady=(4, 8))
            ctk.CTkLabel(
                frame_nrs,
                text="Cronograma de Treinamentos (NRs)",
                font=(FONTE_PADRAO, 13, "bold"),
                text_color=COR_DESTAQUE
            ).pack(anchor="w", padx=14, pady=(10, 6))

            frame_topo_nr = ctk.CTkFrame(frame_nrs, fg_color="transparent")
            frame_topo_nr.pack(fill="x", padx=14, pady=4)
            ctk.CTkLabel(frame_topo_nr, text="Data Base NRs:", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=(0, 6))

            self.entry_data_base_nr_sst = ctk.CTkEntry(
                frame_topo_nr,
                width=135,
                height=30,
                corner_radius=8,
                border_color=COR_BORDA,
                fg_color=COR_INPUT,
                text_color=COR_TEXTO_PRINCIPAL,
                placeholder_text="DD/MM/AAAA"
            )
            self.entry_data_base_nr_sst.pack(side="left", padx=5)
            data_base_exibir = self.dados_nrs_atual.get("data_base_nr") or dados_doc.get("admissao", "")
            if data_base_exibir:
                self.entry_data_base_nr_sst.insert(0, data_base_exibir)

            ctk.CTkButton(
                frame_topo_nr,
                text="⚡ Calcular NRs",
                fg_color=COR_PRIMARIA,
                hover_color=COR_PRIMARIA_HOVER,
                text_color="#ffffff",
                font=(FONTE_PADRAO, 12, "bold"),
                corner_radius=8,
                height=30,
                command=self._executar_calculo_nrs,
                width=130
            ).pack(side="left", padx=6)

            self.lbl_status_nr_sst = ctk.CTkLabel(frame_topo_nr, text="", font=(FONTE_PADRAO, 11, "bold"))
            self.lbl_status_nr_sst.pack(side="left", padx=8)

            grid_frame = ctk.CTkFrame(frame_nrs, fg_color="transparent")
            grid_frame.pack(fill="x", padx=14, pady=(4, 10))

            nrs_keys = ["NR6", "NR18", "NR7", "NR23", "NR12", "NR35"]
            if doc_atual == "Certificado - Balancim":
                nrs_keys.extend(["NR18_Balancim", "NR18_Balancim_Unico", "NR18_Balancim_Unico_Extenso", "NR12_Balancim"])

            for i, nr in enumerate(nrs_keys):
                sub = ctk.CTkFrame(grid_frame, fg_color="transparent")
                sub.grid(row=i // 2, column=i % 2, padx=8, pady=4, sticky="ew")
                ctk.CTkLabel(sub, text=f"{nr}:", width=180, anchor="w", font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_PRINCIPAL).pack(side="left")
                e_nr = ctk.CTkEntry(
                    sub,
                    width=210,
                    height=30,
                    corner_radius=8,
                    border_color=COR_BORDA,
                    fg_color=COR_INPUT,
                    text_color=COR_TEXTO_PRINCIPAL
                )
                e_nr.pack(side="left", fill="x", expand=True)
                if self.dados_nrs_atual.get(nr):
                    e_nr.insert(0, self.dados_nrs_atual[nr])
                self.entries_nrs_sst[nr] = e_nr
            grid_frame.columnconfigure(0, weight=1)
            grid_frame.columnconfigure(1, weight=1)

            if self.entry_data_base_nr_sst.get().strip() and not self.dados_nrs_atual.get("NR6"):
                self._executar_calculo_nrs()

    def _resolver_modelo_sst(self, doc_tipo: str, func_escolhida: str) -> str:
        if doc_tipo == "Certificado":
            if "Pintor" in func_escolhida:
                return "modelo_certificado_pintor.docx"
            elif "Encarregado" in func_escolhida:
                if os.path.exists(os.path.join("modelos", "modelo_certificado_encarregado.docx")):
                    return "modelo_certificado_encarregado.docx"
                if os.path.exists(os.path.join("modelos", "modelo_certificado_pintor.docx")):
                    return "modelo_certificado_pintor.docx"
                return "modelo_certificado_servente.docx"
            else:
                return "modelo_certificado_servente.docx"

        modelos = {
            "ASO": "modelo_aso.docx",
            "Ficha de Registro": "modelo_ficha.docx",
            "Certificado - Balancim": "modelo_certificado_balancim.docx"
        }
        return modelos.get(doc_tipo, "")

    def _gerar_documento_sst(self):
        self._salvar_estado_preview_atual()

        docs_selecionados = self._obter_docs_sst_selecionados()
        if not docs_selecionados:
            messagebox.showwarning("Atenção", "Marque pelo menos um documento para gerar.")
            return

        dados_ref = self.dados_por_doc[docs_selecionados[0]]
        nome_digitado = dados_ref.get("nome", "").strip()
        cpf = dados_ref.get("cpf", "").strip()

        if not nome_digitado or not cpf:
            messagebox.showwarning("Atenção", "Preencha Nome e CPF.")
            return

        opcoes_funcao = {
            "Servente de Obras": "7170-20",
            "Pintor de Obras": "7166-10",
            "Encarregado de Obras": "7102-05"
        }
        meses_extenso = {
            1: "janeiro", 2: "fevereiro", 3: "março", 4: "abril",
            5: "maio", 6: "junho", 7: "julho", 8: "agosto",
            9: "setembro", 10: "outubro", 11: "novembro", 12: "dezembro"
        }

        cpf_limpo = "".join(filter(str.isdigit, cpf))
        nome_limpo = nome_digitado.replace(" ", "_")

        funcao_padrao = self.var_funcao_sst.get()

        def tarefa(progresso):
            arquivos_gerados = []
            erros_geracao = []

            for doc_tipo in docs_selecionados:
                d_doc = self.dados_por_doc[doc_tipo]
                func_escolhida = d_doc.get("funcao") or funcao_padrao

                arquivo_base = self._resolver_modelo_sst(doc_tipo, func_escolhida)
                arq_modelo = os.path.join("modelos", arquivo_base)
                if not os.path.exists(arq_modelo):
                    erros_geracao.append(f"{doc_tipo}: modelo '{arq_modelo}' não encontrado.")
                    continue

                try:
                    data_ref_modelo = (d_doc.get("data_doc", "") or d_doc.get("admissao", "") or "").strip()
                    doc = DocxTemplate(modelo_vigente(arq_modelo, data_ref_modelo))  # modelo conforme a data do documento

                    sal_servente = d_doc.get("sal_servente", "").strip()
                    sal_pintor = d_doc.get("sal_pintor", "").strip()
                    sal_encarregado = d_doc.get("sal_encarregado", "").strip()

                    if "Pintor" in func_escolhida:
                        valor_salario = sal_pintor or sal_servente or sal_encarregado
                    elif "Encarregado" in func_escolhida:
                        valor_salario = sal_encarregado or sal_pintor or sal_servente
                    else:
                        valor_salario = sal_servente or sal_pintor or sal_encarregado

                    dt_adm_uso = d_doc.get("admissao", "").strip()
                    dt_doc_uso = d_doc.get("data_doc", "").strip() or dt_adm_uso or datetime.now().strftime("%d/%m/%Y")
                    dt_nasc = d_doc.get("nascimento", "").strip()

                    val_cidade = d_doc.get("cidade", "").strip().title()
                    val_estado = d_doc.get("estado", "").strip().upper()
                    cid_est = f"{val_cidade} - {val_estado}".strip() if val_cidade and val_estado else val_cidade or val_estado

                    try:
                        dt_doc_obj = datetime.strptime(dt_doc_uso, "%d/%m/%Y")
                        try:
                            dt_val_obj = dt_doc_obj.replace(year=dt_doc_obj.year + 1)
                        except ValueError:
                            dt_val_obj = dt_doc_obj.replace(year=dt_doc_obj.year + 1, month=2, day=28)
                        dt_validade = dt_val_obj.strftime("%d/%m/%Y")
                    except Exception:
                        dt_validade = ""

                    try:
                        dt_adm_dt = datetime.strptime(dt_adm_uso, "%d/%m/%Y")
                        data_admissao_extenso = f"{dt_adm_dt.day:02d} de {meses_extenso[dt_adm_dt.month]} de {dt_adm_dt.year}"
                        mes_admissao_extenso = f"{meses_extenso[dt_adm_dt.month].capitalize()} de {dt_adm_dt.year}"
                    except Exception:
                        data_admissao_extenso = dt_adm_uso
                        mes_admissao_extenso = ""

                    try:
                        dt_doc_dt = datetime.strptime(dt_doc_uso, "%d/%m/%Y")
                        data_doc_extenso = f"{dt_doc_dt.day:02d} de {meses_extenso[dt_doc_dt.month]} de {dt_doc_dt.year}"
                    except Exception:
                        data_doc_extenso = dt_doc_uso

                    codigo_aleatorio = f"{os.urandom(2).hex()[:4].upper()}"

                    dados = {
                        "TIPO_DOC": doc_tipo,
                        "CODIGO": codigo_aleatorio,
                        "CODIGO_ASO": codigo_aleatorio,
                        "NOME": nome_digitado.title(),
                        "NOME_MAIUSCULO": nome_digitado.upper(),
                        "CPF": cpf,
                        "RG": d_doc.get("rg", "").strip(),
                        "NASCIMENTO": dt_nasc,
                        "NACIMENTO": dt_nasc,
                        "NATURALIDADE": val_cidade,
                        "UF": val_estado,
                        "FUNCAO": func_escolhida,
                        "CBO": opcoes_funcao.get(func_escolhida, ""),
                        "SALARIO": valor_salario,
                        "SALARIO_SERVENTE": sal_servente,
                        "SALARIO_PINTOR": sal_pintor,
                        "SALARIO_ENCARREGADO": sal_encarregado,
                        "DATA_NASCIMENTO_IDADE": CalculosSST.calcular_idade(dt_nasc),
                        "DATA_ADMISSAO": dt_adm_uso,
                        "DATA_ADMISSAO_EXTENSO": data_admissao_extenso,
                        "MES": mes_admissao_extenso,
                        "DATA_DOCUMENTO": dt_doc_uso,
                        "DATA_DOCUMENTO_EXTENSO": data_doc_extenso,
                        "VALIDADE": dt_validade,
                        "DATA_VALIDADE": dt_validade,
                        "NOME_MAE": d_doc.get("mae", "").strip(),
                        "NOME_PAI": d_doc.get("pai", "").strip(),
                        "NACIONALIDADE": d_doc.get("nacionalidade", "").strip(),
                        "ESTADO_CIVIL": d_doc.get("estado_civil", "").strip(),
                        "COR_RACA": d_doc.get("cor", "").strip(),
                        "ENDERECO": d_doc.get("endereco", "").strip(),
                        "CIDADE_ESTADO_NASC": cid_est,
                        "DATA_GERACAO": datetime.now().strftime("%d/%m/%Y %H:%M"),
                    }

                    for nr_key, valor_nr in self.dados_nrs_atual.items():
                        if nr_key == "data_base_nr":
                            continue
                        valor_caixa = str(valor_nr).strip()
                        dados[nr_key] = valor_caixa
                        dados[nr_key.upper()] = valor_caixa

                        try:
                            if valor_caixa:
                                dt_nr = datetime.strptime(valor_caixa.split(" ")[0], "%d/%m/%Y")
                                extenso_val = f"{dt_nr.day:02d} de {meses_extenso[dt_nr.month]} de {dt_nr.year}"
                            else:
                                extenso_val = ""
                        except Exception:
                            extenso_val = valor_caixa

                        dados[f"{nr_key.upper()}_EXTENSO"] = extenso_val

                    if self.caminho_assinatura_sst and os.path.exists(self.caminho_assinatura_sst):
                        dados["ASSINATURA"] = InlineImage(doc, self.caminho_assinatura_sst, width=Cm(8.23))
                    else:
                        dados["ASSINATURA"] = ""

                    doc.render(dados)
                    caminho_docx = os.path.join(self.pasta_saida, f"{doc_tipo}_{nome_limpo}_{cpf_limpo}.docx")
                    doc.save(caminho_docx)
                    arquivos_gerados.append(os.path.basename(caminho_docx))
                except Exception as e:
                    erros_geracao.append(f"{doc_tipo}: {e}")

            nome_ativ = f"{', '.join(docs_selecionados)}: {nome_digitado.title()}"
            if arquivos_gerados and not erros_geracao:
                lista_txt = "\n".join(f"• {a}" for a in arquivos_gerados)
                return ("info", f"{len(arquivos_gerados)} documento(s) gerado(s) com sucesso em:\n{self.pasta_saida}\n\n{lista_txt}", nome_ativ)
            if arquivos_gerados:
                lista_ok = "\n".join(f"• {a}" for a in arquivos_gerados)
                lista_err = "\n".join(f"• {e}" for e in erros_geracao)
                return ("aviso", f"Gerados:\n{lista_ok}\n\nErros:\n{lista_err}", nome_ativ)
            lista_err = "\n".join(f"• {e}" for e in erros_geracao)
            return ("erro", f"Não foi possível gerar os documentos:\n\n{lista_err}", None)

        self.executar_em_segundo_plano("Gerando documentos de RH & SST", tarefa)
