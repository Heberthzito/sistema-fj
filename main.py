"""FJ Serviços e Pinturas - Sistema Unificado (RH / SST / EPI / DP / Holerites).

Ponto de entrada. Cada seção da tela fica em um arquivo próprio dentro de ui/.
"""
import os
import sys
import traceback
import logging
from datetime import datetime

# Ao rodar como .exe (PyInstaller), trabalha na pasta do executável
# para achar modelos/, saidas/ e tema_config.txt.
if getattr(sys, "frozen", False):
    os.chdir(os.path.dirname(sys.executable))
else:
    os.chdir(os.path.dirname(os.path.abspath(__file__)))

logging.basicConfig(
    filename="erros_sistema.log",
    level=logging.ERROR,
    format="%(asctime)s - [%(levelname)s] - %(message)s",
    datefmt="%d/%m/%Y %H:%M:%S",
    encoding="utf-8"
)

try:
    import re
    import customtkinter as ctk
    from tkinter import filedialog, messagebox
    import pandas as pd

    from ui.tema import *  # noqa: F401,F403
    from ui.tema import _carregar_tema_salvo
    from ui.aba_sst import AbaSSTMixin
    from ui.aba_epi import AbaEPIMixin
    from ui.aba_dp import AbaDPMixin
    from ui.aba_lote import AbaLoteMixin
    from ui.aba_alocacao import AbaAlocacaoMixin
    from ui.aba_epi_empresas import AbaEPIEmpresasMixin
    from ui.aba_holerites import AbaHoleritesMixin
    from ui.aba_inicio import AbaInicioMixin
    from ui.aba_programas import AbaProgramasMixin
    from ui.aba_pgr_beta import AbaPGRBetaMixin
    from ui.aba_pcmso_beta import AbaPCMSOBetaMixin
    from ui.tarefas import TarefasMixin
    from ui.atualizacao import AtualizacaoMixin
    from ui.componentes import icone_menu, icone_menu_ativo

    TEMA_INICIAL = _carregar_tema_salvo()
    ctk.set_appearance_mode(TEMA_INICIAL)
    ctk.set_default_color_theme("blue")

    # (chave, rótulo no menu, título, subtítulo, grupo do cabeçalho)
    SECOES = [
        ("inicio", "Início", "Início", "Resumo do dia, atalhos e atividade recente", "Painel"),
        ("sst", "RH & SST", "RH & SST", "ASO, ficha de registro e certificados", "Admissão"),
        ("epi", "Fichas de EPI", "Fichas de EPI", "Atualização mensal das fichas de EPI", "Segurança"),
        ("pgr", "PGR", "PGR – Gerenciamento de Riscos", "Documento, vencimento e comparação com as Ordens de Serviço", "Segurança"),
        ("pcmso", "PCMSO", "PCMSO – Controle Médico", "Exames por função, vencimento e comparação com o PGR", "Segurança"),
        ("pgr_beta", "PGR Beta", "PGR Beta – Construtor do PGR", "Monte o PGR por etapas num rascunho separado (teste)", "Segurança"),
        ("pcmso_beta", "PCMSO Beta", "PCMSO Beta – Construtor do PCMSO", "Exames por função a partir dos riscos do PGR Beta (teste)", "Segurança"),
        ("dp", "Depto Pessoal", "Departamento Pessoal", "Ponto, VR/VT, relação de alocados e geração em lote por empresa", "Rotinas mensais"),
        ("holerites", "Holerites", "Leitor de Holerites", "Leia o PDF da folha e envie os dados direto para o DP", "Rotinas mensais"),
        ("recibos", "Pix & Recibos", "Comprovante Pix e Recibos", "Comprovante de pagamento Pix e recibo de pagamento", "Rotinas mensais"),
    ]

    class SistemaUnificadoApp(AtualizacaoMixin, TarefasMixin, AbaInicioMixin, AbaProgramasMixin, AbaPGRBetaMixin, AbaPCMSOBetaMixin, AbaSSTMixin, AbaEPIMixin, AbaEPIEmpresasMixin, AbaDPMixin, AbaLoteMixin, AbaAlocacaoMixin, AbaHoleritesMixin, ctk.CTk):
        def __init__(self):
            super().__init__()

            self.title("FJ Serviços e Pinturas - Sistema Unificado")
            self.geometry("1240x880")
            self.minsize(1120, 790)
            self.configure(fg_color=COR_FUNDO)
            if os.path.exists("icone.ico"):
                try:
                    self.iconbitmap("icone.ico")
                except Exception:
                    pass

            for pasta in ["modelos", "saidas", "Documentos_Gerados"]:
                os.makedirs(pasta, exist_ok=True)

            self.pasta_saida = os.path.abspath("saidas")
            self.funcionarios_dp = []
            self.itens_dp = []
            self._after_busca_dp = None
            self.modelo_relacao_path = self._detectar_modelo_relacao_padrao()

            # Variáveis globais da Aba 1 (SST)
            self.df_importado_sst = None
            self.caminho_assinatura_sst = ""
            self.data_admissao_real_sst = ""
            self.doc_preview_atual = "ASO"
            self.dados_por_doc = self._criar_estrutura_dados_sst()
            self.dados_nrs_atual = {"data_base_nr": ""}
            self.docs_sst_vars = {}
            self.entries_sst = {}
            self.entries_nrs_sst = {}
            self.var_funcao_sst = ctk.StringVar(value="Servente de Obras")
            self.entry_salario_servente = None
            self.entry_salario_pintor = None
            self.entry_salario_encarregado = None
            self.entry_data_base_nr_sst = None
            self.lbl_status_nr_sst = None
            self.lbl_assinatura_sst = None

            # Variáveis globais da Aba 2 (EPI)
            self.scroll_epi = None
            self.itens_epi = []
            self._after_busca_epi = None
            self.arquivos_epi_disponiveis = []


            # Variáveis da seção Holerites e das tarefas em segundo plano
            self._init_holerites()
            self._init_tarefas()
            self._init_programas()

            # =========================================================================
            # LAYOUT: MENU LATERAL + ÁREA DE CONTEÚDO
            # =========================================================================
            self.grid_columnconfigure(1, weight=1)
            self.grid_rowconfigure(0, weight=1)

            sidebar = ctk.CTkFrame(self, width=236, corner_radius=0, fg_color=COR_MENU)
            sidebar.grid(row=0, column=0, sticky="nsw")
            sidebar.grid_propagate(False)
            sidebar.pack_propagate(False)

            marca = ctk.CTkFrame(sidebar, fg_color="transparent")
            marca.pack(fill="x", padx=18, pady=(22, 18))
            ctk.CTkLabel(
                marca, text="FJ", width=36, height=36, corner_radius=9, fg_color=COR_PRIMARIA,
                text_color="#ffffff", font=(FONTE_PADRAO, 14, "bold")
            ).pack(side="left")
            textos = ctk.CTkFrame(marca, fg_color="transparent")
            textos.pack(side="left", padx=(10, 0))
            ctk.CTkLabel(textos, text="Sistema FJ", font=(FONTE_PADRAO, 15, "bold"),
                         text_color=COR_MENU_TEXTO_ATIVO, anchor="w", height=18).pack(anchor="w")
            ctk.CTkLabel(textos, text="Serviços e Pinturas", font=(FONTE_PADRAO, 11),
                         text_color=COR_MENU_TEXTO, anchor="w", height=16).pack(anchor="w")

            ctk.CTkLabel(sidebar, text="MÓDULOS", font=(FONTE_PADRAO, 10, "bold"),
                         text_color=COR_MENU_TEXTO, anchor="w").pack(fill="x", padx=24, pady=(0, 4))

            self.botoes_menu = {}
            self._icones_menu = {}
            self._badges_menu = {}
            for chave, rotulo, *_ in SECOES:
                self._icones_menu[chave] = (icone_menu(chave), icone_menu_ativo(chave))
                btn = ctk.CTkButton(
                    sidebar, text=rotulo, image=self._icones_menu[chave][0], compound="left",
                    anchor="w", height=42, corner_radius=9,
                    font=(FONTE_PADRAO, 13), fg_color="transparent",
                    hover_color=COR_MENU_HOVER, text_color=COR_MENU_TEXTO,
                    command=lambda c=chave: self.mostrar_secao(c)
                )
                btn.pack(fill="x", padx=12, pady=2)
                self.botoes_menu[chave] = btn
            self._definir_badge_menu("holerites", "novo")
            self._definir_badge_menu("pgr_beta", "beta")
            self._definir_badge_menu("pcmso_beta", "beta")

            # Rodapé do menu: pasta de destino + Dia/Noite
            rodape = ctk.CTkFrame(sidebar, fg_color="transparent")
            rodape.pack(side="bottom", fill="x", padx=14, pady=16)
            ctk.CTkFrame(rodape, height=1, fg_color=COR_MENU_HOVER).pack(fill="x", pady=(0, 12))

            ctk.CTkLabel(rodape, text="Pasta de destino", font=(FONTE_PADRAO, 11),
                         text_color=COR_MENU_TEXTO, anchor="w").pack(fill="x", padx=4)
            self.lbl_saida_global = ctk.CTkButton(
                rodape, text=self._texto_pasta_saida(), anchor="w", height=30, corner_radius=8,
                font=(FONTE_PADRAO, 12), fg_color="transparent", hover_color=COR_MENU_HOVER,
                text_color=COR_MENU_TEXTO_ATIVO, command=self._escolher_pasta_saida
            )
            self.lbl_saida_global.pack(fill="x", pady=(0, 10))

            self._criar_area_atualizacao(rodape)

            self.seletor_tema = ctk.CTkSegmentedButton(
                rodape, values=["Dia", "Noite"], height=32, corner_radius=8,
                font=(FONTE_PADRAO, 12, "bold"), fg_color=COR_MENU_HOVER,
                selected_color=COR_PRIMARIA, selected_hover_color=COR_PRIMARIA_HOVER,
                unselected_color=COR_MENU_HOVER, unselected_hover_color=COR_MENU_HOVER,
                text_color=COR_MENU_TEXTO_ATIVO, command=self._alternar_tema
            )
            self.seletor_tema.set("Dia" if TEMA_INICIAL == "Light" else "Noite")
            self.seletor_tema.pack(fill="x")

            # Área de conteúdo: cabeçalho fixo + seção + barra de tarefa
            direita = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
            direita.grid(row=0, column=1, sticky="nsew")
            direita.grid_columnconfigure(0, weight=1)
            direita.grid_rowconfigure(1, weight=1)

            cab = ctk.CTkFrame(direita, height=68, corner_radius=0, fg_color=COR_CARD,
                               border_width=0)
            cab.grid(row=0, column=0, sticky="ew")
            cab.pack_propagate(False)
            ctk.CTkFrame(direita, height=1, corner_radius=0, fg_color=COR_BORDA).grid(row=0, column=0, sticky="sew")

            titulos = ctk.CTkFrame(cab, fg_color="transparent")
            titulos.pack(side="left", padx=28)
            self.lbl_trilha_secao = ctk.CTkLabel(
                titulos, text="", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w", height=16
            )
            self.lbl_trilha_secao.pack(anchor="w")
            self.lbl_titulo_secao = ctk.CTkLabel(
                titulos, text="", font=(FONTE_PADRAO, 19, "bold"), text_color=COR_TEXTO_PRINCIPAL, anchor="w", height=26
            )
            self.lbl_titulo_secao.pack(anchor="w")

            self.btn_acao_secao = ctk.CTkButton(
                cab, text="", height=38, corner_radius=10, font=(FONTE_PADRAO, 13, "bold"),
                fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER, text_color="#ffffff",
                command=self._acao_principal_secao
            )
            self.lbl_dica_busca = ctk.CTkLabel(
                cab, text="Ctrl+K para buscar", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE
            )

            conteudo = ctk.CTkFrame(direita, fg_color="transparent")
            conteudo.grid(row=1, column=0, sticky="nsew", padx=24, pady=(18, 18))
            conteudo.grid_columnconfigure(0, weight=1)
            conteudo.grid_rowconfigure(1, weight=1)

            self.lbl_sub_secao = ctk.CTkLabel(
                conteudo, text="", font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_SUAVE, anchor="w"
            )
            self.lbl_sub_secao.grid(row=0, column=0, sticky="ew", pady=(0, 10))

            self.frames_secao = {}
            for chave, *_ in SECOES:
                frame = ctk.CTkFrame(
                    conteudo, fg_color=COR_CARD, border_width=1,
                    border_color=COR_BORDA, corner_radius=12
                )
                self.frames_secao[chave] = frame
            self.tab_inicio = self.frames_secao["inicio"]
            self.tab_sst = self.frames_secao["sst"]
            self.tab_epi = self.frames_secao["epi"]
            self.tab_dp = self.frames_secao["dp"]
            self.tab_holerites = self.frames_secao["holerites"]
            self.tab_recibos = self.frames_secao["recibos"]
            self._area_conteudo = conteudo
            self._criar_barra_tarefa(conteudo)

            self.bind_all("<Control-k>", self._focar_busca_secao)
            self.bind_all("<Control-K>", self._focar_busca_secao)

            self._setup_aba_sst()
            self._setup_aba_epi()
            self._setup_aba_dp()
            self._setup_aba_holerites()
            self._setup_aba_programas()
            self._setup_aba_pgr_beta()
            self._setup_aba_pcmso_beta()
            self._setup_aba_inicio()

            self._secao_atual = None
            self.mostrar_secao("inicio")

        def mostrar_secao(self, chave: str):
            if chave == self._secao_atual:
                return
            if self._secao_atual:
                self.frames_secao[self._secao_atual].grid_forget()
            self.frames_secao[chave].grid(row=1, column=0, sticky="nsew")
            for c, btn in self.botoes_menu.items():
                ativo = c == chave
                btn.configure(
                    fg_color=COR_PRIMARIA if ativo else "transparent",
                    hover_color=COR_PRIMARIA_HOVER if ativo else COR_MENU_HOVER,
                    text_color=COR_MENU_TEXTO_ATIVO if ativo else COR_MENU_TEXTO,
                    font=(FONTE_PADRAO, 13, "bold" if ativo else "normal"),
                    image=self._icones_menu[c][1 if ativo else 0],
                )
            _, _, titulo, sub, grupo = next(s for s in SECOES if s[0] == chave)
            self.lbl_trilha_secao.configure(text=grupo if grupo == titulo else f"{grupo}  /  {titulo}")
            self.lbl_titulo_secao.configure(text=titulo)
            self.lbl_sub_secao.configure(text=sub)
            self._secao_atual = chave

            acao = self._acoes_secao().get(chave)
            self.btn_acao_secao.pack_forget()
            self.lbl_dica_busca.pack_forget()
            if acao:
                self.btn_acao_secao.configure(text=acao[0])
                self.btn_acao_secao.pack(side="right", padx=28)
            if self._entrada_busca_secao(chave) is not None:
                self.lbl_dica_busca.pack(side="right", padx=(0, 4 if acao else 28))
            if chave == "inicio":
                self._atualizar_inicio()

        def _acoes_secao(self) -> dict:
            return {
                "sst": ("Gerar documentos", self._gerar_documento_sst),
                "epi": ("Gerar fichas", self._gerar_epis),
                "dp": ("Gerar documento da aba", self._gerar_dp_aba_atual),
                "holerites": ("Abrir PDF", self._hol_escolher_pdf),
                "recibos": ("Gerar documento da aba", self._gerar_recibos_aba_atual),
                "pgr": ("Gerar documento", lambda: self._prog_dialogo_gerar("PGR")),
                "pcmso": ("Gerar documento", lambda: self._prog_dialogo_gerar("PCMSO")),
                "pgr_beta": ("Gerar PDF de teste", self._beta_gerar),
                "pcmso_beta": ("Gerar PDF para o médico", self._cb_gerar),
            }

        def _acao_principal_secao(self):
            acao = self._acoes_secao().get(self._secao_atual)
            if acao:
                acao[1]()

        def _gerar_dp_aba_atual(self):
            aba = self.sub_tabview_dp.get()
            {
                "Folha de Ponto": self._gerar_ponto,
                "Declaração VR/VT": self._gerar_vrvt,
                "Relação Alocados": self._gerar_relacao_alocados,
                "⚡ Gerar em Lote": self._gerar_lote,
                "📥 Marcar por PDF": self._aloc_salvar,
            }.get(aba, self._gerar_ponto)()

        def _gerar_recibos_aba_atual(self):
            if self.sub_tabview_rec.get() == "Comprovante Pix":
                self._gerar_pix()
            else:
                self._gerar_recibo()

        def _entrada_busca_secao(self, chave):
            nome = {"epi": "entry_busca_epi", "dp": "entry_busca_dp", "holerites": "entry_busca_hol"}.get(chave)
            return getattr(self, nome, None) if nome else None

        def _focar_busca_secao(self, event=None):
            entrada = self._entrada_busca_secao(self._secao_atual)
            if entrada is not None:
                if self._secao_atual == "dp":
                    try:
                        self.sub_tabview_dp.set("Folha de Ponto")
                    except Exception:
                        pass
                entrada.focus_set()
                try:
                    entrada.select_range(0, "end")
                except Exception:
                    pass
            return "break"

        def _definir_badge_menu(self, chave, texto):
            btn = self.botoes_menu[chave]
            badge = self._badges_menu.get(chave)
            if not texto:
                if badge:
                    badge.place_forget()
                return
            if badge is None:
                badge = ctk.CTkLabel(
                    btn, text="", height=18, corner_radius=9, fg_color=COR_MENU_HOVER,
                    text_color=COR_MENU_TEXTO_ATIVO, font=(FONTE_PADRAO, 10, "bold")
                )
                self._badges_menu[chave] = badge
            badge.configure(text=f" {texto} ")
            badge.place(relx=1.0, rely=0.5, x=-10, anchor="e")

        def _texto_pasta_saida(self) -> str:
            partes = os.path.normpath(self.pasta_saida).split(os.sep)
            curto = os.sep.join(partes[-2:]) if len(partes) > 2 else self.pasta_saida
            return f"…{os.sep}{curto}" if len(partes) > 2 else curto
        def _criar_estrutura_dados_sst(self) -> dict:
            base = {
                "nome": "", "cpf": "", "rg": "", "nascimento": "",
                "nacionalidade": "", "estado_civil": "", "cor": "",
                "mae": "", "pai": "", "endereco": "", "cidade": "", "estado": "",
                "admissao": "", "data_doc": "",
                "funcao": "Servente de Obras",
                "sal_servente": "", "sal_pintor": "", "sal_encarregado": ""
            }
            return {doc: dict(base) for doc in DOCS_SST_ORDEM}

        def _alternar_tema(self, escolha: str):
            modo = "Light" if escolha == "Dia" else "Dark"
            ctk.set_appearance_mode(modo)
            self._aplicar_estilo_calendario(modo)
            self._estilizar_tabela_holerites(modo)
            self._estilizar_tabela_programas(modo)
            try:
                with open("tema_config.txt", "w", encoding="utf-8") as f:
                    f.write(modo)
            except Exception:
                pass

        def _aplicar_estilo_calendario(self, modo: str):
            if not hasattr(self, "data_epi") or not self.data_epi:
                return
            try:
                if modo == "Light":
                    self.data_epi.configure(
                        background="#2563eb",
                        foreground="#ffffff",
                        headersbackground="#e2e8f0",
                        headersforeground="#1e293b",
                        normalbackground="#ffffff",
                        normalforeground="#1e293b",
                        weekendbackground="#f1f5f9",
                        weekendforeground="#475569",
                        selectbackground="#2563eb",
                        selectforeground="#ffffff"
                    )
                else:
                    self.data_epi.configure(
                        background="#27272a",
                        foreground="#e4e4e7",
                        headersbackground="#32323a",
                        headersforeground="#e4e4e7",
                        normalbackground="#1c1c21",
                        normalforeground="#e4e4e7",
                        weekendbackground="#242429",
                        weekendforeground="#a1a1aa",
                        selectbackground="#3b82f6",
                        selectforeground="#ffffff"
                    )
            except Exception:
                pass

        def _detectar_modelo_relacao_padrao(self, ignorar_escolhido: bool = False):
            """Modelo da Relação de Alocados: o que você escolheu por último (salvo em
            modelo_relacao_config.txt) ou, se nenhum, o padrão "Relação de funcionarios FJSP.docx"."""
            if not ignorar_escolhido:
                try:
                    with open("modelo_relacao_config.txt", "r", encoding="utf-8") as f:
                        escolhido = f.read().strip()
                    if escolhido and os.path.exists(escolhido):
                        return os.path.abspath(escolhido)
                except OSError:
                    pass
            candidatos = [
                os.path.join("modelos", "Relação de funcionarios FJSP.docx"),
                os.path.join("modelos", "modelo_relacao_alocados.docx"),
                os.path.join("modelos", "modelo_relacao.docx"),
            ]
            for caminho in candidatos:
                if os.path.exists(caminho):
                    return os.path.abspath(caminho)
            # Acha o arquivo mesmo se o nome veio com acento estragado (ex.: "Rela├º├úo ... FJSP.docx").
            try:
                for nome in sorted(os.listdir("modelos")):
                    n = nome.lower()
                    if n.endswith(".docx") and not n.startswith("~$") and ("fjsp" in n or ("rela" in n and "func" in n)):
                        return os.path.abspath(os.path.join("modelos", nome))
            except OSError:
                pass
            return ""

        def _escolher_pasta_saida(self):
            pasta = filedialog.askdirectory(title="Selecione a pasta onde os arquivos serão salvos")
            if pasta:
                self.pasta_saida = os.path.abspath(pasta)
                self.lbl_saida_global.configure(text=self._texto_pasta_saida())

        # =========================================================================
        # MÁSCARA DE DINHEIRO AUTOMÁTICA
        # =========================================================================
        def _mascara_moeda(self, event):
            if event.keysym in ['Tab', 'Left', 'Right', 'Up', 'Down', 'Shift_L', 'Shift_R', 'Control_L', 'Control_R', 'Alt_L', 'Alt_R']:
                return

            entry = event.widget
            texto = re.sub(r'\D', '', entry.get())

            entry.delete(0, 'end')
            if not texto:
                return

            valor_float = int(texto) / 100
            formatado = f"{valor_float:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            entry.insert(0, formatado)

        # =========================================================================
        # FUNÇÃO DE FORMATAÇÃO (Datas Limpas e CPF com Zeros)
        # =========================================================================
        def _formatar_valor_celula(self, chave, valor):
            if pd.isna(valor) or str(valor).lower() == 'nan' or str(valor).strip() == "":
                return ""

            if isinstance(valor, float) and valor.is_integer():
                valor_str = str(int(valor))
            else:
                valor_str = str(valor).strip()

            chave_lower = chave.lower()

            if "data" in chave_lower or "nascimento" in chave_lower or "admissao" in chave_lower or "nr" in chave_lower:
                data_limpa = valor_str.split(" ")[0]
                try:
                    dt = datetime.strptime(data_limpa, "%Y-%m-%d")
                    return dt.strftime("%d/%m/%Y")
                except ValueError:
                    try:
                        dt = datetime.strptime(data_limpa, "%d/%m/%Y")
                        return dt.strftime("%d/%m/%Y")
                    except ValueError:
                        return data_limpa

            if chave_lower == "cpf":
                digitos = re.sub(r"\D", "", valor_str).zfill(11)
                if len(digitos) == 11:
                    return f"{digitos[:3]}.{digitos[3:6]}.{digitos[6:9]}-{digitos[9:]}"
                return valor_str

            return valor_str


    if __name__ == "__main__":
        app = SistemaUnificadoApp()
        app.mainloop()

except Exception:
    erro_formatado = traceback.format_exc()
    logging.error(f"Erro Fatal ao iniciar o sistema:\n{erro_formatado}")
    try:
        from tkinter import messagebox as _mb
        _mb.showerror("Erro fatal", f"O sistema não pôde abrir.\nDetalhes em erros_sistema.log\n\n{erro_formatado[-800:]}")
    except Exception:
        print(erro_formatado)
