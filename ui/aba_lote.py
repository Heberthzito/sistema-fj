"""Depto Pessoal > Gerar em Lote.

Listas salvas por empresa/obra: marca uma ou várias e gera de uma vez a Folha
de Ponto, a Declaração VR/VT, a Relação de Alocados e os Holerites (páginas do
PDF aberto na seção Holerites) de cada uma, já com o nome
"Documento - EMPRESA - MÊS" dentro de saidas/<MÊS ANO>/.
"""
import os
import calendar
from datetime import datetime

import customtkinter as ctk
from tkinter import messagebox

from core.docx_handler import ManipuladorDocx
from core.gerador_ponto import GeradorFolhaPonto
from core.listas_empresas import (
    GerenciadorListas, MESES_PT, nome_arquivo, caminho_sem_sobrescrever, normalizar_nome,
    paginas_dos_holerites
)
from core import holerites as holerites_core
from ui.tema import *  # noqa: F401,F403

DOC_PONTO = "Folha de Ponto"
DOC_VRVT = "Declaração VR e VT"
DOC_RELACAO = "Relação de Alocados"
DOC_HOLERITES = "Holerites"


class AbaLoteMixin:
    # ------------------------------------------------------------------ tela
    def _setup_subaba_lote(self, parent):
        self.listas_empresas = self._obter_listas_empresas()
        self.vars_listas_lote = {}

        # 1. Listas salvas
        card_listas = ctk.CTkFrame(parent, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=10)
        card_listas.pack(fill="both", expand=True, padx=10, pady=(10, 6))

        topo = ctk.CTkFrame(card_listas, fg_color="transparent")
        topo.pack(fill="x", padx=14, pady=(10, 2))
        ctk.CTkLabel(topo, text="1. Empresas / listas salvas", font=(FONTE_PADRAO, 14, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(side="left")
        ctk.CTkButton(topo, text="✅ Todas", width=80, height=28, fg_color=COR_SECUNDARIA,
                      hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      font=(FONTE_PADRAO, 11, "bold"), corner_radius=8,
                      command=lambda: self._marcar_listas_lote(True)).pack(side="right", padx=(4, 0))
        ctk.CTkButton(topo, text="❌ Nenhuma", width=90, height=28, fg_color=COR_SECUNDARIA,
                      hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      font=(FONTE_PADRAO, 11, "bold"), corner_radius=8,
                      command=lambda: self._marcar_listas_lote(False)).pack(side="right", padx=4)

        self.scroll_listas_lote = ctk.CTkScrollableFrame(card_listas, height=170, fg_color=COR_FUNDO,
                                                          border_width=1, border_color=COR_BORDA, corner_radius=8)
        self.scroll_listas_lote.pack(fill="both", expand=True, padx=14, pady=6)

        salvar = ctk.CTkFrame(card_listas, fg_color="transparent")
        salvar.pack(fill="x", padx=14, pady=(2, 4))
        self.entry_nome_lista_lote = ctk.CTkEntry(
            salvar, height=32, corner_radius=8, border_color=COR_BORDA, fg_color=COR_INPUT,
            text_color=COR_TEXTO_PRINCIPAL, placeholder_text_color=COR_TEXTO_SUAVE, font=(FONTE_PADRAO, 12),
            placeholder_text="Nome da empresa / obra (ex: INCORPORACAO R78 SERRA DOURADA)"
        )
        self.entry_nome_lista_lote.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ctk.CTkButton(salvar, text="💾 Salvar marcados como lista", height=32, width=220,
                      fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER, text_color="#ffffff",
                      font=(FONTE_PADRAO, 12, "bold"), corner_radius=8,
                      command=self._salvar_lista_lote).pack(side="left")
        ctk.CTkLabel(card_listas,
                     text="Marque os funcionários na aba 'Folha de Ponto', digite o nome da empresa e salve. "
                          "Para atualizar uma lista, salve de novo com o mesmo nome.",
                     font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w", justify="left",
                     wraplength=820).pack(fill="x", padx=14, pady=(0, 10))

        # 2. O que gerar
        card_gerar = ctk.CTkFrame(parent, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=10)
        card_gerar.pack(fill="x", padx=10, pady=(0, 8))
        ctk.CTkLabel(card_gerar, text="2. Documentos e mês", font=(FONTE_PADRAO, 14, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(anchor="w", padx=14, pady=(10, 4))

        linha_docs = ctk.CTkFrame(card_gerar, fg_color="transparent")
        linha_docs.pack(fill="x", padx=14, pady=2)
        self.vars_docs_lote = {}
        for doc in (DOC_PONTO, DOC_VRVT, DOC_RELACAO, DOC_HOLERITES):
            var = ctk.BooleanVar(value=True)
            ctk.CTkCheckBox(linha_docs, text={DOC_RELACAO: f"{DOC_RELACAO} (PDF)", DOC_HOLERITES: f"{DOC_HOLERITES} (Word)"}.get(doc, doc), variable=var,
                            fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER, border_color=COR_BORDA,
                            text_color=COR_TEXTO_PRINCIPAL, font=(FONTE_PADRAO, 12), corner_radius=6
                            ).pack(side="left", padx=(0, 18))
            self.vars_docs_lote[doc] = var

        linha_hol = ctk.CTkFrame(card_gerar, fg_color="transparent")
        linha_hol.pack(fill="x", padx=14, pady=(6, 0))
        ctk.CTkButton(linha_hol, text="📄 Abrir PDF dos holerites do mês", height=28, width=230,
                      fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      font=(FONTE_PADRAO, 11, "bold"), corner_radius=8,
                      command=self._abrir_pdf_holerites_lote).pack(side="left")
        self.lbl_hol_lote = ctk.CTkLabel(linha_hol, text="", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE)
        self.lbl_hol_lote.pack(side="left", padx=10)

        linha_mes = ctk.CTkFrame(card_gerar, fg_color="transparent")
        linha_mes.pack(fill="x", padx=14, pady=(8, 4))
        estilo_combo = dict(corner_radius=8, border_color=COR_BORDA, fg_color=COR_INPUT,
                            text_color=COR_TEXTO_PRINCIPAL, dropdown_fg_color=COR_CARD,
                            dropdown_text_color=COR_TEXTO_PRINCIPAL, dropdown_hover_color=COR_SECUNDARIA,
                            button_color=COR_PRIMARIA, button_hover_color=COR_PRIMARIA_HOVER)
        hoje = datetime.now()
        ctk.CTkLabel(linha_mes, text="Mês Ref:", font=(FONTE_PADRAO, 12, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=(0, 6))
        self.combo_mes_lote = ctk.CTkComboBox(linha_mes, values=[MESES_PT[i] for i in range(1, 13)], width=140,
                                              command=lambda _=None: self._atualizar_info_lote(), **estilo_combo)
        self.combo_mes_lote.set(MESES_PT[hoje.month])
        self.combo_mes_lote.pack(side="left")
        ctk.CTkLabel(linha_mes, text="Ano:", font=(FONTE_PADRAO, 12, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=(14, 6))
        self.combo_ano_lote = ctk.CTkComboBox(linha_mes, values=[str(a) for a in range(hoje.year - 2, hoje.year + 2)],
                                              width=90, command=lambda _=None: self._atualizar_info_lote(),
                                              **estilo_combo)
        self.combo_ano_lote.set(str(hoje.year))
        self.combo_ano_lote.pack(side="left")

        ctk.CTkButton(linha_mes, text="⚡ Gerar tudo das empresas marcadas", height=38, width=300,
                      fg_color=COR_SUCESSO, hover_color=COR_SUCESSO_HOVER, text_color="#ffffff",
                      font=(FONTE_PADRAO, 13, "bold"), corner_radius=8,
                      command=self._gerar_lote).pack(side="right")

        self.lbl_info_lote = ctk.CTkLabel(card_gerar, text="", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE,
                                          anchor="w", justify="left", wraplength=820)
        self.lbl_info_lote.pack(fill="x", padx=14, pady=(4, 10))

        self._renderizar_listas_lote()

    # --------------------------------------------------------------- helpers
    def _obter_listas_empresas(self) -> GerenciadorListas:
        """Uma só instância para DP, Marcar por PDF e Ficha de EPI."""
        if getattr(self, "listas_empresas", None) is None:
            self.listas_empresas = GerenciadorListas()
        return self.listas_empresas

    def _mes_lote(self) -> int:
        texto = self.combo_mes_lote.get().strip().upper()
        for num, nome in MESES_PT.items():
            if normalizar_nome(nome) == normalizar_nome(texto):
                return num
        try:
            return max(1, min(12, int(texto)))
        except ValueError:
            return datetime.now().month

    def _ano_lote(self) -> int:
        try:
            return int(self.combo_ano_lote.get())
        except ValueError:
            return datetime.now().year

    def _pasta_lote(self) -> str:
        return os.path.join(self.pasta_saida, f"{MESES_PT[self._mes_lote()]} {self._ano_lote()}")

    def _abrir_pdf_holerites_lote(self):
        if getattr(self, "_hol_lendo", False):
            messagebox.showinfo("Aguarde", "Ainda estou lendo o PDF de holerites.")
            return
        self._hol_escolher_pdf()
        self._atualizar_info_lote()

    def _atualizar_info_lote(self):
        if not hasattr(self, "lbl_info_lote"):
            return
        if hasattr(self, "lbl_hol_lote"):
            if getattr(self, "_hol_lendo", False):
                txt, cor = "Lendo o PDF de holerites...", COR_TEXTO_SUAVE
            elif getattr(self, "hol_pdf_bytes", None) and getattr(self, "hol_registros", None):
                txt = f"✅ {self.hol_pdf_nome}: {len(self.hol_registros)} holerite(s) lido(s)"
                cor = COR_VERDE_TEXTO
            else:
                txt, cor = "Nenhum PDF de holerites aberto (ou abra pela seção Holerites).", COR_ALERTA_TEXTO
            self.lbl_hol_lote.configure(text=txt, text_color=cor)
        mes = self._mes_lote()
        exemplo = nome_arquivo(DOC_PONTO, "EMPRESA", mes, ".docx")
        marcadas = sum(1 for v in self.vars_listas_lote.values() if v.get())
        self.lbl_info_lote.configure(
            text=f"{marcadas} empresa(s) marcada(s). Os arquivos vão para: {self._pasta_lote()}\n"
                 f"Nome dos arquivos: {exemplo}"
        )

    def _renderizar_listas_lote(self):
        for w in self.scroll_listas_lote.winfo_children():
            w.destroy()
        marcadas_antes = {n for n, v in self.vars_listas_lote.items() if v.get()}
        self.vars_listas_lote = {}

        nomes = self.listas_empresas.nomes()
        if not nomes:
            ctk.CTkLabel(self.scroll_listas_lote,
                         text="Nenhuma lista salva ainda. Salve a primeira usando o campo abaixo.",
                         font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_SUAVE).pack(pady=14)
        for nome in nomes:
            linha = ctk.CTkFrame(self.scroll_listas_lote, fg_color="transparent")
            linha.pack(fill="x", padx=6, pady=3)
            var = ctk.BooleanVar(value=nome in marcadas_antes)
            qtd = self.listas_empresas.quantidade(nome)
            ctk.CTkCheckBox(linha, text=f"{nome}  ({qtd} func.)", variable=var,
                            fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER, border_color=COR_BORDA,
                            text_color=COR_TEXTO_PRINCIPAL, font=(FONTE_PADRAO, 12), corner_radius=6,
                            command=self._atualizar_info_lote).pack(side="left")
            ctk.CTkButton(linha, text="🗑", width=34, height=26, fg_color=COR_SECUNDARIA,
                          hover_color=COR_SECUNDARIA_HOVER, text_color=COR_ERRO_TEXTO, corner_radius=6,
                          command=lambda n=nome: self._excluir_lista_lote(n)).pack(side="right", padx=(4, 0))
            ctk.CTkButton(linha, text="Marcar na Folha de Ponto", width=170, height=26, fg_color=COR_SECUNDARIA,
                          hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                          font=(FONTE_PADRAO, 11), corner_radius=6,
                          command=lambda n=nome: self._aplicar_lista_na_selecao_dp(n)).pack(side="right", padx=4)
            self.vars_listas_lote[nome] = var
        self._atualizar_info_lote()

    def _marcar_listas_lote(self, valor: bool):
        for var in self.vars_listas_lote.values():
            var.set(valor)
        self._atualizar_info_lote()

    # ---------------------------------------------------------------- ações
    def _salvar_lista_lote(self):
        nome = self.entry_nome_lista_lote.get().strip()
        if not nome:
            messagebox.showwarning("Aviso", "Digite o nome da empresa / obra para salvar a lista.")
            return
        selecionados = self._obter_funcionarios_dp_selecionados() if self.itens_dp else []
        if not selecionados:
            messagebox.showwarning("Aviso", "Marque os funcionários dessa empresa na aba 'Folha de Ponto' primeiro.")
            return
        existe = any(normalizar_nome(n) == normalizar_nome(nome) for n in self.listas_empresas.nomes())
        if existe and not messagebox.askyesno(
                "Atualizar lista", f"Já existe a lista '{nome}'.\nSubstituir pelos {len(selecionados)} marcados agora?"):
            return
        try:
            nome_salvo = self.listas_empresas.salvar(nome, selecionados)
        except Exception as e:
            messagebox.showerror("Erro", f"Não consegui salvar a lista:\n{e}")
            return
        self.entry_nome_lista_lote.delete(0, "end")
        self._renderizar_listas_lote()
        if hasattr(self, "_epi_render_empresas"):
            self._epi_render_empresas()
        if nome_salvo in self.vars_listas_lote:
            self.vars_listas_lote[nome_salvo].set(True)
            self._atualizar_info_lote()
        self.registrar_atividade(f"Lista salva: {nome_salvo} ({len(selecionados)} func.)")

    def _excluir_lista_lote(self, nome: str):
        if messagebox.askyesno("Excluir lista", f"Excluir a lista '{nome}'?\n(Os funcionários não são apagados da planilha.)"):
            self.listas_empresas.excluir(nome)
            self._renderizar_listas_lote()
            if hasattr(self, "_epi_render_empresas"):
                self._epi_render_empresas()

    def _aplicar_lista_na_selecao_dp(self, nome: str):
        """Marca na Folha de Ponto só os funcionários dessa lista (e preenche a empresa da Relação)."""
        funcs, _ = self.listas_empresas.montar_funcionarios(nome, self.funcionarios_dp)
        if not self.itens_dp:
            self.carregar_funcionarios_dp(funcs, f"Lista: {nome}")
        else:
            alvo = {normalizar_nome(f.get("nome", "")) for f in funcs}
            presentes = set()
            for item in self.itens_dp:
                chave = normalizar_nome(item["nome"])
                item["var"].set(chave in alvo)
                presentes.add(chave)
            faltando = [f for f in funcs if normalizar_nome(f.get("nome", "")) not in presentes]
            if faltando:
                self.carregar_funcionarios_dp(list(self.funcionarios_dp) + faltando, self.lbl_excel_dp.cget("text"))
                for item in self.itens_dp:
                    item["var"].set(normalizar_nome(item["nome"]) in alvo)
            self._filtrar_lista_dp()
            self._atualizar_contagem_selecionados_dp()
        if hasattr(self, "entry_empresa_relacao"):
            self.entry_empresa_relacao.delete(0, "end")
            self.entry_empresa_relacao.insert(0, nome)
        self.sub_tabview_dp.set("Folha de Ponto")

    def _gerar_lote(self):
        listas = [n for n, v in self.vars_listas_lote.items() if v.get()]
        docs = [d for d, v in self.vars_docs_lote.items() if v.get()]
        if not listas:
            messagebox.showwarning("Aviso", "Marque ao menos uma empresa / lista.")
            return
        if not docs:
            messagebox.showwarning("Aviso", "Marque ao menos um documento para gerar.")
            return

        ano, mes = self._ano_lote(), self._mes_lote()
        pasta = self._pasta_lote()
        modelo_ponto = os.path.join("modelos", "modelo_folha.docx")
        modelo_vrvt = os.path.join("modelos", "modelo_vrvt.docx")
        modelo_relacao = self.modelo_relacao_path or self._detectar_modelo_relacao_padrao()

        if DOC_RELACAO in docs and (not modelo_relacao or not os.path.exists(modelo_relacao)):
            if not messagebox.askyesno(
                    "Modelo da Relação", "Não achei o modelo da Relação de Alocados.\n"
                    "Continuar gerando só os outros documentos?"):
                return
            docs.remove(DOC_RELACAO)
            if not docs:
                return

        hol_bytes = getattr(self, "hol_pdf_bytes", None)
        hol_regs = list(getattr(self, "hol_registros", []) or [])
        if DOC_HOLERITES in docs and (getattr(self, "_hol_lendo", False) or not hol_bytes or not hol_regs):
            motivo = ("O PDF de holerites ainda está sendo lido." if getattr(self, "_hol_lendo", False)
                      else "Nenhum PDF de holerites foi aberto.")
            if not messagebox.askyesno("Holerites", f"{motivo}\nContinuar gerando só os outros documentos?\n\n"
                                       "(Para incluir os holerites, clique em 'Abrir PDF dos holerites do mês'.)"):
                return
            docs.remove(DOC_HOLERITES)
            if not docs:
                return

        # Data da relação: a que estiver na aba Relação; se for de outro mês, usa o último dia do mês escolhido.
        data_rel = ""
        if hasattr(self, "entry_data_relacao"):
            data_rel = self.entry_data_relacao.get().strip()
        try:
            dt = datetime.strptime(data_rel, "%d/%m/%Y")
            if (dt.year, dt.month) != (ano, mes):
                raise ValueError
        except ValueError:
            hoje = datetime.now()
            dia = hoje.day if (hoje.year, hoje.month) == (ano, mes) else calendar.monthrange(ano, mes)[1]
            data_rel = f"{dia:02d}/{mes:02d}/{ano}"

        # Monta os funcionários de cada lista agora (na thread principal).
        trabalhos = []
        avisos = []
        for nome in listas:
            funcs, sem_dados = self.listas_empresas.montar_funcionarios(nome, self.funcionarios_dp)
            if not funcs:
                avisos.append(f"{nome}: lista vazia, pulei.")
                continue
            if sem_dados:
                avisos.append(f"{nome}: {len(sem_dados)} nome(s) não estão na planilha importada "
                              f"(usei os dados salvos, sem faltas): {', '.join(sem_dados[:3])}"
                              f"{'...' if len(sem_dados) > 3 else ''}")
            trabalhos.append((nome, funcs))

        total = len(trabalhos) * len(docs)
        if not total:
            messagebox.showwarning("Aviso", "\n".join(avisos) or "Nada para gerar.")
            return

        def tarefa(progresso):
            os.makedirs(pasta, exist_ok=True)
            gerados, erros = [], []
            passo = 0
            for empresa, funcs in trabalhos:
                for doc in docs:
                    progresso(passo, total, f"{doc} - {empresa}")
                    try:
                        if doc == DOC_PONTO:
                            destino = caminho_sem_sobrescrever(os.path.join(pasta, nome_arquivo(doc, empresa, mes, ".docx")))
                            gerador = GeradorFolhaPonto(ano=ano, mes=mes, empresa_filtro="",
                                                        modelo_path=modelo_ponto, pasta_saida=pasta)
                            gerador.executar(funcs, lambda a, t, e=empresa: progresso(
                                passo, total, f"{DOC_PONTO} - {e}: {a}/{t}"), nome_arquivo=os.path.basename(destino))
                        elif doc == DOC_VRVT:
                            destino = caminho_sem_sobrescrever(os.path.join(pasta, nome_arquivo(doc, empresa, mes, ".docx")))
                            ManipuladorDocx.gerar_vrvt_docx(modelo_vrvt, destino, funcs, ano, mes)
                        elif doc == DOC_HOLERITES:
                            paginas, sem_hol = paginas_dos_holerites(hol_regs, funcs)
                            if sem_hol:
                                erros.append(f"{doc} - {empresa}: não achei no PDF: {', '.join(sem_hol)}")
                            if not paginas:
                                passo += 1
                                continue
                            # Só os holerites dessa lista, já convertidos para Word.
                            destino = caminho_sem_sobrescrever(os.path.join(pasta, nome_arquivo(doc, empresa, mes, ".docx")))
                            destino = holerites_core.salvar_holerites_word(hol_bytes, paginas, destino)
                        else:
                            destino = caminho_sem_sobrescrever(os.path.join(pasta, nome_arquivo(doc, empresa, mes, ".pdf")))
                            destino = ManipuladorDocx.gerar_relacao_alocados_docx(
                                modelo_path=modelo_relacao, destino_path=destino, funcionarios_selecionados=funcs,
                                data_str=data_rel, empresa_alocada=empresa)
                        gerados.append(os.path.basename(destino))
                    except Exception as e:
                        erros.append(f"{doc} - {empresa}: {e}")
                    passo += 1
                    progresso(passo, total, f"{doc} - {empresa}")

            linhas = [f"{len(gerados)} arquivo(s) gerado(s) em:\n{pasta}"]
            if avisos or erros:
                linhas.append("")
                linhas += [f"⚠️ {a}" for a in avisos + erros]
            nivel = "aviso" if erros else "info"
            atividade = f"Lote {MESES_PT[mes]}/{ano}: {len(trabalhos)} empresa(s), {len(gerados)} arquivo(s)"
            return (nivel, "\n".join(linhas), atividade)

        def abrir_pasta(_resultado):
            try:
                if os.name == "nt" and os.path.isdir(pasta):
                    os.startfile(pasta)  # noqa: S606 (abre o Explorer na pasta do lote)
            except Exception:
                pass

        self.executar_em_segundo_plano(f"Gerando lote de {MESES_PT[mes]}", tarefa,
                                       ao_concluir=abrir_pasta, usa_word=DOC_RELACAO in docs)
