"""Tela "PGR Beta": construtor do PGR por etapas, num rascunho separado do PGR oficial."""
import os
import threading
import tkinter as tk
from tkinter import messagebox

import customtkinter as ctk

from core import pgr_beta as beta
from core import programas_sst as prog
from core.programas_sst import data_br, data_iso, normalizar
from ui.aba_programas import OPCOES_CAPA, _abrir_arquivo
from ui.tema import *  # noqa: F401,F403

CORES_NIVEL = {"0": "#64748b", "1": "#16a34a", "2": "#ca8a04", "3": "#ea580c", "4": "#dc2626"}

CAMPOS_EMPRESA = [
    ("razao_social", "Razão social"), ("nome_fantasia", "Nome fantasia"),
    ("endereco", "Endereço"), ("complemento", "Complemento"), ("bairro", "Bairro"),
    ("cidade", "Cidade"), ("estado", "UF"), ("cep", "CEP"), ("telefone", "Telefone"), ("email", "E-mail"),
    ("cnae_principal", "CNAE principal"), ("atividade_principal", "Atividade principal"),
    ("cnae_secundario", "CNAEs secundários"), ("atividade_secundaria", "Atividades secundárias"),
    ("grau_risco", "Grau de risco (NR-04)"), ("responsavel", "Responsável pela empresa"),
]


class AbaPGRBetaMixin:
    # ------------------------------------------------------------------ estrutura
    def _setup_aba_pgr_beta(self):
        aba = self.frames_secao["pgr_beta"]
        self._beta = beta.carregar()
        self._beta_ui = {}
        self._beta_sel = {"funcao": None, "risco": None, "acao": None}
        ui = self._beta_ui

        faixa = ctk.CTkFrame(aba, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA, corner_radius=10)
        faixa.pack(fill="x", padx=14, pady=(14, 8))
        ctk.CTkLabel(faixa, text="BETA · Rascunho", width=130, height=30, corner_radius=15,
                     font=(FONTE_PADRAO, 12, "bold"), text_color="#ffffff", fg_color="#7c3aed").pack(
            side="left", padx=(12, 10), pady=10)
        ui["status"] = ctk.CTkLabel(faixa, text="", font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_PRINCIPAL,
                                    anchor="w", justify="left")
        ui["status"].pack(side="left", pady=10, fill="x", expand=True)

        def botao(pai, texto, cmd, principal=False, lado="left", largura=None):
            extra = {"width": largura} if largura else {}
            b = ctk.CTkButton(pai, text=texto, height=32, corner_radius=8, font=(FONTE_PADRAO, 12, "bold"), **extra,
                              fg_color=COR_PRIMARIA if principal else COR_SECUNDARIA,
                              hover_color=COR_PRIMARIA_HOVER if principal else COR_SECUNDARIA_HOVER,
                              text_color="#ffffff" if principal else COR_TEXTO_SECUNDARIA, command=cmd)
            b.pack(side=lado, padx=(0, 6))
            return b

        self._beta_botao = botao
        barra = ctk.CTkFrame(aba, fg_color="transparent")
        barra.pack(fill="x", padx=14, pady=(0, 8))
        botao(barra, "Começar do PGR atual", self._beta_do_pgr_atual)
        botao(barra, "Começar em branco", self._beta_em_branco)
        botao(barra, "Salvar rascunho", self._beta_salvar_tudo)
        botao(barra, "Gerar PDF de teste", self._beta_gerar, principal=True)
        ctk.CTkLabel(barra, text="O PGR oficial não é alterado por esta tela.", font=(FONTE_PADRAO, 11),
                     text_color=COR_TEXTO_SUAVE).pack(side="right")

        tabs = ctk.CTkTabview(aba, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA,
                              segmented_button_selected_color=COR_PRIMARIA,
                              segmented_button_selected_hover_color=COR_PRIMARIA_HOVER, corner_radius=10,
                              command=self._beta_trocou_etapa)
        tabs.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        ui["tabs"] = tabs
        self._beta_montar_identificacao(tabs.add("1. Identificação"))
        self._beta_montar_funcoes(tabs.add("2. Funções"))
        self._beta_montar_riscos(tabs.add("3. Riscos"))
        self._beta_montar_epis(tabs.add("4. EPIs e EPCs"))
        self._beta_montar_plano(tabs.add("5. Plano de ação"))
        self._beta_montar_revisao(tabs.add("6. Revisar e gerar"))
        self._beta_recarregar_tudo()

    # ------------------------------------------------------------------ helpers de formulário
    def _beta_rotulo(self, pai, texto, linha, col, **grid):
        ctk.CTkLabel(pai, text=texto, font=(FONTE_PADRAO, 11, "bold"), text_color=COR_TEXTO_SECUNDARIA,
                     anchor="w").grid(row=linha, column=col, sticky="w", padx=6, pady=(6, 0), **grid)

    def _beta_entrada(self, pai, linha, col, largura=None, colspan=1):
        e = ctk.CTkEntry(pai, height=30, fg_color=COR_INPUT, border_color=COR_BORDA, text_color=COR_TEXTO_PRINCIPAL,
                         width=largura or 140)
        e.grid(row=linha, column=col, columnspan=colspan, sticky="ew", padx=6)
        return e

    def _beta_combo(self, pai, valores, linha, col, colspan=1, comando=None, editavel=False):
        c = ctk.CTkComboBox(pai, values=valores, height=30, fg_color=COR_INPUT, border_color=COR_BORDA,
                            button_color=COR_SECUNDARIA, text_color=COR_TEXTO_PRINCIPAL,
                            state="normal" if editavel else "readonly", command=comando)
        c.grid(row=linha, column=col, columnspan=colspan, sticky="ew", padx=6)
        return c

    def _beta_texto(self, pai, linha, col, altura=60, colspan=1):
        t = ctk.CTkTextbox(pai, height=altura, fg_color=COR_INPUT, border_color=COR_BORDA, border_width=1,
                           text_color=COR_TEXTO_PRINCIPAL, wrap="word")
        t.grid(row=linha, column=col, columnspan=colspan, sticky="ew", padx=6)
        return t

    @staticmethod
    def _beta_set(w, valor):
        valor = "" if valor is None else str(valor)
        if isinstance(w, ctk.CTkTextbox):
            w.delete("1.0", "end")
            w.insert("1.0", valor)
        elif isinstance(w, ctk.CTkComboBox):
            w.configure(state="normal")
            w.set(valor)
            if getattr(w, "_beta_ro", True):
                w.configure(state="readonly")
        else:
            w.delete(0, "end")
            w.insert(0, valor)

    @staticmethod
    def _beta_get(w):
        if isinstance(w, ctk.CTkTextbox):
            return w.get("1.0", "end").strip()
        return (w.get() or "").strip()

    def _beta_lista_com_form(self, pai, colunas, largura_form=410):
        corpo = ctk.CTkFrame(pai, fg_color="transparent")
        corpo.pack(fill="both", expand=True)
        corpo.grid_columnconfigure(0, weight=1)
        corpo.grid_rowconfigure(0, weight=1)
        esq = ctk.CTkFrame(corpo, fg_color="transparent")
        esq.grid(row=0, column=0, sticky="nsew")
        tree, _ = self._prog_tree(esq, colunas)
        form = ctk.CTkScrollableFrame(corpo, width=largura_form, fg_color=COR_CARD, corner_radius=10,
                                      border_width=1, border_color=COR_BORDA)
        form.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        form.grid_columnconfigure((0, 1), weight=1)
        return tree, form, esq

    def _beta_exige(self):
        if self._beta is None:
            messagebox.showinfo("PGR Beta", "Comece um rascunho primeiro: 'Começar do PGR atual' ou "
                                            "'Começar em branco'.")
            return False
        return True

    def _beta_gravar(self, recarregar=True):
        beta.salvar(self._beta)
        if recarregar:
            self._beta_atualizar_status()

    # ------------------------------------------------------------------ início do rascunho
    def _beta_do_pgr_atual(self):
        dados = getattr(self, "prog_dados", None) or prog.carregar()
        novo = beta.do_pgr_atual(dados)
        if not novo:
            messagebox.showinfo("PGR Beta", "Ainda não há PGR importado. Use 'Começar em branco'.")
            return
        if self._beta and not messagebox.askyesno("PGR Beta", "Substituir o rascunho atual por uma cópia do PGR "
                                                              "oficial?\n(o PGR oficial não muda)"):
            return
        self._beta = novo
        self._beta_gravar()
        self._beta_recarregar_tudo()

    def _beta_em_branco(self):
        if self._beta and not messagebox.askyesno("PGR Beta", "Apagar o rascunho atual e começar em branco?"):
            return
        r = beta.vazio()
        dados = getattr(self, "prog_dados", None) or prog.carregar()
        v = prog.versao_atual(dados, "PGR") if dados else None
        if v:  # textos base (apresentação, critérios, matriz...) vêm do PGR atual
            r["dados"]["secoes"] = v["dados"].get("secoes", [])
        self._beta = r
        self._beta_gravar()
        self._beta_recarregar_tudo()

    def _beta_salvar_tudo(self):
        if not self._beta_exige():
            return
        if not self._beta_coletar_identificacao():
            return
        self._beta_gravar()
        self._beta_atualizar_revisao()
        messagebox.showinfo("PGR Beta", "Rascunho salvo.")

    def _beta_trocou_etapa(self):
        if self._beta is not None:
            self._beta_coletar_identificacao(silencioso=True)
        if self._beta_ui["tabs"].get().startswith("5"):
            self._beta_montar_meses()
            self._beta_atualizar_riscos_combo()
        if self._beta_ui["tabs"].get().startswith("3"):
            self._beta_montar_cargos()
        if self._beta_ui["tabs"].get().startswith("6"):
            self._beta_atualizar_revisao()

    def _beta_recarregar_tudo(self):
        self._beta_atualizar_status()
        self._beta_preencher_identificacao()
        self._beta_listar_funcoes()
        self._beta_montar_cargos()
        self._beta_listar_riscos()
        self._beta_listar_epis()
        self._beta_montar_meses()
        self._beta_atualizar_riscos_combo()
        self._beta_listar_plano()
        self._beta_atualizar_revisao()

    def _beta_atualizar_status(self):
        r = self._beta
        if r is None:
            txt = "Nenhum rascunho ainda. Comece pelo PGR atual (recomendado) ou em branco."
        else:
            d = r["dados"]
            txt = (f"Origem: {r.get('origem', '')}   ·   Emissão {data_br(r.get('emissao'))}   ·   "
                   f"Validade {data_br(r.get('validade'))}   ·   {len(d.get('funcoes', []))} funções, "
                   f"{len(d.get('riscos', []))} riscos, {len(d.get('plano_acao', []))} ações   ·   "
                   f"salvo em {data_br((r.get('atualizado_em') or '')[:10])} {(r.get('atualizado_em') or '')[11:]}")
        self._beta_ui["status"].configure(text=txt)

    # ------------------------------------------------------------------ 1. Identificação
    def _beta_montar_identificacao(self, aba):
        ui = self._beta_ui
        f = ctk.CTkScrollableFrame(aba, fg_color="transparent")
        f.pack(fill="both", expand=True)
        for c in range(4):
            f.grid_columnconfigure(c, weight=1)
        ui["ident"] = campos = {}

        self._beta_rotulo(f, "CNPJ", 0, 0)
        campos["cnpj"] = self._beta_entrada(f, 1, 0)
        ctk.CTkButton(f, text="Buscar na Receita", height=30, corner_radius=8, font=(FONTE_PADRAO, 11, "bold"),
                      fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER, text_color="#ffffff",
                      command=self._beta_buscar_cnpj).grid(row=1, column=1, sticky="w", padx=6)
        ui["cnpj_info"] = ctk.CTkLabel(f, text="Preenche razão social, endereço, CNAEs e grau de risco. "
                                               "Tudo continua editável.",
                                       font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w")
        ui["cnpj_info"].grid(row=1, column=2, columnspan=2, sticky="w", padx=6)

        linha = 2
        for i, (chave, rot) in enumerate(CAMPOS_EMPRESA):
            col = (i % 2) * 2
            if i % 2 == 0 and i:
                linha += 2
            self._beta_rotulo(f, rot, linha, col)
            campos[chave] = self._beta_entrada(f, linha + 1, col, colspan=2)
        linha += 2

        ctk.CTkLabel(f, text="Documento", font=(FONTE_PADRAO, 13, "bold"), text_color=COR_TEXTO_PRINCIPAL,
                     anchor="w").grid(row=linha, column=0, columnspan=4, sticky="w", padx=6, pady=(16, 0))
        linha += 1
        self._beta_rotulo(f, "Emissão (dd/mm/aaaa)", linha, 0)
        self._beta_rotulo(f, "Validade (dd/mm/aaaa)", linha, 1)
        self._beta_rotulo(f, "Nº de trabalhadores", linha, 2)
        campos["emissao"] = self._beta_entrada(f, linha + 1, 0)
        campos["validade"] = self._beta_entrada(f, linha + 1, 1)
        campos["trabalhadores"] = self._beta_entrada(f, linha + 1, 2)
        ctk.CTkButton(f, text="Validade = emissão + 1 ano", height=30, corner_radius=8, font=(FONTE_PADRAO, 11),
                      fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      command=self._beta_validade_auto).grid(row=linha + 1, column=3, sticky="w", padx=6)
        linha += 2
        self._beta_rotulo(f, "Tipos de serviço atendidos (PGR único da empresa, vale para todas as obras)",
                          linha, 0, columnspan=4)
        campos["tipos_servico"] = self._beta_texto(f, linha + 1, 0, altura=54, colspan=4)
        linha += 2

        ctk.CTkLabel(f, text="Responsável técnico", font=(FONTE_PADRAO, 13, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL, anchor="w").grid(row=linha, column=0, columnspan=4, sticky="w",
                                                                      padx=6, pady=(16, 0))
        linha += 1
        self._beta_rotulo(f, "Nome (escolha ou digite um novo)", linha, 0, columnspan=2)
        self._beta_rotulo(f, "Título", linha, 2)
        self._beta_rotulo(f, "Registro", linha, 3)
        campos["rt_nome"] = self._beta_combo(f, [], linha + 1, 0, colspan=2, comando=self._beta_escolheu_tecnico,
                                             editavel=True)
        campos["rt_nome"]._beta_ro = False
        campos["rt_titulo"] = self._beta_entrada(f, linha + 1, 2)
        campos["rt_registro"] = self._beta_entrada(f, linha + 1, 3)

    def _beta_preencher_identificacao(self):
        c = self._beta_ui["ident"]
        r = self._beta
        if r is None:
            for w in c.values():
                self._beta_set(w, "")
            return
        d = r["dados"]
        e = d.get("empresa", {})
        self._beta_set(c["cnpj"], e.get("cnpj", ""))
        for chave, _ in CAMPOS_EMPRESA:
            self._beta_set(c[chave], e.get(chave, ""))
        self._beta_set(c["emissao"], data_br(r.get("emissao")))
        self._beta_set(c["validade"], data_br(r.get("validade")))
        self._beta_set(c["trabalhadores"], d.get("trabalhadores", ""))
        self._beta_set(c["tipos_servico"], d.get("tipos_servico", ""))
        rt = d.get("responsavel_tecnico", {})
        c["rt_nome"].configure(values=[t.get("nome", "") for t in r.get("tecnicos", []) if t.get("nome")])
        self._beta_set(c["rt_nome"], rt.get("nome", ""))
        self._beta_set(c["rt_titulo"], rt.get("titulo", ""))
        self._beta_set(c["rt_registro"], rt.get("registro", ""))

    def _beta_escolheu_tecnico(self, nome):
        for t in (self._beta or {}).get("tecnicos", []):
            if t.get("nome") == nome:
                c = self._beta_ui["ident"]
                self._beta_set(c["rt_titulo"], t.get("titulo", ""))
                self._beta_set(c["rt_registro"], t.get("registro", ""))

    def _beta_validade_auto(self):
        c = self._beta_ui["ident"]
        try:
            em = data_iso(self._beta_get(c["emissao"]))
        except ValueError:
            messagebox.showwarning("PGR Beta", "Emissão inválida. Use dd/mm/aaaa.")
            return
        self._beta_set(c["validade"], data_br(beta.mais_um_ano(em)))

    def _beta_coletar_identificacao(self, silencioso=False):
        if self._beta is None:
            return False
        c = self._beta_ui["ident"]
        try:
            em = data_iso(self._beta_get(c["emissao"]))
            val = data_iso(self._beta_get(c["validade"]))
        except ValueError:
            if not silencioso:
                messagebox.showwarning("PGR Beta", "Emissão ou validade inválida. Use dd/mm/aaaa.")
            return False
        r = self._beta
        d = r["dados"]
        e = d.setdefault("empresa", {})
        e["cnpj"] = self._beta_get(c["cnpj"])
        for chave, _ in CAMPOS_EMPRESA:
            e[chave] = self._beta_get(c[chave])
        mudou_emissao = em and em != r.get("emissao")
        r["emissao"], r["validade"] = em, val
        d["trabalhadores"] = self._beta_get(c["trabalhadores"])
        d["tipos_servico"] = self._beta_get(c["tipos_servico"])
        rt = {"nome": self._beta_get(c["rt_nome"]), "titulo": self._beta_get(c["rt_titulo"]),
              "registro": self._beta_get(c["rt_registro"])}
        d["responsavel_tecnico"] = rt
        if rt["nome"]:
            tec = [t for t in r.get("tecnicos", []) if normalizar(t.get("nome", "")) != normalizar(rt["nome"])]
            r["tecnicos"] = [rt] + tec
        if mudou_emissao:  # cronograma acompanha a nova vigência (mesmo mês do ano)
            novos = beta.meses_vigencia(em)
            for a in d.get("plano_acao", []):
                marcados = {beta.mes_do_ano(m) for m in a.get("meses", [])}
                a["meses"] = [m for m in novos if beta.mes_do_ano(m) in marcados]
            self._beta_montar_meses()
            self._beta_listar_plano()
        beta.salvar(r)
        self._beta_atualizar_status()
        return True

    def _beta_buscar_cnpj(self):
        if not self._beta_exige():
            return
        c = self._beta_ui["ident"]
        cnpj = self._beta_get(c["cnpj"])
        self._beta_ui["cnpj_info"].configure(text="Consultando a Receita…", text_color=COR_TEXTO_SUAVE)

        def alvo():
            try:
                res = ("ok", beta.buscar_cnpj(cnpj))
            except Exception as e:
                res = ("erro", str(e))
            self.after(0, lambda: self._beta_cnpj_pronto(res))

        threading.Thread(target=alvo, daemon=True).start()

    def _beta_cnpj_pronto(self, res):
        info = self._beta_ui["cnpj_info"]
        if res[0] == "erro":
            info.configure(text=res[1], text_color="#dc2626")
            return
        dados = res[1]
        c = self._beta_ui["ident"]
        self._beta_set(c["cnpj"], dados["cnpj"])
        for chave, _ in CAMPOS_EMPRESA:
            if chave == "responsavel":
                continue
            if dados.get(chave) or chave != "grau_risco":
                self._beta_set(c[chave], dados.get(chave, ""))
        txt = f"Dados da Receita carregados. Situação: {dados.get('situacao') or '—'}."
        if not dados.get("grau_risco"):
            txt += " Grau de risco: confira na NR-04 (Quadro I) e preencha."
        info.configure(text=txt, text_color="#16a34a")
        self._beta_coletar_identificacao(silencioso=True)

    # ------------------------------------------------------------------ 2. Funções
    def _beta_montar_funcoes(self, aba):
        ui = self._beta_ui
        tree, form, esq = self._beta_lista_com_form(aba, [
            ("nome", "Função", 170, "w", False), ("setor", "Setor", 80, "w", False),
            ("qtd", "Qtde", 50, "center", False), ("desc", "Descrição", 200, "w", True)], largura_form=400)
        ui["tree_func"] = tree
        tree.bind("<<TreeviewSelect>>", lambda _e: self._beta_sel_funcao())
        lin = ctk.CTkFrame(esq, fg_color="transparent")
        lin.pack(fill="x", padx=4, pady=(4, 0))
        self._beta_botao(lin, "Puxar do cadastro de funcionários", self._beta_puxar_cargos)
        ui["func"] = c = {}
        self._beta_rotulo(form, "Função", 0, 0, columnspan=2)
        c["nome"] = self._beta_entrada(form, 1, 0, colspan=2)
        self._beta_rotulo(form, "Setor", 2, 0)
        self._beta_rotulo(form, "Quantidade", 2, 1)
        c["setor"] = self._beta_entrada(form, 3, 0)
        c["quantidade"] = self._beta_entrada(form, 3, 1)
        self._beta_rotulo(form, "Descrição das atividades", 4, 0, columnspan=2)
        c["descricao"] = self._beta_texto(form, 5, 0, altura=160, colspan=2)
        bt = ctk.CTkFrame(form, fg_color="transparent")
        bt.grid(row=6, column=0, columnspan=2, sticky="ew", padx=6, pady=12)
        self._beta_botao(bt, "Salvar função", self._beta_salvar_funcao, principal=True)
        self._beta_botao(bt, "Nova", self._beta_nova_funcao)
        self._beta_botao(bt, "Excluir", self._beta_excluir_funcao)

    def _beta_listar_funcoes(self):
        t = self._beta_ui["tree_func"]
        t.delete(*t.get_children())
        for i, f in enumerate((self._beta or {}).get("dados", {}).get("funcoes", [])):
            t.insert("", "end", iid=str(i), values=(f.get("nome", ""), f.get("setor", ""), f.get("quantidade", ""),
                                                   " ".join((f.get("descricao") or "").split())[:160]),
                     tags=("par",) if i % 2 else ())

    def _beta_sel_funcao(self):
        sel = self._beta_ui["tree_func"].selection()
        if not sel or self._beta is None:
            return
        i = int(sel[0])
        self._beta_sel["funcao"] = i
        f = self._beta["dados"]["funcoes"][i]
        for k, w in self._beta_ui["func"].items():
            self._beta_set(w, f.get(k, ""))

    def _beta_nova_funcao(self):
        self._beta_sel["funcao"] = None
        self._beta_ui["tree_func"].selection_remove(self._beta_ui["tree_func"].selection())
        for w in self._beta_ui["func"].values():
            self._beta_set(w, "")
        self._beta_set(self._beta_ui["func"]["setor"], "OBRAS")

    def _beta_salvar_funcao(self):
        if not self._beta_exige():
            return
        c = self._beta_ui["func"]
        nova = {k: self._beta_get(w) for k, w in c.items()}
        if not nova["nome"]:
            messagebox.showwarning("PGR Beta", "Informe o nome da função.")
            return
        lista = self._beta["dados"]["funcoes"]
        i = self._beta_sel["funcao"]
        if i is None:
            if any(normalizar(f["nome"]) == normalizar(nova["nome"]) for f in lista):
                messagebox.showwarning("PGR Beta", "Essa função já existe na lista.")
                return
            lista.append(nova)
            i = len(lista) - 1
        else:
            antigo = lista[i]["nome"]
            lista[i] = dict(lista[i], **nova)
            if normalizar(antigo) != normalizar(nova["nome"]):  # renomeou: leva junto nos riscos
                for x in self._beta["dados"]["riscos"]:
                    x["cargos"] = [nova["nome"] if normalizar(cg) == normalizar(antigo) else cg
                                   for cg in x.get("cargos", [])]
                self._beta_listar_riscos()
        self._beta_sel["funcao"] = i
        self._beta_gravar()
        self._beta_listar_funcoes()
        self._beta_ui["tree_func"].selection_set(str(i))
        self._beta_montar_cargos()

    def _beta_excluir_funcao(self):
        i = self._beta_sel["funcao"]
        if self._beta is None or i is None:
            return
        nome = self._beta["dados"]["funcoes"][i]["nome"]
        if not messagebox.askyesno("PGR Beta", f"Excluir a função '{nome}'?\nEla sai também dos riscos ligados."):
            return
        del self._beta["dados"]["funcoes"][i]
        for x in self._beta["dados"]["riscos"]:
            x["cargos"] = [c for c in x.get("cargos", []) if normalizar(c) != normalizar(nome)]
        self._beta_gravar()
        self._beta_nova_funcao()
        self._beta_listar_funcoes()
        self._beta_listar_riscos()
        self._beta_montar_cargos()

    def _beta_puxar_cargos(self):
        if not self._beta_exige():
            return
        from core.comparador_programas import ler_cargos_cadastro
        cont = ler_cargos_cadastro()
        if not cont:
            messagebox.showinfo("PGR Beta", "Não encontrei cargos no funcionarios.xlsx.")
            return
        lista = self._beta["dados"]["funcoes"]
        novos, atualizados = [], 0
        for cargo, qtd in sorted(cont.items()):
            achou = next((f for f in lista if normalizar(f["nome"]) == normalizar(cargo)), None)
            if achou:
                achou["quantidade"] = str(qtd)
                atualizados += 1
            else:
                lista.append({"nome": cargo.strip().capitalize(), "setor": "OBRAS", "quantidade": str(qtd),
                              "descricao": ""})
                novos.append(cargo)
        self._beta_gravar()
        self._beta_listar_funcoes()
        self._beta_montar_cargos()
        messagebox.showinfo("PGR Beta", f"{atualizados} função(ões) com quantidade atualizada.\n"
                            + (f"Novas: {', '.join(novos)} (preencha a descrição)." if novos else "Nenhuma nova."))

    # ------------------------------------------------------------------ 3. Riscos
    def _beta_montar_riscos(self, aba):
        ui = self._beta_ui
        tree, form, _ = self._beta_lista_com_form(aba, [
            ("tipo", "Tipo", 85, "w", False), ("agente", "Agente / perigo", 170, "w", True),
            ("funcoes", "Funções", 110, "w", False), ("nivel", "Nível", 95, "center", False),
            ("classif", "Classificação", 105, "center", False)], largura_form=410)
        ui["tree_risco"] = tree
        tree.bind("<<TreeviewSelect>>", lambda _e: self._beta_sel_risco())
        ui["risco"] = c = {}
        L = 0
        self._beta_rotulo(form, "Tipo", L, 0)
        self._beta_rotulo(form, "Avaliação", L, 1)
        c["tipo"] = self._beta_combo(form, beta.TIPOS_RISCO, L + 1, 0)
        c["avaliacao"] = self._beta_combo(form, beta.AVALIACOES, L + 1, 1, comando=lambda _v: self._beta_calc())
        L += 2
        self._beta_rotulo(form, "Agente / perigo", L, 0, columnspan=2)
        c["agente"] = self._beta_entrada(form, L + 1, 0, colspan=2)
        L += 2
        self._beta_rotulo(form, "Funções expostas", L, 0, columnspan=2)
        ui["cargos_frame"] = ctk.CTkFrame(form, fg_color="transparent")
        ui["cargos_frame"].grid(row=L + 1, column=0, columnspan=2, sticky="ew", padx=6)
        ui["cargos_vars"] = {}
        L += 2
        for chave, rot in (("fonte", "Fonte geradora"), ("atividade", "Atividade / processo"),
                           ("perigo", "Descrição do perigo"), ("danos", "Possíveis danos à saúde")):
            self._beta_rotulo(form, rot, L, 0, columnspan=2)
            c[chave] = self._beta_texto(form, L + 1, 0, altura=46, colspan=2)
            L += 2
        self._beta_rotulo(form, "Meio de propagação", L, 0)
        self._beta_rotulo(form, "Exposição (tipo/tempo)", L, 1)
        c["propagacao"] = self._beta_entrada(form, L + 1, 0)
        c["exposicao"] = self._beta_entrada(form, L + 1, 1)
        L += 2
        ui["quant_frame"] = q = ctk.CTkFrame(form, fg_color=COR_CARD_INTERNO, corner_radius=8)
        q.grid(row=L, column=0, columnspan=2, sticky="ew", padx=6, pady=(8, 0))
        q.grid_columnconfigure((0, 1), weight=1)
        self._beta_rotulo(q, "Valor medido", 0, 0)
        self._beta_rotulo(q, "Limite de tolerância", 0, 1)
        c["medido"] = self._beta_entrada(q, 1, 0)
        c["limite"] = self._beta_entrada(q, 1, 1)
        self._beta_rotulo(q, "Nível de ação", 2, 0)
        self._beta_rotulo(q, "Técnica", 2, 1)
        c["nivel_acao"] = self._beta_entrada(q, 3, 0)
        c["tecnica"] = self._beta_entrada(q, 3, 1)
        for k in ("medido", "limite"):
            c[k].bind("<KeyRelease>", lambda _e: self._beta_calc())
        ui["sugestao"] = ctk.CTkLabel(q, text="", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w",
                                      justify="left", wraplength=370)
        ui["sugestao"].grid(row=4, column=0, columnspan=2, sticky="w", padx=6, pady=(4, 8))
        L += 1
        self._beta_rotulo(form, "Probabilidade (exposição)", L, 0, columnspan=2)
        c["probabilidade"] = self._beta_combo(form, beta.PROBABILIDADES, L + 1, 0, colspan=2,
                                              comando=lambda _v: self._beta_calc())
        ui["desc_prob"] = ctk.CTkLabel(form, text="", font=(FONTE_PADRAO, 10), text_color=COR_TEXTO_SUAVE,
                                       anchor="w", wraplength=380, justify="left")
        ui["desc_prob"].grid(row=L + 2, column=0, columnspan=2, sticky="w", padx=6)
        L += 3
        self._beta_rotulo(form, "Efeito (severidade)", L, 0, columnspan=2)
        c["efeito"] = self._beta_combo(form, beta.EFEITOS, L + 1, 0, colspan=2, comando=lambda _v: self._beta_calc())
        ui["desc_efeito"] = ctk.CTkLabel(form, text="", font=(FONTE_PADRAO, 10), text_color=COR_TEXTO_SUAVE,
                                         anchor="w", wraplength=380, justify="left")
        ui["desc_efeito"].grid(row=L + 2, column=0, columnspan=2, sticky="w", padx=6)
        L += 3
        ui["nivel"] = ctk.CTkLabel(form, text="Nível: —", height=30, corner_radius=8, fg_color="#64748b",
                                   text_color="#ffffff", font=(FONTE_PADRAO, 12, "bold"))
        ui["nivel"].grid(row=L, column=0, columnspan=2, sticky="ew", padx=6, pady=(8, 0))
        L += 1
        self._beta_rotulo(form, "Situação de controle", L, 0, columnspan=2)
        c["controle"] = self._beta_combo(form, beta.CONTROLES, L + 1, 0, colspan=2)
        L += 2
        self._beta_rotulo(form, "Medidas de controle (engenharia, administrativas e EPI)", L, 0, columnspan=2)
        c["sugestoes"] = self._beta_texto(form, L + 1, 0, altura=70, colspan=2)
        L += 2
        bt = ctk.CTkFrame(form, fg_color="transparent")
        bt.grid(row=L, column=0, columnspan=2, sticky="ew", padx=6, pady=12)
        self._beta_botao(bt, "Salvar risco", self._beta_salvar_risco, principal=True, largura=110)
        self._beta_botao(bt, "Novo", self._beta_novo_risco, largura=80)
        self._beta_botao(bt, "Duplicar", self._beta_duplicar_risco, largura=90)
        self._beta_botao(bt, "Excluir", self._beta_excluir_risco, largura=80)

    def _beta_montar_cargos(self):
        fr = self._beta_ui["cargos_frame"]
        marcados = {k for k, v in self._beta_ui.get("cargos_vars", {}).items() if v.get()}
        for w in fr.winfo_children():
            w.destroy()
        self._beta_ui["cargos_vars"] = {}
        funcoes = (self._beta or {}).get("dados", {}).get("funcoes", [])
        if not funcoes:
            ctk.CTkLabel(fr, text="Cadastre as funções na etapa 2.", font=(FONTE_PADRAO, 11),
                         text_color=COR_TEXTO_SUAVE).pack(anchor="w")
            return
        for i, f in enumerate(funcoes):
            v = tk.BooleanVar(value=f["nome"] in marcados)
            ctk.CTkCheckBox(fr, text=f["nome"], variable=v, font=(FONTE_PADRAO, 11), checkbox_width=18,
                            checkbox_height=18, text_color=COR_TEXTO_PRINCIPAL).grid(
                row=i // 2, column=i % 2, sticky="w", padx=(0, 12), pady=2)
            self._beta_ui["cargos_vars"][f["nome"]] = v

    def _beta_listar_riscos(self):
        t = self._beta_ui["tree_risco"]
        t.delete(*t.get_children())
        for i, x in enumerate((self._beta or {}).get("dados", {}).get("riscos", [])):
            t.insert("", "end", iid=str(i), values=(x.get("tipo", ""), x.get("agente", ""),
                                                   ", ".join(x.get("cargos", [])), x.get("nivel", "") or "—",
                                                   x.get("classificacao", "") or "—"),
                     tags=("par",) if i % 2 else ())

    def _beta_sel_risco(self):
        sel = self._beta_ui["tree_risco"].selection()
        if not sel or self._beta is None:
            return
        i = int(sel[0])
        self._beta_sel["risco"] = i
        x = self._beta["dados"]["riscos"][i]
        for k, w in self._beta_ui["risco"].items():
            self._beta_set(w, x.get(k, ""))
        cargos = {normalizar(c) for c in x.get("cargos", [])}
        for nome, v in self._beta_ui["cargos_vars"].items():
            v.set(normalizar(nome) in cargos)
        self._beta_calc()

    def _beta_calc(self):
        ui, c = self._beta_ui, self._beta_ui["risco"]
        p, e = self._beta_get(c["probabilidade"]), self._beta_get(c["efeito"])
        ip, ie = beta._indice(beta.PROBABILIDADES, p), beta._indice(beta.EFEITOS, e)
        ui["desc_prob"].configure(text=beta.DESC_PROBABILIDADE[ip] if ip is not None else "")
        ui["desc_efeito"].configure(text=beta.DESC_EFEITO[ie] if ie is not None else "")
        nivel, classif = beta.calcular_nivel(p, e)
        ui["nivel"].configure(text=f"Nível {nivel}  ·  {classif}" if nivel else "Nível: escolha probabilidade e efeito",
                              fg_color=CORES_NIVEL.get(nivel[:1], "#64748b"))
        if self._beta_get(c["avaliacao"]) == "Quantitativa":
            ui["quant_frame"].grid()
            sug, razao = beta.sugerir_probabilidade(self._beta_get(c["medido"]), self._beta_get(c["limite"]))
            if sug:
                txt = f"Medido = {razao:.0%} do limite → probabilidade sugerida: {sug}."
                if ip is not None and ip < beta._indice(beta.PROBABILIDADES, sug):
                    txt += "  A probabilidade escolhida está abaixo da sugerida, confira."
                    ui["sugestao"].configure(text=txt, text_color="#dc2626")
                else:
                    ui["sugestao"].configure(text=txt, text_color=COR_TEXTO_SUAVE)
            else:
                ui["sugestao"].configure(text="Informe valor medido e limite (mesma unidade) para a sugestão.",
                                         text_color=COR_TEXTO_SUAVE)
        else:
            ui["quant_frame"].grid_remove()

    def _beta_novo_risco(self):
        self._beta_sel["risco"] = None
        t = self._beta_ui["tree_risco"]
        t.selection_remove(t.selection())
        for w in self._beta_ui["risco"].values():
            self._beta_set(w, "")
        self._beta_set(self._beta_ui["risco"]["avaliacao"], "Qualitativa")
        for v in self._beta_ui["cargos_vars"].values():
            v.set(False)
        self._beta_calc()

    def _beta_salvar_risco(self):
        if not self._beta_exige():
            return
        c = self._beta_ui["risco"]
        x = {k: self._beta_get(w) for k, w in c.items()}
        if not x["agente"]:
            messagebox.showwarning("PGR Beta", "Informe o agente / perigo.")
            return
        x["cargos"] = [n for n, v in self._beta_ui["cargos_vars"].items() if v.get()]
        x["nivel"], x["classificacao"] = beta.calcular_nivel(x["probabilidade"], x["efeito"])
        lista = self._beta["dados"]["riscos"]
        i = self._beta_sel["risco"]
        if i is None:
            x["setor"] = "OBRAS"
            lista.append(x)
            i = len(lista) - 1
        else:
            lista[i] = dict(lista[i], **x)
        self._beta_sel["risco"] = i
        self._beta_gravar()
        self._beta_listar_riscos()
        self._beta_ui["tree_risco"].selection_set(str(i))

    def _beta_duplicar_risco(self):
        i = self._beta_sel["risco"]
        if self._beta is None or i is None:
            return
        import copy
        x = copy.deepcopy(self._beta["dados"]["riscos"][i])
        x["agente"] = x.get("agente", "") + " (cópia)"
        self._beta["dados"]["riscos"].insert(i + 1, x)
        self._beta_gravar()
        self._beta_listar_riscos()
        self._beta_ui["tree_risco"].selection_set(str(i + 1))

    def _beta_excluir_risco(self):
        i = self._beta_sel["risco"]
        if self._beta is None or i is None:
            return
        nome = self._beta["dados"]["riscos"][i].get("agente", "")
        if not messagebox.askyesno("PGR Beta", f"Excluir o risco '{nome}'?"):
            return
        del self._beta["dados"]["riscos"][i]
        self._beta_gravar()
        self._beta_novo_risco()
        self._beta_listar_riscos()

    # ------------------------------------------------------------------ 4. EPIs e EPCs
    def _beta_montar_epis(self, aba):
        ui = self._beta_ui
        corpo = ctk.CTkFrame(aba, fg_color="transparent")
        corpo.pack(fill="both", expand=True)
        corpo.grid_columnconfigure((0, 1), weight=1)
        corpo.grid_rowconfigure(1, weight=1)
        for col, (titulo, dica) in enumerate((
                ("EPIs (pelo tipo e especificação)", "Ex.: Respirador PFF2, Protetor auricular tipo concha. "
                                                     "O CA é opcional, só como referência: a ficha de EPI pode "
                                                     "usar outro fornecedor."),
                ("EPCs", "Proteções coletivas. Marque as que já estão em uso."))):
            cab = ctk.CTkFrame(corpo, fg_color="transparent")
            cab.grid(row=0, column=col, sticky="ew", padx=4)
            ctk.CTkLabel(cab, text=titulo, font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL,
                         anchor="w").pack(anchor="w")
            ctk.CTkLabel(cab, text=dica, font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w",
                         justify="left", wraplength=460).pack(anchor="w", pady=(0, 4))
        esq = ctk.CTkFrame(corpo, fg_color="transparent")
        esq.grid(row=1, column=0, sticky="nsew", padx=(0, 6))
        dir_ = ctk.CTkFrame(corpo, fg_color="transparent")
        dir_.grid(row=1, column=1, sticky="nsew", padx=(6, 0))
        ui["tree_epi"], _ = self._prog_tree(esq, [("nome", "EPI", 300, "w", True), ("ca", "CA ref.", 90, "center",
                                                                                       False)])
        ui["tree_epc"], _ = self._prog_tree(dir_, [("nome", "EPC", 300, "w", True), ("uso", "Em uso", 80, "center",
                                                                                       False)])
        ui["tree_epi"].bind("<<TreeviewSelect>>", lambda _e: self._beta_sel_lista("epi"))
        ui["tree_epc"].bind("<<TreeviewSelect>>", lambda _e: self._beta_sel_lista("epc"))
        for pai, tipo in ((esq, "epi"), (dir_, "epc")):
            f = ctk.CTkFrame(pai, fg_color="transparent")
            f.pack(fill="x", padx=4, pady=(4, 0))
            f.grid_columnconfigure(0, weight=1)
            ui[f"{tipo}_nome"] = self._beta_entrada(f, 0, 0)
            if tipo == "epi":
                ui["epi_ca"] = self._beta_entrada(f, 0, 1, largura=90)
                ui["epi_ca"].configure(placeholder_text="CA (opcional)")
            else:
                ui["epc_uso"] = tk.BooleanVar(value=True)
                ctk.CTkCheckBox(f, text="Em uso", variable=ui["epc_uso"], font=(FONTE_PADRAO, 11),
                                checkbox_width=18, checkbox_height=18, text_color=COR_TEXTO_PRINCIPAL).grid(
                    row=0, column=1, padx=6)
            bt = ctk.CTkFrame(pai, fg_color="transparent")
            bt.pack(fill="x", padx=4, pady=6)
            self._beta_botao(bt, "Adicionar / salvar", lambda t=tipo: self._beta_salvar_lista(t), principal=True)
            self._beta_botao(bt, "Excluir", lambda t=tipo: self._beta_excluir_lista(t))

    def _beta_listar_epis(self):
        d = (self._beta or {}).get("dados", {})
        for tipo, chave in (("epi", "epis_lista"), ("epc", "epcs_lista")):
            t = self._beta_ui[f"tree_{tipo}"]
            t.delete(*t.get_children())
            for i, a in enumerate(d.get(chave, [])):
                extra = a.get("ca", "") if tipo == "epi" else ("Sim" if a.get("utilizado") else "Não")
                t.insert("", "end", iid=str(i), values=(a.get("nome", ""), extra), tags=("par",) if i % 2 else ())

    def _beta_sel_lista(self, tipo):
        sel = self._beta_ui[f"tree_{tipo}"].selection()
        if not sel or self._beta is None:
            return
        a = self._beta["dados"]["epis_lista" if tipo == "epi" else "epcs_lista"][int(sel[0])]
        self._beta_set(self._beta_ui[f"{tipo}_nome"], a.get("nome", ""))
        if tipo == "epi":
            self._beta_set(self._beta_ui["epi_ca"], a.get("ca", ""))
        else:
            self._beta_ui["epc_uso"].set(bool(a.get("utilizado")))

    def _beta_salvar_lista(self, tipo):
        if not self._beta_exige():
            return
        nome = self._beta_get(self._beta_ui[f"{tipo}_nome"])
        if not nome:
            return
        lista = self._beta["dados"]["epis_lista" if tipo == "epi" else "epcs_lista"]
        item = {"nome": nome}
        if tipo == "epi":
            item["ca"] = self._beta_get(self._beta_ui["epi_ca"])
        else:
            item["utilizado"] = bool(self._beta_ui["epc_uso"].get())
        sel = self._beta_ui[f"tree_{tipo}"].selection()
        if sel:
            lista[int(sel[0])] = item
        else:
            lista.append(item)
        self._beta_gravar()
        self._beta_listar_epis()
        self._beta_set(self._beta_ui[f"{tipo}_nome"], "")
        if tipo == "epi":
            self._beta_set(self._beta_ui["epi_ca"], "")

    def _beta_excluir_lista(self, tipo):
        sel = self._beta_ui[f"tree_{tipo}"].selection()
        if not sel or self._beta is None:
            return
        del self._beta["dados"]["epis_lista" if tipo == "epi" else "epcs_lista"][int(sel[0])]
        self._beta_gravar()
        self._beta_listar_epis()

    # ------------------------------------------------------------------ 5. Plano de ação
    def _beta_montar_plano(self, aba):
        ui = self._beta_ui
        tree, form, _ = self._beta_lista_com_form(aba, [
            ("acao", "Ação", 220, "w", True), ("tipo", "Tipo", 95, "w", False),
            ("prio", "Prior.", 55, "center", False), ("meses", "Meses", 150, "w", False)], largura_form=410)
        ui["tree_acao"] = tree
        tree.bind("<<TreeviewSelect>>", lambda _e: self._beta_sel_acao())
        ui["acao"] = c = {}
        self._beta_rotulo(form, "Ação", 0, 0, columnspan=2)
        c["acao"] = self._beta_texto(form, 1, 0, altura=70, colspan=2)
        self._beta_rotulo(form, "Tipo", 2, 0)
        self._beta_rotulo(form, "Prioridade (1 a 4)", 2, 1)
        c["tipo"] = self._beta_combo(form, beta.TIPOS_ACAO, 3, 0)
        c["prioridade"] = self._beta_combo(form, ["1", "2", "3", "4"], 3, 1)
        self._beta_rotulo(form, "Responsável", 4, 0, columnspan=2)
        c["responsavel"] = self._beta_entrada(form, 5, 0, colspan=2)
        self._beta_rotulo(form, "Risco ligado (opcional)", 6, 0, columnspan=2)
        c["risco"] = self._beta_combo(form, [""], 7, 0, colspan=2)
        self._beta_rotulo(form, "Meses do cronograma (vigência do documento)", 8, 0, columnspan=2)
        ui["meses_frame"] = ctk.CTkFrame(form, fg_color="transparent")
        ui["meses_frame"].grid(row=9, column=0, columnspan=2, sticky="ew", padx=6)
        ui["meses_vars"] = {}
        bt = ctk.CTkFrame(form, fg_color="transparent")
        bt.grid(row=10, column=0, columnspan=2, sticky="ew", padx=6, pady=12)
        self._beta_botao(bt, "Salvar ação", self._beta_salvar_acao, principal=True)
        self._beta_botao(bt, "Nova", self._beta_nova_acao)
        self._beta_botao(bt, "Excluir", self._beta_excluir_acao)

    def _beta_montar_meses(self):
        fr = self._beta_ui["meses_frame"]
        marcados = {k for k, v in self._beta_ui.get("meses_vars", {}).items() if v.get()}
        for w in fr.winfo_children():
            w.destroy()
        self._beta_ui["meses_vars"] = {}
        meses = beta.meses_vigencia((self._beta or {}).get("emissao"))
        for i, m in enumerate(meses):
            v = tk.BooleanVar(value=m in marcados)
            ctk.CTkCheckBox(fr, text=m, variable=v, font=(FONTE_PADRAO, 11), checkbox_width=18, checkbox_height=18,
                            text_color=COR_TEXTO_PRINCIPAL, width=110).grid(row=i // 3, column=i % 3, sticky="w",
                                                                             pady=2)
            self._beta_ui["meses_vars"][m] = v

    def _beta_atualizar_riscos_combo(self):
        nomes = [""] + [x.get("agente", "") for x in (self._beta or {}).get("dados", {}).get("riscos", [])]
        self._beta_ui["acao"]["risco"].configure(values=nomes)

    def _beta_listar_plano(self):
        t = self._beta_ui["tree_acao"]
        t.delete(*t.get_children())
        for i, a in enumerate((self._beta or {}).get("dados", {}).get("plano_acao", [])):
            meses = ", ".join(m.split()[0] for m in a.get("meses", [])) or "—"
            t.insert("", "end", iid=str(i), values=(" ".join((a.get("acao") or "").split()), a.get("tipo", ""),
                                                   a.get("prioridade", ""), meses), tags=("par",) if i % 2 else ())

    def _beta_sel_acao(self):
        sel = self._beta_ui["tree_acao"].selection()
        if not sel or self._beta is None:
            return
        i = int(sel[0])
        self._beta_sel["acao"] = i
        a = self._beta["dados"]["plano_acao"][i]
        for k, w in self._beta_ui["acao"].items():
            self._beta_set(w, a.get(k, ""))
        for m, v in self._beta_ui["meses_vars"].items():
            v.set(m in a.get("meses", []))

    def _beta_nova_acao(self):
        self._beta_sel["acao"] = None
        t = self._beta_ui["tree_acao"]
        t.selection_remove(t.selection())
        for w in self._beta_ui["acao"].values():
            self._beta_set(w, "")
        razao = ((self._beta or {}).get("dados", {}).get("empresa", {}) or {}).get("razao_social", "")
        self._beta_set(self._beta_ui["acao"]["responsavel"], razao)
        for v in self._beta_ui["meses_vars"].values():
            v.set(False)

    def _beta_salvar_acao(self):
        if not self._beta_exige():
            return
        a = {k: self._beta_get(w) for k, w in self._beta_ui["acao"].items()}
        if not a["acao"]:
            messagebox.showwarning("PGR Beta", "Descreva a ação.")
            return
        a["meses"] = [m for m, v in self._beta_ui["meses_vars"].items() if v.get()]
        lista = self._beta["dados"]["plano_acao"]
        i = self._beta_sel["acao"]
        if i is None:
            lista.append(a)
            i = len(lista) - 1
        else:
            lista[i] = dict(lista[i], **a)
        self._beta_sel["acao"] = i
        self._beta_gravar()
        self._beta_listar_plano()
        self._beta_ui["tree_acao"].selection_set(str(i))

    def _beta_excluir_acao(self):
        i = self._beta_sel["acao"]
        if self._beta is None or i is None:
            return
        if not messagebox.askyesno("PGR Beta", "Excluir esta ação?"):
            return
        del self._beta["dados"]["plano_acao"][i]
        self._beta_gravar()
        self._beta_nova_acao()
        self._beta_listar_plano()

    # ------------------------------------------------------------------ 6. Revisar e gerar
    def _beta_montar_revisao(self, aba):
        ui = self._beta_ui
        topo = ctk.CTkFrame(aba, fg_color="transparent")
        topo.pack(fill="x", padx=4, pady=(4, 6))
        ui["resumo_pend"] = ctk.CTkLabel(topo, text="", font=(FONTE_PADRAO, 13, "bold"),
                                         text_color=COR_TEXTO_PRINCIPAL, anchor="w")
        ui["resumo_pend"].pack(side="left")
        self._beta_botao(topo, "Gerar PDF de teste", self._beta_gerar, principal=True, lado="right")
        ui["capa"] = ctk.CTkSegmentedButton(topo, values=list(OPCOES_CAPA.values()),
                                            selected_color=COR_PRIMARIA, selected_hover_color=COR_PRIMARIA_HOVER,
                                            font=(FONTE_PADRAO, 11))
        ui["capa"].pack(side="right", padx=(0, 10))
        ui["capa"].set(OPCOES_CAPA["A"])
        ctk.CTkLabel(topo, text="Capa:", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(
            side="right", padx=(0, 6))
        ui["tree_pend"], _ = self._prog_tree(aba, [("g", "Situação", 110, "center", False),
                                                   ("t", "O que conferir", 800, "w", True)])
        ui["tree_pend"].tag_configure("bloqueia", foreground="#dc2626")
        ctk.CTkLabel(aba, text="O PDF de teste sai em saidas\\Programas SST\\Beta e não substitui o PGR oficial. "
                               "A análise de risco continua sendo responsabilidade do técnico que assina.",
                     font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w").pack(fill="x", padx=6,
                                                                                          pady=(0, 4))

    def _beta_atualizar_revisao(self):
        t = self._beta_ui["tree_pend"]
        t.delete(*t.get_children())
        if self._beta is None:
            self._beta_ui["resumo_pend"].configure(text="Comece um rascunho para ver as pendências.")
            return
        pend = beta.pendencias(self._beta)
        bloq = sum(1 for g, _ in pend if g == "bloqueia")
        for i, (g, txt) in enumerate(pend):
            t.insert("", "end", values=("Falta" if g == "bloqueia" else "Conferir", txt),
                     tags=(g,) + (("par",) if i % 2 else ()))
        if not pend:
            self._beta_ui["resumo_pend"].configure(text="Tudo certo para gerar.")
        else:
            partes = []
            if bloq:
                partes.append(f"{bloq} item(ns) faltando")
            if len(pend) - bloq:
                partes.append(f"{len(pend) - bloq} para conferir")
            self._beta_ui["resumo_pend"].configure(
                text=" e ".join(partes).capitalize() + (". Dá para gerar." if not bloq else "."))

    def _beta_gerar(self):
        if not self._beta_exige():
            return
        if not self._beta_coletar_identificacao():
            return
        pend = beta.pendencias(self._beta)
        bloq = [t for g, t in pend if g == "bloqueia"]
        if bloq and not messagebox.askyesno("PGR Beta", "Ainda falta:\n\n• " + "\n• ".join(bloq[:8]) +
                                            "\n\nGerar o PDF de teste mesmo assim?"):
            self._beta_ui["tabs"].set("6. Revisar e gerar")
            self._beta_atualizar_revisao()
            return
        rotulo = self._beta_ui["capa"].get()
        capa = next((k for k, v in OPCOES_CAPA.items() if v == rotulo), "A")
        config = (getattr(self, "prog_dados", None) or {}).get("config", {})
        store = beta.store_para_gerar(self._beta, config)
        pasta = os.path.join(self.pasta_saida, "Programas SST", "Beta")

        def tarefa(progresso):
            from core.gerador_programas import gerar
            docx, pdf, avisos = gerar(store, "PGR", pasta, capa, progresso=progresso)
            self._beta_ultimo = pdf or docx
            texto = f"PGR de teste gerado em:\n{pdf or docx}"
            if avisos:
                texto += "\n\n" + "\n".join(avisos)
            return ("info", texto, "PGR Beta gerado")

        self.executar_em_segundo_plano("Gerando PGR Beta", tarefa, usa_word=True,
                                       ao_concluir=lambda _r: getattr(self, "_beta_ultimo", None)
                                       and _abrir_arquivo(self._beta_ultimo))
