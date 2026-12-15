"""Tela "PCMSO Beta": exames por função a partir dos riscos do PGR Beta (rascunho separado)."""
import os
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

from core import pcmso_beta as cb
from core import pgr_beta
from core import programas_sst as prog
from core.programas_sst import data_br, data_iso, normalizar
from ui.aba_programas import OPCOES_CAPA, _abrir_arquivo
from ui.tema import *  # noqa: F401,F403

CORES_STATUS = {"rascunho": "#7c3aed", "aguardando": "#ca8a04", "aprovado": "#16a34a"}


class AbaPCMSOBetaMixin:
    # ------------------------------------------------------------------ estrutura
    def _setup_aba_pcmso_beta(self):
        aba = self.frames_secao["pcmso_beta"]
        self._cb = cb.carregar()
        self._cb_ui = ui = {}
        self._cb_sel = {"funcao": None, "exame": None, "acao": None}
        botao = self._beta_botao

        faixa = ctk.CTkFrame(aba, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA, corner_radius=10)
        faixa.pack(fill="x", padx=14, pady=(14, 8))
        ui["pill"] = ctk.CTkLabel(faixa, text="BETA · Rascunho", width=150, height=30, corner_radius=15,
                                  font=(FONTE_PADRAO, 12, "bold"), text_color="#ffffff", fg_color="#7c3aed")
        ui["pill"].pack(side="left", padx=(12, 10), pady=10)
        ui["status"] = ctk.CTkLabel(faixa, text="", font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_PRINCIPAL,
                                    anchor="w", justify="left")
        ui["status"].pack(side="left", pady=10, fill="x", expand=True)

        barra = ctk.CTkFrame(aba, fg_color="transparent")
        barra.pack(fill="x", padx=14, pady=(0, 8))
        botao(barra, "Começar do PCMSO atual", self._cb_do_atual)
        botao(barra, "Começar em branco", self._cb_em_branco)
        botao(barra, "Salvar rascunho", self._cb_salvar_tudo)
        botao(barra, "Gerar PDF para o médico", self._cb_gerar, principal=True)
        ctk.CTkLabel(barra, text="Funções e riscos vêm do PGR Beta. O PCMSO oficial não é alterado.",
                     font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE).pack(side="right")

        tabs = ctk.CTkTabview(aba, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA,
                              segmented_button_selected_color=COR_PRIMARIA,
                              segmented_button_selected_hover_color=COR_PRIMARIA_HOVER, corner_radius=10,
                              command=self._cb_trocou_etapa)
        tabs.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        ui["tabs"] = tabs
        self._cb_montar_base(tabs.add("1. Base e médicos"))
        self._cb_montar_exames(tabs.add("2. Exames por função"))
        self._cb_montar_plano(tabs.add("3. Plano anual"))
        self._cb_montar_revisao(tabs.add("4. Revisar e gerar"))
        self._cb_recarregar_tudo()

    def _cb_pgr(self):
        return getattr(self, "_beta", None) or pgr_beta.carregar()

    def _cb_exige(self):
        if self._cb is None:
            messagebox.showinfo("PCMSO Beta", "Comece um rascunho primeiro: 'Começar do PCMSO atual' ou "
                                              "'Começar em branco'.")
            return False
        return True

    def _cb_gravar(self):
        cb.salvar(self._cb)
        self._cb_atualizar_status()

    def _cb_do_atual(self):
        dados = getattr(self, "prog_dados", None) or prog.carregar()
        novo = cb.do_pcmso_atual(dados, self._cb_pgr())
        if not novo:
            messagebox.showinfo("PCMSO Beta", "Ainda não há PCMSO importado. Use 'Começar em branco'.")
            return
        if self._cb and not messagebox.askyesno("PCMSO Beta", "Substituir o rascunho atual por uma cópia do PCMSO "
                                                              "oficial?\n(o PCMSO oficial não muda)"):
            return
        self._cb = novo
        self._cb_gravar()
        self._cb_recarregar_tudo()

    def _cb_em_branco(self):
        if self._cb and not messagebox.askyesno("PCMSO Beta", "Apagar o rascunho atual e começar em branco?"):
            return
        dados = getattr(self, "prog_dados", None) or prog.carregar()
        self._cb = cb.em_branco(dados, self._cb_pgr())
        self._cb_gravar()
        self._cb_recarregar_tudo()

    def _cb_salvar_tudo(self):
        if not self._cb_exige() or not self._cb_coletar_base():
            return
        self._cb_gravar()
        self._cb_atualizar_revisao()
        messagebox.showinfo("PCMSO Beta", "Rascunho salvo.")

    def _cb_trocou_etapa(self):
        if self._cb is not None:
            self._cb_coletar_base(silencioso=True)
        aba = self._cb_ui["tabs"].get()
        if aba.startswith("1"):
            self._cb_preencher_base()
        elif aba.startswith("2"):
            self._cb_listar_funcoes()
            self._cb_listar_sugestoes()
        elif aba.startswith("3"):
            self._cb_montar_meses()
        elif aba.startswith("4"):
            self._cb_atualizar_revisao()

    def _cb_recarregar_tudo(self):
        self._cb_atualizar_status()
        self._cb_preencher_base()
        self._cb_listar_funcoes()
        self._cb_listar_exames()
        self._cb_listar_sugestoes()
        self._cb_montar_meses()
        self._cb_listar_plano()
        self._cb_atualizar_revisao()

    def _cb_atualizar_status(self):
        r = self._cb
        ui = self._cb_ui
        if r is None:
            ui["status"].configure(text="Nenhum rascunho ainda. Comece pelo PCMSO atual (recomendado) ou em branco.")
            ui["pill"].configure(text="BETA · Rascunho", fg_color=CORES_STATUS["rascunho"])
            return
        st = r.get("status", "rascunho")
        ui["pill"].configure(text="BETA · " + {"rascunho": "Rascunho", "aguardando": "Com o médico",
                                               "aprovado": "Aprovado"}[st], fg_color=CORES_STATUS[st])
        extra = f"   ·   aprovado em {data_br(r.get('aprovado_em'))}" if st == "aprovado" else ""
        ui["status"].configure(text=(
            f"{cb.STATUS[st]}{extra}   ·   Origem: {r.get('origem', '')}   ·   Emissão {data_br(r.get('emissao'))}"
            f"   ·   Validade {data_br(r.get('validade'))}   ·   {len(r['dados'].get('exames', []))} linhas de exame"))

    # ------------------------------------------------------------------ 1. Base e médicos
    def _cb_montar_base(self, aba):
        ui = self._cb_ui
        f = ctk.CTkScrollableFrame(aba, fg_color="transparent")
        f.pack(fill="both", expand=True)
        for c in range(4):
            f.grid_columnconfigure(c, weight=1)
        ui["base_pgr"] = ctk.CTkLabel(f, text="", font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_PRINCIPAL,
                                      anchor="w", justify="left", wraplength=1000)
        ui["base_pgr"].grid(row=0, column=0, columnspan=4, sticky="w", padx=6, pady=(4, 8))
        ui["base"] = c = {}
        self._beta_rotulo(f, "Emissão (dd/mm/aaaa)", 1, 0)
        self._beta_rotulo(f, "Validade (dd/mm/aaaa)", 1, 1)
        c["emissao"] = self._beta_entrada(f, 2, 0)
        c["validade"] = self._beta_entrada(f, 2, 1)
        ctk.CTkButton(f, text="Mesmas datas do PGR Beta", height=30, corner_radius=8, font=(FONTE_PADRAO, 11),
                      fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      command=self._cb_datas_do_pgr).grid(row=2, column=2, sticky="w", padx=6)
        ctk.CTkLabel(f, text="Médico coordenador", font=(FONTE_PADRAO, 13, "bold"), text_color=COR_TEXTO_PRINCIPAL,
                     anchor="w").grid(row=3, column=0, columnspan=4, sticky="w", padx=6, pady=(16, 0))
        self._beta_rotulo(f, "Nome", 4, 0, columnspan=2)
        self._beta_rotulo(f, "CRM (ex.: 1957-GO)", 4, 2)
        c["mc_nome"] = self._beta_entrada(f, 5, 0, colspan=2)
        c["mc_crm"] = self._beta_entrada(f, 5, 2)
        ctk.CTkLabel(f, text="Médicos examinadores", font=(FONTE_PADRAO, 13, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL, anchor="w").grid(row=6, column=0, columnspan=4, sticky="w",
                                                                      padx=6, pady=(16, 4))
        caixa = ctk.CTkFrame(f, fg_color="transparent")
        caixa.grid(row=7, column=0, columnspan=4, sticky="ew", padx=6)
        ui["tree_med"], _ = self._prog_tree(caixa, [("nome", "Nome", 400, "w", True), ("crm", "CRM", 140, "center",
                                                                                         False)], altura=5)
        ui["tree_med"].bind("<<TreeviewSelect>>", lambda _e: self._cb_sel_medico())
        lin = ctk.CTkFrame(f, fg_color="transparent")
        lin.grid(row=8, column=0, columnspan=4, sticky="ew", padx=6, pady=6)
        lin.grid_columnconfigure(0, weight=1)
        c2 = {}
        c2["nome"] = self._beta_entrada(lin, 0, 0)
        c2["nome"].configure(placeholder_text="Nome do médico examinador")
        c2["crm"] = self._beta_entrada(lin, 0, 1, largura=140)
        c2["crm"].configure(placeholder_text="CRM")
        ui["med_form"] = c2
        bt = ctk.CTkFrame(lin, fg_color="transparent")
        bt.grid(row=0, column=2, padx=6)
        self._beta_botao(bt, "Adicionar / salvar", self._cb_salvar_medico, principal=True)
        self._beta_botao(bt, "Excluir", self._cb_excluir_medico)

    def _cb_preencher_base(self):
        ui, r, pgr = self._cb_ui, self._cb, self._cb_pgr()
        if pgr:
            d = pgr["dados"]
            ui["base_pgr"].configure(text=(
                f"Base: PGR Beta de {d.get('empresa', {}).get('razao_social', '—')}  ·  "
                f"{len(d.get('funcoes', []))} funções ({', '.join(f['nome'] for f in d.get('funcoes', []))})  ·  "
                f"{len(d.get('riscos', []))} riscos  ·  vigência {data_br(pgr.get('emissao'))} a "
                f"{data_br(pgr.get('validade'))}"), text_color=COR_TEXTO_PRINCIPAL)
        else:
            ui["base_pgr"].configure(text="Comece o PGR Beta primeiro: as funções e os riscos do PCMSO vêm dele.",
                                     text_color="#dc2626")
        c = ui["base"]
        if r is None:
            for w in c.values():
                self._beta_set(w, "")
        else:
            self._beta_set(c["emissao"], data_br(r.get("emissao")))
            self._beta_set(c["validade"], data_br(r.get("validade")))
            mc = r["dados"].get("medico_coordenador", {})
            self._beta_set(c["mc_nome"], mc.get("nome", ""))
            self._beta_set(c["mc_crm"], mc.get("crm", ""))
        t = ui["tree_med"]
        t.delete(*t.get_children())
        for i, m in enumerate((r or {}).get("dados", {}).get("medicos_examinadores", [])):
            t.insert("", "end", iid=str(i), values=(m.get("nome", ""), m.get("crm", "")),
                     tags=("par",) if i % 2 else ())

    def _cb_datas_do_pgr(self):
        pgr = self._cb_pgr()
        if not pgr:
            return
        c = self._cb_ui["base"]
        self._beta_set(c["emissao"], data_br(pgr.get("emissao")))
        self._beta_set(c["validade"], data_br(pgr.get("validade")))

    def _cb_coletar_base(self, silencioso=False):
        if self._cb is None:
            return False
        c = self._cb_ui["base"]
        try:
            em, val = data_iso(self._beta_get(c["emissao"])), data_iso(self._beta_get(c["validade"]))
        except ValueError:
            if not silencioso:
                messagebox.showwarning("PCMSO Beta", "Emissão ou validade inválida. Use dd/mm/aaaa.")
            return False
        r = self._cb
        if em and em != r.get("emissao"):
            novos = pgr_beta.meses_vigencia(em)
            for a in r["dados"].get("plano_acao", []):
                marcados = {pgr_beta.mes_do_ano(m) for m in a.get("meses", [])}
                a["meses"] = [m for m in novos if pgr_beta.mes_do_ano(m) in marcados]
            r["emissao"] = em
            self._cb_montar_meses()
            self._cb_listar_plano()
        r["validade"] = val
        r["dados"]["medico_coordenador"] = {"nome": self._beta_get(c["mc_nome"]), "crm": self._beta_get(c["mc_crm"])}
        cb.salvar(r)
        self._cb_atualizar_status()
        return True

    def _cb_sel_medico(self):
        sel = self._cb_ui["tree_med"].selection()
        if not sel or self._cb is None:
            return
        m = self._cb["dados"]["medicos_examinadores"][int(sel[0])]
        self._beta_set(self._cb_ui["med_form"]["nome"], m.get("nome", ""))
        self._beta_set(self._cb_ui["med_form"]["crm"], m.get("crm", ""))

    def _cb_salvar_medico(self):
        if not self._cb_exige():
            return
        f = self._cb_ui["med_form"]
        m = {"nome": self._beta_get(f["nome"]), "crm": self._beta_get(f["crm"])}
        if not m["nome"]:
            return
        lista = self._cb["dados"]["medicos_examinadores"]
        sel = self._cb_ui["tree_med"].selection()
        if sel:
            lista[int(sel[0])] = m
        else:
            lista.append(m)
        self._cb_gravar()
        self._beta_set(f["nome"], "")
        self._beta_set(f["crm"], "")
        self._cb_preencher_base()

    def _cb_excluir_medico(self):
        sel = self._cb_ui["tree_med"].selection()
        if not sel or self._cb is None:
            return
        del self._cb["dados"]["medicos_examinadores"][int(sel[0])]
        self._cb_gravar()
        self._cb_preencher_base()

    # ------------------------------------------------------------------ 2. Exames por função
    def _cb_montar_exames(self, aba):
        ui = self._cb_ui
        corpo = ctk.CTkFrame(aba, fg_color="transparent")
        corpo.pack(fill="both", expand=True)
        corpo.grid_columnconfigure(1, weight=1)
        corpo.grid_rowconfigure(0, weight=3)
        corpo.grid_rowconfigure(1, weight=2)
        esq = ctk.CTkFrame(corpo, fg_color="transparent", width=190)
        esq.grid(row=0, column=0, sticky="nsew")
        ui["tree_cfunc"], _ = self._prog_tree(esq, [("f", "Função", 180, "w", True)])
        ui["tree_cfunc"].bind("<<TreeviewSelect>>", lambda _e: self._cb_sel_funcao())
        meio = ctk.CTkFrame(corpo, fg_color="transparent")
        meio.grid(row=0, column=1, sticky="nsew", padx=6)
        ui["tree_exame"], _ = self._prog_tree(meio, [
            ("ex", "Exame", 200, "w", True), ("adm", "Adm.", 45, "center", False),
            ("per", "Periódico", 80, "center", False), ("mud", "Mud.", 45, "center", False),
            ("ret", "Ret.", 45, "center", False), ("dem", "Dem.", 45, "center", False)])
        ui["tree_exame"].bind("<<TreeviewSelect>>", lambda _e: self._cb_sel_exame())
        form = ctk.CTkFrame(corpo, fg_color=COR_CARD, corner_radius=10, border_width=1, border_color=COR_BORDA,
                            width=300)
        form.grid(row=0, column=2, sticky="nsew")
        form.grid_columnconfigure((0, 1), weight=1)
        ui["ex"] = c = {}
        self._beta_rotulo(form, "Exame", 0, 0, columnspan=2)
        c["exame"] = self._beta_entrada(form, 1, 0, colspan=2)
        self._beta_rotulo(form, "Código", 2, 0)
        self._beta_rotulo(form, "Periódico", 2, 1)
        c["codigo"] = self._beta_entrada(form, 3, 0, largura=90)
        c["periodicidade"] = self._beta_combo(form, cb.PERIODICIDADES, 3, 1, editavel=True)
        c["periodicidade"]._beta_ro = False
        ui["ex_vars"] = {}
        for i, (k, rot) in enumerate((("admissional", "Admissional"), ("mudanca", "Mudança de risco"),
                                      ("retorno", "Retorno ao trabalho"), ("demissional", "Demissional"))):
            v = tk.BooleanVar(value=True)
            ctk.CTkCheckBox(form, text=rot, variable=v, font=(FONTE_PADRAO, 11), checkbox_width=18,
                            checkbox_height=18, text_color=COR_TEXTO_PRINCIPAL).grid(
                row=4 + i // 2, column=i % 2, sticky="w", padx=6, pady=(8, 0))
            ui["ex_vars"][k] = v
        bt = ctk.CTkFrame(form, fg_color="transparent")
        bt.grid(row=6, column=0, columnspan=2, sticky="ew", padx=6, pady=10)
        self._beta_botao(bt, "Salvar", self._cb_salvar_exame, principal=True, largura=80)
        self._beta_botao(bt, "Novo", self._cb_novo_exame, largura=70)
        self._beta_botao(bt, "Excluir", self._cb_excluir_exame, largura=70)
        bt2 = ctk.CTkFrame(form, fg_color="transparent")
        bt2.grid(row=7, column=0, columnspan=2, sticky="ew", padx=6)
        self._beta_botao(bt2, "Copiar para as outras funções", self._cb_copiar_para_todas)

        sug = ctk.CTkFrame(corpo, fg_color="transparent")
        sug.grid(row=1, column=0, columnspan=3, sticky="nsew", pady=(8, 0))
        cab = ctk.CTkFrame(sug, fg_color="transparent")
        cab.pack(fill="x", padx=4)
        ctk.CTkLabel(cab, text="Sugestões pelos riscos do PGR Beta (você aceita ou recusa; o médico confere no PDF)",
                     font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(side="left")
        self._beta_botao(cab, "Recusar", self._cb_recusar, lado="right")
        self._beta_botao(cab, "Aceitar todas", lambda: self._cb_aceitar(todas=True), lado="right")
        self._beta_botao(cab, "Aceitar selecionadas", self._cb_aceitar, principal=True, lado="right")
        ui["tree_sug"], _ = self._prog_tree(sug, [("f", "Função", 170, "w", False), ("ex", "Exame sugerido", 220,
                                                                                       "w", False),
                                                  ("m", "Motivo", 500, "w", True)])
        ui["tree_sug"].configure(selectmode="extended")

    def _cb_funcoes(self):
        pgr = self._cb_pgr()
        nomes = [f["nome"] for f in (pgr or {}).get("dados", {}).get("funcoes", [])]
        for e in (self._cb or {}).get("dados", {}).get("exames", []):  # funções que só existem no PCMSO
            if e["funcao"] and normalizar(e["funcao"]) not in [normalizar(n) for n in nomes]:
                nomes.append(e["funcao"])
        return nomes

    def _cb_listar_funcoes(self):
        t = self._cb_ui["tree_cfunc"]
        atual = self._cb_sel["funcao"]
        t.delete(*t.get_children())
        for i, n in enumerate(self._cb_funcoes()):
            t.insert("", "end", iid=n, values=(n,), tags=("par",) if i % 2 else ())
        if atual and t.exists(atual):
            t.selection_set(atual)
        elif t.get_children():
            t.selection_set(t.get_children()[0])

    def _cb_sel_funcao(self):
        sel = self._cb_ui["tree_cfunc"].selection()
        if not sel:
            return
        self._cb_sel["funcao"] = sel[0]
        self._cb_novo_exame()
        self._cb_listar_exames()

    def _cb_exames_da_funcao(self):
        fn = self._cb_sel["funcao"]
        exames = (self._cb or {}).get("dados", {}).get("exames", [])
        return [(i, e) for i, e in enumerate(exames) if fn and normalizar(e["funcao"]) == normalizar(fn)]

    def _cb_listar_exames(self):
        t = self._cb_ui["tree_exame"]
        t.delete(*t.get_children())
        ok = "✓"
        for n, (i, e) in enumerate(self._cb_exames_da_funcao()):
            t.insert("", "end", iid=str(i), values=(
                (f"({e['codigo']}) " if e.get("codigo") else "") + e["exame"], ok if e.get("admissional") else "",
                e.get("periodicidade", ""), ok if e.get("mudanca") else "", ok if e.get("retorno") else "",
                ok if e.get("demissional") else ""), tags=("par",) if n % 2 else ())

    def _cb_sel_exame(self):
        sel = self._cb_ui["tree_exame"].selection()
        if not sel or self._cb is None:
            return
        i = int(sel[0])
        self._cb_sel["exame"] = i
        e = self._cb["dados"]["exames"][i]
        for k, w in self._cb_ui["ex"].items():
            self._beta_set(w, e.get(k, ""))
        for k, v in self._cb_ui["ex_vars"].items():
            v.set(bool(e.get(k)))

    def _cb_novo_exame(self):
        self._cb_sel["exame"] = None
        t = self._cb_ui["tree_exame"]
        t.selection_remove(t.selection())
        for w in self._cb_ui["ex"].values():
            self._beta_set(w, "")
        self._beta_set(self._cb_ui["ex"]["periodicidade"], "12 meses")
        for v in self._cb_ui["ex_vars"].values():
            v.set(True)

    def _cb_salvar_exame(self):
        if not self._cb_exige():
            return
        fn = self._cb_sel["funcao"]
        if not fn:
            messagebox.showinfo("PCMSO Beta", "Escolha a função na lista da esquerda.")
            return
        e = {k: self._beta_get(w) for k, w in self._cb_ui["ex"].items()}
        if not e["exame"]:
            messagebox.showwarning("PCMSO Beta", "Informe o nome do exame.")
            return
        e.update({k: bool(v.get()) for k, v in self._cb_ui["ex_vars"].items()})
        e["funcao"] = fn
        lista = self._cb["dados"]["exames"]
        i = self._cb_sel["exame"]
        if i is None:
            lista.append(e)
            i = len(lista) - 1
        else:
            lista[i] = dict(lista[i], **e)
        self._cb_sel["exame"] = i
        self._cb_marcar_alterado()
        self._cb_listar_exames()
        self._cb_listar_sugestoes()
        self._cb_ui["tree_exame"].selection_set(str(i))

    def _cb_excluir_exame(self):
        i = self._cb_sel["exame"]
        if self._cb is None or i is None:
            return
        del self._cb["dados"]["exames"][i]
        self._cb_marcar_alterado()
        self._cb_novo_exame()
        self._cb_listar_exames()
        self._cb_listar_sugestoes()

    def _cb_copiar_para_todas(self):
        if not self._cb_exige() or not self._cb_sel["funcao"]:
            return
        base = [e for _, e in self._cb_exames_da_funcao()]
        if not base:
            return
        outras = [f for f in self._cb_funcoes() if normalizar(f) != normalizar(self._cb_sel["funcao"])]
        if not messagebox.askyesno("PCMSO Beta", f"Copiar os {len(base)} exames de '{self._cb_sel['funcao']}' para "
                                                 f"{', '.join(outras)}?\nO que já existir nelas fica como está."):
            return
        lista = self._cb["dados"]["exames"]
        for f in outras:
            for e in base:
                if not cb._tem_exame(lista, f, e["exame"]):
                    lista.append(dict(e, funcao=f))
        self._cb_marcar_alterado()
        self._cb_listar_sugestoes()

    def _cb_listar_sugestoes(self):
        t = self._cb_ui["tree_sug"]
        t.delete(*t.get_children())
        if self._cb is None:
            return
        self._cb_sugs = {s["chave"]: s for s in cb.sugestoes(self._cb, self._cb_pgr())}
        for i, s in enumerate(self._cb_sugs.values()):
            t.insert("", "end", iid=s["chave"], values=(s["funcao"], s["exame"], s["motivo"]),
                     tags=("par",) if i % 2 else ())

    def _cb_aceitar(self, todas=False):
        if not self._cb_exige():
            return
        t = self._cb_ui["tree_sug"]
        chaves = list(t.get_children()) if todas else list(t.selection())
        if not chaves:
            messagebox.showinfo("PCMSO Beta", "Selecione uma ou mais sugestões na lista.")
            return
        for k in chaves:
            s = self._cb_sugs[k]
            self._cb["dados"]["exames"].append(cb.novo_exame(s["funcao"], s["exame"], s["codigo"]))
        self._cb_marcar_alterado()
        self._cb_listar_exames()
        self._cb_listar_sugestoes()

    def _cb_recusar(self):
        sel = list(self._cb_ui["tree_sug"].selection())
        if not sel or self._cb is None:
            return
        self._cb.setdefault("recusadas", []).extend(sel)
        self._cb_marcar_alterado()
        self._cb_listar_sugestoes()

    def _cb_marcar_alterado(self):
        """Mudou exame depois de mandar para o médico: volta a ser rascunho."""
        if self._cb.get("status") != "rascunho":
            self._cb["status"] = "rascunho"
        self._cb_gravar()

    # ------------------------------------------------------------------ 3. Plano anual
    def _cb_montar_plano(self, aba):
        ui = self._cb_ui
        tree, form, _ = self._beta_lista_com_form(aba, [
            ("acao", "Ação", 260, "w", True), ("tipo", "Tipo", 90, "w", False),
            ("meses", "Meses", 160, "w", False)], largura_form=410)
        ui["tree_cacao"] = tree
        tree.bind("<<TreeviewSelect>>", lambda _e: self._cb_sel_acao())
        ui["cacao"] = c = {}
        self._beta_rotulo(form, "Ação (ex.: exames periódicos, campanha de vacinação, relatório analítico)", 0, 0,
                          columnspan=2)
        c["acao"] = self._beta_texto(form, 1, 0, altura=70, colspan=2)
        self._beta_rotulo(form, "Tipo", 2, 0)
        self._beta_rotulo(form, "Prioridade (1 a 4)", 2, 1)
        c["tipo"] = self._beta_combo(form, ["Exames", "Campanha", "Relatório", "Treinamento", "Outra"], 3, 0)
        c["prioridade"] = self._beta_combo(form, ["1", "2", "3", "4"], 3, 1)
        self._beta_rotulo(form, "Responsável", 4, 0, columnspan=2)
        c["responsavel"] = self._beta_entrada(form, 5, 0, colspan=2)
        self._beta_rotulo(form, "Meses (vigência do documento)", 6, 0, columnspan=2)
        ui["cmeses_frame"] = ctk.CTkFrame(form, fg_color="transparent")
        ui["cmeses_frame"].grid(row=7, column=0, columnspan=2, sticky="ew", padx=6)
        ui["cmeses_vars"] = {}
        bt = ctk.CTkFrame(form, fg_color="transparent")
        bt.grid(row=8, column=0, columnspan=2, sticky="ew", padx=6, pady=12)
        self._beta_botao(bt, "Salvar ação", self._cb_salvar_acao, principal=True)
        self._beta_botao(bt, "Nova", self._cb_nova_acao)
        self._beta_botao(bt, "Excluir", self._cb_excluir_acao)

    def _cb_montar_meses(self):
        fr = self._cb_ui["cmeses_frame"]
        marcados = {k for k, v in self._cb_ui.get("cmeses_vars", {}).items() if v.get()}
        for w in fr.winfo_children():
            w.destroy()
        self._cb_ui["cmeses_vars"] = {}
        for i, m in enumerate(pgr_beta.meses_vigencia((self._cb or {}).get("emissao"))):
            v = tk.BooleanVar(value=m in marcados)
            ctk.CTkCheckBox(fr, text=m, variable=v, font=(FONTE_PADRAO, 11), checkbox_width=18, checkbox_height=18,
                            text_color=COR_TEXTO_PRINCIPAL, width=110).grid(row=i // 3, column=i % 3, sticky="w",
                                                                             pady=2)
            self._cb_ui["cmeses_vars"][m] = v

    def _cb_listar_plano(self):
        t = self._cb_ui["tree_cacao"]
        t.delete(*t.get_children())
        for i, a in enumerate((self._cb or {}).get("dados", {}).get("plano_acao", [])):
            meses = ", ".join(m.split()[0] for m in a.get("meses", [])) or "—"
            t.insert("", "end", iid=str(i), values=(" ".join((a.get("acao") or "").split()), a.get("tipo", ""), meses),
                     tags=("par",) if i % 2 else ())

    def _cb_sel_acao(self):
        sel = self._cb_ui["tree_cacao"].selection()
        if not sel or self._cb is None:
            return
        i = int(sel[0])
        self._cb_sel["acao"] = i
        a = self._cb["dados"]["plano_acao"][i]
        for k, w in self._cb_ui["cacao"].items():
            self._beta_set(w, a.get(k, ""))
        for m, v in self._cb_ui["cmeses_vars"].items():
            v.set(m in a.get("meses", []))

    def _cb_nova_acao(self):
        self._cb_sel["acao"] = None
        t = self._cb_ui["tree_cacao"]
        t.selection_remove(t.selection())
        for w in self._cb_ui["cacao"].values():
            self._beta_set(w, "")
        for v in self._cb_ui["cmeses_vars"].values():
            v.set(False)

    def _cb_salvar_acao(self):
        if not self._cb_exige():
            return
        a = {k: self._beta_get(w) for k, w in self._cb_ui["cacao"].items()}
        if not a["acao"]:
            return
        a["meses"] = [m for m, v in self._cb_ui["cmeses_vars"].items() if v.get()]
        lista = self._cb["dados"]["plano_acao"]
        i = self._cb_sel["acao"]
        if i is None:
            lista.append(a)
            i = len(lista) - 1
        else:
            lista[i] = dict(lista[i], **a)
        self._cb_sel["acao"] = i
        self._cb_gravar()
        self._cb_listar_plano()
        self._cb_ui["tree_cacao"].selection_set(str(i))

    def _cb_excluir_acao(self):
        i = self._cb_sel["acao"]
        if self._cb is None or i is None:
            return
        del self._cb["dados"]["plano_acao"][i]
        self._cb_gravar()
        self._cb_nova_acao()
        self._cb_listar_plano()

    # ------------------------------------------------------------------ 4. Revisar e gerar
    def _cb_montar_revisao(self, aba):
        ui = self._cb_ui
        topo = ctk.CTkFrame(aba, fg_color="transparent")
        topo.pack(fill="x", padx=4, pady=(4, 6))
        ui["resumo_pend"] = ctk.CTkLabel(topo, text="", font=(FONTE_PADRAO, 13, "bold"),
                                         text_color=COR_TEXTO_PRINCIPAL, anchor="w")
        ui["resumo_pend"].pack(side="left")
        self._beta_botao(topo, "Registrar PDF assinado", self._cb_registrar_aprovacao, lado="right")
        self._beta_botao(topo, "Gerar PDF para o médico", self._cb_gerar, principal=True, lado="right")
        ui["capa"] = ctk.CTkSegmentedButton(topo, values=list(OPCOES_CAPA.values()), selected_color=COR_PRIMARIA,
                                            selected_hover_color=COR_PRIMARIA_HOVER, font=(FONTE_PADRAO, 11))
        ui["capa"].pack(side="right", padx=(0, 10))
        ui["capa"].set(OPCOES_CAPA["A"])
        ui["tree_cpend"], _ = self._prog_tree(aba, [("g", "Situação", 110, "center", False),
                                                    ("t", "O que conferir", 800, "w", True)])
        ui["tree_cpend"].tag_configure("bloqueia", foreground="#dc2626")
        ctk.CTkLabel(aba, text="Fluxo: gerar o PDF → mandar ao médico coordenador → quando ele devolver assinado, "
                               "'Registrar PDF assinado'. Mudou um exame depois disso? Volta a ser rascunho.",
                     font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w").pack(fill="x", padx=6,
                                                                                          pady=(0, 4))

    def _cb_atualizar_revisao(self):
        t = self._cb_ui["tree_cpend"]
        t.delete(*t.get_children())
        if self._cb is None:
            self._cb_ui["resumo_pend"].configure(text="Comece um rascunho para ver as pendências.")
            return
        pend = cb.pendencias(self._cb, self._cb_pgr())
        bloq = sum(1 for g, _ in pend if g == "bloqueia")
        for i, (g, txt) in enumerate(pend):
            t.insert("", "end", values=("Falta" if g == "bloqueia" else "Conferir", txt),
                     tags=(g,) + (("par",) if i % 2 else ()))
        partes = []
        if bloq:
            partes.append(f"{bloq} item(ns) faltando")
        if len(pend) - bloq:
            partes.append(f"{len(pend) - bloq} para conferir")
        self._cb_ui["resumo_pend"].configure(
            text=(" e ".join(partes).capitalize() + (". Dá para gerar." if not bloq else "."))
            if pend else "Tudo certo para gerar.")

    def _cb_gerar(self):
        if not self._cb_exige() or not self._cb_coletar_base():
            return
        pgr = self._cb_pgr()
        if not pgr:
            messagebox.showinfo("PCMSO Beta", "Comece o PGR Beta primeiro: as funções e os riscos vêm dele.")
            return
        pend = cb.pendencias(self._cb, pgr)
        bloq = [t for g, t in pend if g == "bloqueia"]
        if bloq and not messagebox.askyesno("PCMSO Beta", "Ainda falta:\n\n• " + "\n• ".join(bloq[:8]) +
                                            "\n\nGerar o PDF mesmo assim?"):
            self._cb_ui["tabs"].set("4. Revisar e gerar")
            self._cb_atualizar_revisao()
            return
        rotulo = self._cb_ui["capa"].get()
        capa = next((k for k, v in OPCOES_CAPA.items() if v == rotulo), "A")
        config = (getattr(self, "prog_dados", None) or {}).get("config", {})
        store = cb.store_para_gerar(self._cb, pgr, config)
        pasta = os.path.join(self.pasta_saida, "Programas SST", "Beta")

        def tarefa(progresso):
            from core.gerador_programas import gerar
            docx, pdf, avisos = gerar(store, "PCMSO", pasta, capa, progresso=progresso)
            self._cb_ultimo = pdf or docx
            texto = f"PCMSO gerado em:\n{pdf or docx}\n\nMande ao médico coordenador para aprovar e assinar."
            if avisos:
                texto += "\n\n" + "\n".join(avisos)
            return ("info", texto, "PCMSO Beta gerado")

        def concluir(_r):
            if self._cb.get("status") == "rascunho":
                self._cb["status"] = "aguardando"
                self._cb_gravar()
            if getattr(self, "_cb_ultimo", None):
                _abrir_arquivo(self._cb_ultimo)

        self.executar_em_segundo_plano("Gerando PCMSO Beta", tarefa, usa_word=True, ao_concluir=concluir)

    def _cb_registrar_aprovacao(self):
        if not self._cb_exige():
            return
        caminho = filedialog.askopenfilename(title="PDF assinado pelo médico", filetypes=[("PDF", "*.pdf")])
        if not caminho:
            return
        cb.registrar_aprovacao(self._cb, caminho)
        self._cb_gravar()
        messagebox.showinfo("PCMSO Beta", "Aprovação registrada. O PDF assinado foi guardado em "
                                          "programas\\beta\\pcmso_aprovados.")
