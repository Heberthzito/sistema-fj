"""Seções PGR e PCMSO: documento guardado, vencimento, divergências e geração no visual do sistema."""
import os
import subprocess
import sys
import threading
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import customtkinter as ctk

from core import empresas
from core import programas_sst as prog
from core.programas_sst import data_br, data_iso
from ui.tema import *  # noqa: F401,F403
from ui.componentes import linha_cartoes

CORES_SITUACAO = {
    "ok": ("#15803d", "#16a34a"),
    "atencao": ("#b45309", "#f59e0b"),
    "urgente": ("#c2410c", "#f97316"),
    "vencido": ("#b91c1c", "#ef4444"),
    "sem": ("#64748b", "#71717a"),
}
CORES_GRAVIDADE = {"Alta": ("#fee2e2", "#4c1d1d"), "Média": ("#fef3c7", "#4a3a12"), "Baixa": ("#e0f2fe", "#1e3a4a")}
OPCOES_CAPA = {"A": "A · Institucional", "B": "B · Faixa lateral", "C": "C · Com foto"}


def _desenhar_miniatura_capa(cv, letra, tipo, w, h):
    """Desenho simplificado de cada capa, só para escolher (o documento real sai do Word)."""
    azul, azul_claro, cinza, claro = "#1E3A5F", "#E8EEF5", "#55606E", "#93C5FD"
    cv.create_rectangle(0, 0, w, h, fill="#ffffff", outline="")
    if letra == "A":
        cv.create_rectangle(0, 0, w, h * 0.21, fill=azul, outline="")
        cv.create_line(w * .12, h * .09, w * .7, h * .09, fill="#ffffff", width=2)
        cv.create_line(w * .12, h * .14, w * .5, h * .14, fill="#C9D6E8")
        cv.create_text(w * .12, h * .40, text=tipo, anchor="w", fill=azul,
                       font=(FONTE_PADRAO, 15 if len(tipo) <= 3 else 11, "bold"))
        cv.create_line(w * .12, h * .50, w * .75, h * .50, fill=cinza)
        cv.create_line(w * .12, h * .55, w * .4, h * .55, fill="#60A5FA", width=2)
        for i in range(4):
            y = h * (.70 + i * .06)
            cv.create_rectangle(w * .12, y, w * .9, y + h * .045, fill=azul_claro, outline="")
    elif letra == "B":
        cv.create_rectangle(0, 0, w * .34, h, fill=azul, outline="")
        cv.create_text(w * .07, h * .1, text=empresas.sigla_ativa(), anchor="w", fill=claro, font=(FONTE_PADRAO, 8, "bold"))
        cv.create_text(w * .06, h * .55, text=tipo, anchor="w", fill="#ffffff",
                       font=(FONTE_PADRAO, 10 if len(tipo) <= 3 else 7, "bold"))
        cv.create_text(w * .07, h * .9, text="2027", anchor="w", fill=claro, font=(FONTE_PADRAO, 7, "bold"))
        cv.create_line(w * .42, h * .1, w * .85, h * .1, fill=cinza)
        cv.create_line(w * .42, h * .38, w * .92, h * .38, fill=azul, width=3)
        cv.create_line(w * .42, h * .44, w * .8, h * .44, fill=azul, width=3)
        cv.create_line(w * .42, h * .50, w * .62, h * .50, fill="#60A5FA", width=2)
        for i in range(4):
            y = h * (.66 + i * .075)
            cv.create_line(w * .42, y, w * .6, y, fill=cinza)
            cv.create_line(w * .42, y + 5, w * .85, y + 5, fill="#333D4A", width=2)
    else:
        cv.create_rectangle(0, 0, w, h * .48, fill="#3B5B82", outline="")
        # "foto": montanhas estilizadas
        cv.create_polygon(0, h * .48, w * .35, h * .22, w * .6, h * .48, fill="#2B4A70", outline="")
        cv.create_polygon(w * .4, h * .48, w * .75, h * .16, w, h * .4, w, h * .48, fill="#1E3A5F", outline="")
        cv.create_oval(w * .7, h * .06, w * .82, h * .14, fill=claro, outline="")
        cv.create_rectangle(0, h * .48, w, h * .5, fill="#60A5FA", outline="")
        cv.create_text(w * .1, h * .6, text=tipo, anchor="w", fill=azul,
                       font=(FONTE_PADRAO, 13 if len(tipo) <= 3 else 9, "bold"))
        cv.create_line(w * .1, h * .69, w * .8, h * .69, fill=cinza)
        for i in range(3):
            y = h * (.78 + i * .06)
            cv.create_rectangle(w * .1, y, w * .9, y + h * .04, fill=azul_claro, outline="")
    cv.create_rectangle(0, 0, w - 1, h - 1, outline="#cbd5e1")


def _abrir_arquivo(caminho):
    try:
        if sys.platform.startswith("win"):
            os.startfile(os.path.abspath(caminho))  # noqa: S606
        elif sys.platform == "darwin":
            subprocess.Popen(["open", caminho])
        else:
            subprocess.Popen(["xdg-open", caminho])
    except Exception as e:
        messagebox.showerror("Erro", f"Não consegui abrir o arquivo:\n{e}")


class AbaProgramasMixin:
    # ------------------------------------------------------------------ dados
    def _init_programas(self):
        self.prog_dados = prog.carregar()
        self.prog_divergencias = {"itens": [], "fontes": []}
        self._prog_ui = {}
        self._prog_comparando = False

    def _prog_salvar(self):
        try:
            prog.salvar(self.prog_dados)
        except OSError as e:
            messagebox.showerror("Erro", f"Não consegui salvar os dados dos programas:\n{e}")

    # ------------------------------------------------------------------ layout
    def _setup_aba_programas(self):
        for tipo, chave in (("PGR", "pgr"), ("PCMSO", "pcmso")):
            self._prog_montar(tipo, self.frames_secao[chave])
        self._estilizar_tabela_programas(ctk.get_appearance_mode())
        for tipo in prog.TIPOS:
            self._prog_atualizar(tipo)
        self._prog_comparar()

    def _prog_montar(self, tipo, aba):
        ui = {}
        self._prog_ui[tipo] = ui

        # Faixa de situação
        faixa = ctk.CTkFrame(aba, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA, corner_radius=10)
        faixa.pack(fill="x", padx=14, pady=(14, 8))
        ui["pill"] = ctk.CTkLabel(faixa, text="", width=120, height=30, corner_radius=15,
                                  font=(FONTE_PADRAO, 12, "bold"), text_color="#ffffff", fg_color="#64748b")
        ui["pill"].pack(side="left", padx=(12, 10), pady=12)
        ui["situacao"] = ctk.CTkLabel(faixa, text="", font=(FONTE_PADRAO, 13, "bold"),
                                      text_color=COR_TEXTO_PRINCIPAL, anchor="w")
        ui["situacao"].pack(side="left", pady=12)
        ui["arquivo"] = ctk.CTkLabel(faixa, text="", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="e")
        ui["arquivo"].pack(side="right", padx=12)

        grade, ui["cartoes"] = linha_cartoes(aba, ["Emissão", "Validade", "Última atualização", "Divergências"])
        grade.pack(fill="x", padx=14, pady=(0, 8))

        # Barra de ações
        barra = ctk.CTkFrame(aba, fg_color="transparent")
        barra.pack(fill="x", padx=14, pady=(0, 8))

        def botao(texto, cmd, principal=False):
            b = ctk.CTkButton(
                barra, text=texto, height=32, corner_radius=8, font=(FONTE_PADRAO, 12, "bold"),
                fg_color=COR_PRIMARIA if principal else COR_SECUNDARIA,
                hover_color=COR_PRIMARIA_HOVER if principal else COR_SECUNDARIA_HOVER,
                text_color="#ffffff" if principal else COR_TEXTO_SECUNDARIA, command=cmd
            )
            b.pack(side="left", padx=(0, 6))
            return b

        botao("Importar .docx", lambda: self._prog_importar(tipo))
        botao("Editar datas", lambda: self._prog_editar_datas(tipo))
        botao("Abrir original", lambda: self._prog_abrir_original(tipo))
        botao("Gerar documento novo", lambda: self._prog_dialogo_gerar(tipo), principal=True)

        capa = ctk.CTkFrame(aba, fg_color="transparent")
        capa.pack(fill="x", padx=14, pady=(0, 8))
        ctk.CTkLabel(capa, text="Capa:", font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(
            side="left", padx=(0, 8))
        ui["capa"] = ctk.CTkSegmentedButton(
            capa, values=list(OPCOES_CAPA.values()), height=30, font=(FONTE_PADRAO, 12),
            selected_color=COR_PRIMARIA, selected_hover_color=COR_PRIMARIA_HOVER,
            unselected_color=COR_SECUNDARIA, unselected_hover_color=COR_SECUNDARIA_HOVER,
            fg_color=COR_SECUNDARIA, text_color=("#1e293b", "#f4f4f5"),
            command=lambda v, t=tipo: self._prog_escolher_capa(t, v)
        )
        ui["capa"].pack(side="left")
        atual = self.prog_dados["config"].get("capa", {}).get(tipo, "A")
        ui["capa"].set(OPCOES_CAPA.get(atual, OPCOES_CAPA["A"]))
        for texto, cmd in (("Ver as 3 capas (PDF)", lambda: self._prog_ver_capas(tipo)),
                           ("Foto da capa C…", lambda: self._prog_foto_capa(tipo))):
            ctk.CTkButton(capa, text=texto, height=30, corner_radius=8, font=(FONTE_PADRAO, 12),
                          fg_color="transparent", border_width=1, border_color=COR_BORDA,
                          hover_color=COR_SECUNDARIA, text_color=COR_TEXTO_PRINCIPAL, command=cmd).pack(
                side="left", padx=(8, 0))

        # Abas internas
        tabs = ctk.CTkTabview(aba, fg_color=COR_CARD_INTERNO, border_width=1, border_color=COR_BORDA,
                              segmented_button_selected_color=COR_PRIMARIA,
                              segmented_button_selected_hover_color=COR_PRIMARIA_HOVER, corner_radius=10)
        tabs.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        ui["tabs"] = tabs
        t_div = tabs.add("Divergências")
        t_res = tabs.add("Conteúdo")
        t_his = tabs.add("Histórico")

        # --- Divergências
        topo = ctk.CTkFrame(t_div, fg_color="transparent")
        topo.pack(fill="x", padx=4, pady=(0, 6))
        ui["div_fontes"] = ctk.CTkLabel(topo, text="", font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE,
                                        anchor="w", justify="left", wraplength=640)
        ui["div_fontes"].pack(side="left", fill="x", expand=True)
        ui["mostrar_cientes"] = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(topo, text="Mostrar itens com ciência", variable=ui["mostrar_cientes"],
                        font=(FONTE_PADRAO, 11), command=lambda: self._prog_preencher_divergencias(tipo)).pack(
            side="right", padx=(8, 0))
        ctk.CTkButton(topo, text="Comparar de novo", height=28, width=130, corner_radius=8,
                      font=(FONTE_PADRAO, 11, "bold"), fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER,
                      text_color=COR_TEXTO_SECUNDARIA, command=self._prog_comparar).pack(side="right", padx=(8, 0))
        ctk.CTkButton(topo, text="Ciente / reabrir", height=28, width=150, corner_radius=8,
                      font=(FONTE_PADRAO, 11, "bold"), fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER,
                      text_color=COR_TEXTO_SECUNDARIA, command=lambda: self._prog_alternar_ciente(tipo)).pack(
            side="right")
        ui["tree_div"], ui["mold_div"] = self._prog_tree(t_div, [
            ("grav", "Gravidade", 80, "center", False), ("cat", "Tipo", 110, "w", False),
            ("func", "Função", 150, "w", False), ("txt", "Divergência", 520, "w", True),
            ("onde", "Onde corrigir", 200, "w", False)])
        ui["tree_div"].bind("<Double-1>", lambda _e, t=tipo: self._prog_alternar_ciente(t))
        ui["tree_div"].bind("<<TreeviewSelect>>", lambda _e, t=tipo: self._prog_mostrar_detalhe(t))
        ui["detalhe"] = ctk.CTkLabel(t_div, text="Clique numa linha para ler a divergência inteira. "
                                                 "Duas vezes marca que você já está ciente.",
                                     font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w",
                                     justify="left", wraplength=900)
        ui["detalhe"].pack(fill="x", padx=6, pady=(6, 0))

        # --- Conteúdo
        ui["resumo"] = ctk.CTkLabel(t_res, text="", font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_PRINCIPAL,
                                    anchor="w", justify="left", wraplength=980)
        ui["resumo"].pack(fill="x", padx=6, pady=(0, 6))
        if tipo == "PGR":
            cols = [("ag", "Agente", 300, "w", True), ("tipo", "Tipo", 100, "w", False),
                    ("nivel", "Nível", 100, "center", False), ("cls", "Classificação", 120, "center", False),
                    ("cargos", "Cargos", 320, "w", False)]
        else:
            cols = [("func", "Função", 170, "w", False), ("ex", "Exame", 280, "w", True),
                    ("adm", "Adm.", 60, "center", False), ("per", "Periódico", 90, "center", False),
                    ("mud", "Mud. risco", 80, "center", False), ("ret", "Retorno", 70, "center", False),
                    ("dem", "Dem.", 60, "center", False)]
        ui["tree_res"], ui["mold_res"] = self._prog_tree(t_res, cols)

        # --- Histórico
        ui["tree_his"], ui["mold_his"] = self._prog_tree(t_his, [
            ("v", "Versão", 70, "center", False), ("em", "Emissão", 100, "center", False),
            ("val", "Validade", 100, "center", False), ("imp", "Importado em", 140, "center", False),
            ("resp", "Responsável", 200, "w", False), ("obs", "Observação", 360, "w", True)])

    def _prog_tree(self, parent, colunas, altura=None):
        moldura = tk.Frame(parent, bd=0, highlightthickness=0)
        moldura.pack(fill="both", expand=altura is None, padx=4, pady=(0, 4))
        tree = ttk.Treeview(moldura, columns=[c[0] for c in colunas], show="headings", style="Prog.Treeview",
                            selectmode="browse", height=altura or 10)
        for chave, titulo, larg, anc, estica in colunas:
            tree.heading(chave, text=titulo)
            tree.column(chave, width=larg, minwidth=40, anchor=anc, stretch=estica)
        sb = ctk.CTkScrollbar(moldura, command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        moldura.grid_rowconfigure(0, weight=1)
        moldura.grid_columnconfigure(0, weight=1)
        return tree, moldura

    def _estilizar_tabela_programas(self, modo: str):
        if not getattr(self, "_prog_ui", None):
            return
        escuro = str(modo).lower() == "dark"
        fundo, texto, cab, cab_txt, borda, alt = (
            ("#1e1e23", "#e4e4e7", "#32323a", "#f4f4f5", "#36363e", "#242429") if escuro else
            ("#ffffff", "#1e293b", "#e2e8f0", "#0f172a", "#cbd5e1", "#f8fafc")
        )
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.layout("Prog.Treeview", [("Prog.Treeview.treearea", {"sticky": "nswe"})])
        st.configure("Prog.Treeview", background=fundo, fieldbackground=fundo, foreground=texto,
                     rowheight=26, borderwidth=0, font=(FONTE_PADRAO, 10))
        st.configure("Prog.Treeview.Heading", background=cab, foreground=cab_txt, relief="flat",
                     font=(FONTE_PADRAO, 10, "bold"))
        st.map("Prog.Treeview.Heading", background=[("active", borda)])
        st.map("Prog.Treeview", background=[("selected", "#1d4ed8" if escuro else "#bfdbfe")],
               foreground=[("selected", "#ffffff" if escuro else "#0f172a")])
        i = 1 if escuro else 0
        for ui in self._prog_ui.values():
            for chave in ("tree_div", "tree_res", "tree_his"):
                tree = ui.get(chave)
                if tree is None:
                    continue
                tree.tag_configure("par", background=alt)
                for g, cores in CORES_GRAVIDADE.items():
                    tree.tag_configure(g, background=cores[i])
                tree.tag_configure("ciente", foreground="#94a3b8" if not escuro else "#71717a")
            for chave in ("mold_div", "mold_res", "mold_his", "mold_anx"):
                if ui.get(chave) is not None:
                    ui[chave].configure(bg=fundo)
        betas = list((getattr(self, "_beta_ui", None) or {}).items()) + list((getattr(self, "_cb_ui", None) or {}).items())
        for chave, tree in betas:  # PGR Beta e PCMSO Beta
            if chave.startswith("tree_"):
                tree.tag_configure("par", background=alt)
                tree.master.configure(bg=fundo)

    # ------------------------------------------------------------------ atualização da tela
    def _prog_atualizar(self, tipo):
        ui = self._prog_ui.get(tipo)
        if not ui:
            return
        sit = prog.situacao(self.prog_dados, tipo)
        v = prog.versao_atual(self.prog_dados, tipo)
        ui["pill"].configure(text=sit["rotulo"], fg_color=CORES_SITUACAO[sit["nivel"]])
        ui["situacao"].configure(text=sit["texto"] if v else f"Nenhum {tipo} importado. Use 'Importar .docx'.")
        ui["arquivo"].configure(text=os.path.basename(v["arquivo"]) if v else "")
        c = ui["cartoes"]
        c["Emissão"].configure(text=data_br(v["emissao"]) if v else "—")
        c["Validade"].configure(text=data_br(v["validade"]) if v else "—",
                                text_color=CORES_SITUACAO[sit["nivel"]] if v else COR_TEXTO_PRINCIPAL)
        c["Última atualização"].configure(
            text=data_br((v.get("atualizado_em") or v.get("importado_em") or "")[:10]) if v else "—")

        # Conteúdo
        tree = ui["tree_res"]
        tree.delete(*tree.get_children())
        if v:
            d = v["dados"]
            emp = d.get("empresa", {})
            linhas = [f"{emp.get('razao_social', '')}  ·  CNPJ {emp.get('cnpj', '')}  ·  Grau de risco "
                      f"{emp.get('grau_risco', '')}"]
            if tipo == "PGR":
                rt = d.get("responsavel_tecnico", {})
                linhas.append(f"Responsável técnico: {rt.get('nome', '')} – {rt.get('titulo', '')} "
                              f"(registro {rt.get('registro', '')})")
                linhas.append("Funções: " + ", ".join(f["nome"] for f in d.get("funcoes", [])))
                epis = d.get("epis", {})
                linhas.append("EPIs: " + ", ".join(epis.get("recomendados", [])))
                linhas.append("CAs: " + (", ".join(epis.get("cas", [])) or "não informados"))
                linhas.append("EPCs: " + ", ".join(d.get("epcs", {}).get("recomendados", [])))
                linhas.append(f"Plano de ação: {len(d.get('plano_acao', []))} ações  ·  "
                              f"Medições: {len(d.get('medicoes', []))}  ·  Fotos: {len(v.get('fotos', []))}")
                for k, r in enumerate(d.get("riscos", [])):
                    tree.insert("", "end", values=(r["agente"], r.get("tipo", ""), r.get("nivel", ""),
                                                   r.get("classificacao", ""), ", ".join(r.get("cargos", []))),
                                tags=("par",) if k % 2 else ())
            else:
                mc = d.get("medico_coordenador", {})
                nome = mc.get("nome_assinatura") or mc.get("nome", "")
                linhas.append(f"Médico coordenador: {nome.title() if nome.isupper() else nome} – CRM {mc.get('crm', '')}"
                              + ("  ·  assinado digitalmente" if mc.get("assinado_digitalmente") else ""))
                linhas.append("Examinadores: " + ", ".join(f"{m['nome']} (CRM {m['crm']})"
                                                           for m in d.get("medicos_examinadores", [])))
                linhas.append("Funções: " + ", ".join(f["nome"] for f in d.get("funcoes", [])))
                linhas.append("Riscos considerados: " + ", ".join(r["agente"] for r in d.get("riscos", [])))
                ok = "✓"
                for k, e in enumerate(d.get("exames", [])):
                    tree.insert("", "end", values=(e["funcao"], e["exame"], ok if e["admissional"] else "",
                                                   e["periodicidade"], ok if e["mudanca"] else "",
                                                   ok if e["retorno"] else "", ok if e["demissional"] else ""),
                                tags=("par",) if k % 2 else ())
            ui["resumo"].configure(text="\n".join(linhas))
        else:
            ui["resumo"].configure(text="Importe o documento para ver o conteúdo aqui.")

        # Histórico e laudos
        th = ui["tree_his"]
        th.delete(*th.get_children())
        for ver in reversed(self.prog_dados[tipo]["versoes"]):
            th.insert("", "end", values=(f"{ver['numero']:02d}", data_br(ver.get("emissao")),
                                         data_br(ver.get("validade")), data_br(ver.get("importado_em", "")[:10]) +
                                         ver.get("importado_em", "")[10:], ver.get("responsavel", ""),
                                         ver.get("observacao", "")))
        self._prog_preencher_divergencias(tipo)
        self._prog_atualizar_badges()
        if hasattr(self, "_prog_atualizar_aviso_inicio"):
            self._prog_atualizar_aviso_inicio()

    def _prog_itens(self, tipo, incluir_cientes=False):
        cientes = set(self.prog_dados[tipo].get("cientes", []))
        itens = [i for i in self.prog_divergencias["itens"] if i["programa"] == tipo]
        if not incluir_cientes:
            itens = [i for i in itens if i["id"] not in cientes]
        return itens, cientes

    def _prog_preencher_divergencias(self, tipo):
        ui = self._prog_ui.get(tipo)
        if not ui:
            return
        mostrar = ui["mostrar_cientes"].get()
        itens, cientes = self._prog_itens(tipo, mostrar)
        tree = ui["tree_div"]
        tree.delete(*tree.get_children())
        for i in itens:
            tags = [i["gravidade"]]
            if i["id"] in cientes:
                tags = ["ciente"]
            tree.insert("", "end", iid=i["id"], values=(i["gravidade"] + (" (ciente)" if i["id"] in cientes else ""),
                                                        i["categoria"], i["funcao"], i["texto"], i["onde"]),
                        tags=tags)
        abertos, _ = self._prog_itens(tipo, False)
        altas = sum(1 for i in abertos if i["gravidade"] == "Alta")
        txt = str(len(abertos)) if not altas else f"{len(abertos)} ({altas} altas)"
        if self._prog_comparando:
            txt = "…"
        ui["cartoes"]["Divergências"].configure(text=txt, text_color=COR_ERRO_TEXTO if altas else COR_TEXTO_PRINCIPAL)
        fontes = self.prog_divergencias.get("fontes") or []
        ui["div_fontes"].configure(
            text=("Comparando…" if self._prog_comparando else
                  "Comparado com: " + ", ".join(fontes) if fontes else "Ainda não comparado."))
        try:
            ui["tabs"]._segmented_button._buttons_dict["Divergências"].configure(
                text=f"Divergências ({len(abertos)})")
        except Exception:
            pass

    def _prog_mostrar_detalhe(self, tipo):
        ui = self._prog_ui[tipo]
        sel = ui["tree_div"].selection()
        if not sel:
            return
        item = next((i for i in self.prog_divergencias["itens"] if i["id"] == sel[0]), None)
        if item:
            ui["detalhe"].configure(text=f"{item['gravidade']} · {item['categoria']} · {item['funcao']}\n"
                                         f"{item['texto']}\nOnde corrigir: {item['onde']}")

    def _prog_alternar_ciente(self, tipo):
        ui = self._prog_ui[tipo]
        sel = ui["tree_div"].selection()
        if not sel:
            messagebox.showinfo("Divergências", "Selecione uma linha primeiro.")
            return
        cientes = self.prog_dados[tipo].setdefault("cientes", [])
        if sel[0] in cientes:
            cientes.remove(sel[0])
        else:
            cientes.append(sel[0])
        self._prog_salvar()
        self._prog_preencher_divergencias(tipo)
        self._prog_atualizar_badges()
        if hasattr(self, "_prog_atualizar_aviso_inicio"):
            self._prog_atualizar_aviso_inicio()

    def _prog_atualizar_badges(self):
        if not hasattr(self, "_definir_badge_menu"):
            return
        for tipo, chave in (("PGR", "pgr"), ("PCMSO", "pcmso")):
            if chave not in getattr(self, "botoes_menu", {}):
                continue
            sit = prog.situacao(self.prog_dados, tipo)
            altas = sum(1 for i in self._prog_itens(tipo)[0] if i["gravidade"] == "Alta")
            if sit["nivel"] == "vencido":
                texto = "vencido"
            elif sit["nivel"] in ("atencao", "urgente"):
                texto = f"{sit['dias']}d"
            elif sit["nivel"] == "sem":
                texto = "importar"
            elif altas:
                texto = f"{altas} !"
            else:
                texto = ""
            self._definir_badge_menu(chave, texto)

    # ------------------------------------------------------------------ comparação (segundo plano)
    def _prog_comparar(self):
        if self._prog_comparando:
            return
        self._prog_comparando = True
        for t in prog.TIPOS:
            self._prog_preencher_divergencias(t)
        dados = self.prog_dados

        def alvo():
            try:
                from core.comparador_programas import comparar
                res = comparar(dados)
            except Exception as e:  # noqa: BLE001
                import logging
                logging.error(f"Falha ao comparar PGR/PCMSO: {e}")
                res = {"itens": [], "fontes": [f"erro ao comparar: {e}"]}
            self.after(0, lambda: self._prog_comparado(res))

        threading.Thread(target=alvo, daemon=True).start()

    def _prog_comparado(self, res):
        self._prog_comparando = False
        self.prog_divergencias = res
        for t in prog.TIPOS:
            self._prog_preencher_divergencias(t)
        self._prog_atualizar_badges()
        if hasattr(self, "_prog_atualizar_aviso_inicio"):
            self._prog_atualizar_aviso_inicio()

    # ------------------------------------------------------------------ ações
    def _prog_importar(self, tipo):
        caminho = filedialog.askopenfilename(
            title=f"Escolha o {tipo} (.docx)", filetypes=[("Documento do Word", "*.docx")])
        if not caminho:
            return

        def tarefa(progresso):
            progresso(0, 0, "Lendo o documento…")
            return prog.ler_programa(caminho, tipo)

        def concluir(res):
            tipo_lido, dados, emissao, validade, fotos = res
            if tipo_lido != tipo:
                pass
            self._prog_dialogo_confirmar(tipo, caminho, dados, emissao, validade, fotos)

        def wrapper(progresso):
            r = tarefa(progresso)
            self._prog_resultado_leitura = r
            return ("info", "", None)

        self.executar_em_segundo_plano(
            f"Lendo {tipo}", wrapper,
            ao_concluir=lambda _r: concluir(self._prog_resultado_leitura))

    def _prog_dialogo(self, titulo, campos, texto_info="", ao_confirmar=None):
        """Janela simples com campos de texto. campos = [(chave, rótulo, valor)]."""
        win = ctk.CTkToplevel(self)
        win.title(titulo)
        win.geometry("560x" + str(200 + 62 * len(campos) + (90 if texto_info else 0)))
        win.transient(self)
        win.after(100, win.grab_set)
        ctk.CTkLabel(win, text=titulo, font=(FONTE_PADRAO, 16, "bold"), text_color=COR_TEXTO_PRINCIPAL).pack(
            anchor="w", padx=20, pady=(18, 6))
        if texto_info:
            ctk.CTkLabel(win, text=texto_info, font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE,
                         justify="left", anchor="w", wraplength=510).pack(fill="x", padx=20, pady=(0, 8))
        entradas = {}
        for chave, rotulo, valor in campos:
            ctk.CTkLabel(win, text=rotulo, font=(FONTE_PADRAO, 12, "bold"), text_color=COR_TEXTO_PRINCIPAL,
                         anchor="w").pack(fill="x", padx=20, pady=(6, 0))
            e = ctk.CTkEntry(win, height=32, fg_color=COR_INPUT, border_color=COR_BORDA,
                             text_color=COR_TEXTO_PRINCIPAL)
            e.insert(0, valor or "")
            e.pack(fill="x", padx=20)
            entradas[chave] = e
        rod = ctk.CTkFrame(win, fg_color="transparent")
        rod.pack(fill="x", padx=20, pady=16, side="bottom")

        def ok():
            valores = {k: e.get().strip() for k, e in entradas.items()}
            if ao_confirmar and ao_confirmar(valores) is False:
                return
            win.grab_release()
            win.destroy()

        ctk.CTkButton(rod, text="Salvar", height=36, font=(FONTE_PADRAO, 13, "bold"), fg_color=COR_PRIMARIA,
                      hover_color=COR_PRIMARIA_HOVER, command=ok).pack(side="right")
        ctk.CTkButton(rod, text="Cancelar", height=36, font=(FONTE_PADRAO, 13), fg_color=COR_SECUNDARIA,
                      hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      command=lambda: (win.grab_release(), win.destroy())).pack(side="right", padx=8)
        return win

    def _prog_validar_datas(self, valores):
        try:
            em = data_iso(valores.get("emissao"))
            val = data_iso(valores.get("validade"))
        except ValueError:
            messagebox.showwarning("Datas", "Use datas no formato dd/mm/aaaa.")
            return None
        if not val:
            messagebox.showwarning("Datas", "Informe a data de validade.")
            return None
        if em and val <= em:
            messagebox.showwarning("Datas", "A validade precisa ser depois da emissão.")
            return None
        return em, val

    def _prog_dialogo_confirmar(self, tipo, caminho, dados, emissao, validade, fotos):
        if tipo == "PGR":
            resp = dados.get("responsavel_tecnico", {}).get("nome", "")
            resumo = (f"{len(dados.get('funcoes', []))} funções, {len(dados.get('riscos', []))} riscos, "
                      f"{len(dados.get('epis', {}).get('recomendados', []))} EPIs, "
                      f"{len(dados.get('plano_acao', []))} ações e {len(fotos)} fotos encontrados.")
        else:
            mc = dados.get("medico_coordenador", {})
            resp = (mc.get("nome_assinatura") or mc.get("nome", "")).title()
            resumo = (f"{len(dados.get('funcoes', []))} funções e {len(dados.get('exames', []))} linhas de exame "
                      f"encontradas.")
        texto = (f"Arquivo: {os.path.basename(caminho)}\n{resumo}\n"
                 f"Confira as datas. A validade sugerida vem do texto da capa"
                 f"{' (' + dados.get('validade_texto') + ')' if dados.get('validade_texto') else ''}.")

        def salvar(valores):
            datas = self._prog_validar_datas(valores)
            if not datas:
                return False
            prog.adicionar_versao(self.prog_dados, tipo, caminho, dados, datas[0], datas[1],
                                  valores.get("responsavel", ""), valores.get("observacao", ""), fotos)
            self._prog_salvar()
            self._prog_atualizar(tipo)
            self._prog_comparar()
            self.registrar_atividade(f"{tipo} importado (validade {valores.get('validade')})")
            return True

        self._prog_dialogo(f"Importar {tipo}", [
            ("emissao", "Data de emissão (dd/mm/aaaa)", data_br(emissao)),
            ("validade", "Validade (dd/mm/aaaa)", data_br(validade)),
            ("responsavel", "Responsável", resp),
            ("observacao", "Observação da versão", "Documento importado"),
        ], texto, salvar)

    def _prog_editar_datas(self, tipo):
        v = prog.versao_atual(self.prog_dados, tipo)
        if not v:
            messagebox.showinfo(tipo, f"Importe o {tipo} primeiro.")
            return

        def salvar(valores):
            datas = self._prog_validar_datas(valores)
            if not datas:
                return False
            prog.atualizar_datas(self.prog_dados, tipo, datas[0], datas[1], valores.get("responsavel"),
                                 valores.get("observacao"))
            self._prog_salvar()
            self._prog_atualizar(tipo)
            return True

        self._prog_dialogo(f"Datas do {tipo}", [
            ("emissao", "Data de emissão (dd/mm/aaaa)", data_br(v.get("emissao"))),
            ("validade", "Validade (dd/mm/aaaa)", data_br(v.get("validade"))),
            ("responsavel", "Responsável", v.get("responsavel", "")),
            ("observacao", "Observação da versão", v.get("observacao", "")),
        ], "A 'última atualização' passa a ser hoje.", salvar)

    def _prog_abrir_original(self, tipo):
        v = prog.versao_atual(self.prog_dados, tipo)
        if not v or not os.path.exists(v["arquivo"]):
            messagebox.showinfo(tipo, "Arquivo original não encontrado.")
            return
        _abrir_arquivo(v["arquivo"])

    def _prog_escolher_capa(self, tipo, rotulo):
        letra = next((k for k, v in OPCOES_CAPA.items() if v == rotulo), "A")
        self.prog_dados["config"].setdefault("capa", {})[tipo] = letra
        self._prog_salvar()

    def _prog_foto_capa(self, tipo):
        caminho = filedialog.askopenfilename(title="Foto para a capa C",
                                             filetypes=[("Imagens", "*.jpg *.jpeg *.png")])
        if not caminho:
            return
        self.prog_dados["config"].setdefault("foto_capa", {})[tipo] = caminho
        self._prog_salvar()
        messagebox.showinfo("Capa", "Foto escolhida. Use 'Ver as 3 capas' para conferir.")

    def _prog_pasta_saida(self):
        return os.path.join(self.pasta_saida, "Programas SST")

    def _prog_ver_capas(self, tipo):
        if not prog.versao_atual(self.prog_dados, tipo):
            messagebox.showinfo(tipo, f"Importe o {tipo} primeiro.")
            return
        dados = self.prog_dados
        pasta = self._prog_pasta_saida()

        def tarefa(progresso):
            from core.gerador_programas import gerar_previas_capas
            progresso(0, 0, "Montando as 3 capas…")
            arquivos = gerar_previas_capas(dados, tipo, pasta)
            self._prog_ultimo = arquivos[0] if arquivos else None
            return ("info", "", f"Capas do {tipo} geradas")

        self.executar_em_segundo_plano(f"Capas do {tipo}", tarefa, usa_word=True,
                                       ao_concluir=lambda _r: self._prog_ultimo and _abrir_arquivo(self._prog_ultimo))

    def _prog_dialogo_gerar(self, tipo):
        """Antes de gerar: campo para escolher os laudos (PDF) que vão no final do mesmo PDF do programa."""
        if not prog.versao_atual(self.prog_dados, tipo):
            messagebox.showinfo(tipo, f"Importe o {tipo} primeiro.")
            return
        laudos = [dict(a) for a in self.prog_dados[tipo].get("anexos", []) if os.path.exists(a.get("arquivo", ""))]
        win = ctk.CTkToplevel(self)
        win.title(f"Gerar {tipo}")
        win.geometry("640x740")
        win.transient(self)
        win.after(100, win.grab_set)
        ctk.CTkLabel(win, text=f"Gerar {tipo}", font=(FONTE_PADRAO, 16, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(anchor="w", padx=20, pady=(18, 2))
        versao = prog.versao_atual(self.prog_dados, tipo)
        ctk.CTkLabel(win, text="Responsável pela empresa", font=(FONTE_PADRAO, 12, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL, anchor="w").pack(fill="x", padx=20, pady=(6, 0))
        ent_resp = ctk.CTkEntry(win, height=32, fg_color=COR_INPUT, border_color=COR_BORDA,
                                text_color=COR_TEXTO_PRINCIPAL)
        ent_resp.insert(0, versao["dados"].get("empresa", {}).get("responsavel", ""))
        ent_resp.pack(fill="x", padx=20)
        ctk.CTkLabel(win, text="Sai na identificação e na assinatura do documento. Se mudou, escreva o novo nome.",
                     font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, anchor="w").pack(fill="x", padx=20,
                                                                                        pady=(2, 10))
        # ---- Capa do documento: 3 cartões clicáveis
        ctk.CTkLabel(win, text="Capa do documento", font=(FONTE_PADRAO, 12, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL, anchor="w").pack(fill="x", padx=20, pady=(0, 4))
        capa_escolhida = {"letra": self.prog_dados["config"].get("capa", {}).get(tipo, "A")}
        linha_capas = ctk.CTkFrame(win, fg_color="transparent")
        linha_capas.pack(fill="x", padx=20)
        cartoes = {}

        def marcar_capa(letra):
            capa_escolhida["letra"] = letra
            for l, (card, lbl) in cartoes.items():
                ativo = l == letra
                card.configure(border_color=COR_PRIMARIA if ativo else COR_BORDA, border_width=3 if ativo else 1)
                lbl.configure(text=("✓ " if ativo else "") + OPCOES_CAPA[l],
                              text_color=COR_DESTAQUE if ativo else COR_TEXTO_SUAVE,
                              font=(FONTE_PADRAO, 11, "bold" if ativo else "normal"))

        for letra in OPCOES_CAPA:
            card = ctk.CTkFrame(linha_capas, fg_color=COR_CARD_INTERNO, corner_radius=10, border_width=1,
                                border_color=COR_BORDA, cursor="hand2")
            card.pack(side="left", padx=(0, 10))
            cv = tk.Canvas(card, width=96, height=136, highlightthickness=0, bd=0, cursor="hand2")
            cv.pack(padx=12, pady=(10, 4))
            _desenhar_miniatura_capa(cv, letra, tipo, 96, 136)
            lbl = ctk.CTkLabel(card, text=OPCOES_CAPA[letra], font=(FONTE_PADRAO, 11), cursor="hand2")
            lbl.pack(pady=(0, 8))
            for wdg in (card, cv, lbl):
                wdg.bind("<Button-1>", lambda _e, l=letra: marcar_capa(l))
            cartoes[letra] = (card, lbl)
        marcar_capa(capa_escolhida["letra"])
        ctk.CTkButton(win, text="Ver as 3 capas de verdade (PDF)", height=26, corner_radius=8,
                      font=(FONTE_PADRAO, 11), fg_color="transparent", hover_color=COR_SECUNDARIA,
                      text_color=COR_DESTAQUE, anchor="w",
                      command=lambda: self._prog_ver_capas(tipo)).pack(anchor="w", padx=14, pady=(2, 10))

        ctk.CTkLabel(win, text="Laudos para anexar (PDF). Eles entram no final do mesmo PDF do programa, "
                               "na ordem da lista. Deixe vazio para gerar só o programa.",
                     font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, justify="left", anchor="w",
                     wraplength=590).pack(fill="x", padx=20, pady=(0, 8))
        moldura = tk.Frame(win, bd=0, highlightthickness=0)
        moldura.pack(fill="both", expand=True, padx=20)
        k = 1 if ctk.get_appearance_mode() == "Dark" else 0
        lista = tk.Listbox(moldura, activestyle="none", font=(FONTE_PADRAO, 11), height=8, bd=0,
                           highlightthickness=1, bg=COR_INPUT[k], fg=COR_TEXTO_PRINCIPAL[k],
                           highlightbackground=COR_BORDA[k], highlightcolor=COR_BORDA[k],
                           selectbackground="#1d4ed8" if k else "#bfdbfe",
                           selectforeground="#ffffff" if k else "#0f172a", selectmode="extended")
        lista.pack(fill="both", expand=True)

        def recarregar():
            lista.delete(0, "end")
            for a in laudos:
                lista.insert("end", f"  {a.get('titulo') or os.path.basename(a['arquivo'])}")

        def adicionar():
            arqs = filedialog.askopenfilenames(parent=win, title="Escolha o(s) laudo(s)", filetypes=[("PDF", "*.pdf")])
            for c in arqs:
                laudos.append({"arquivo": c, "titulo": os.path.splitext(os.path.basename(c))[0], "novo": True})
            recarregar()

        def remover():
            for i in reversed(lista.curselection()):
                del laudos[i]
            recarregar()

        botoes = ctk.CTkFrame(win, fg_color="transparent")
        botoes.pack(fill="x", padx=20, pady=(8, 0))
        for txt, cmd in (("Adicionar laudo (PDF)", adicionar), ("Remover selecionado", remover)):
            ctk.CTkButton(botoes, text=txt, height=30, corner_radius=8, font=(FONTE_PADRAO, 11),
                          fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER,
                          text_color=COR_TEXTO_SECUNDARIA, command=cmd).pack(side="left", padx=(0, 6))
        rod = ctk.CTkFrame(win, fg_color="transparent")
        rod.pack(fill="x", padx=20, pady=16)

        def confirmar():
            novo = ent_resp.get().strip()
            if not novo:
                messagebox.showwarning(f"Gerar {tipo}", "Informe o responsável pela empresa.", parent=win)
                return
            empresa = versao["dados"].setdefault("empresa", {})
            if novo != empresa.get("responsavel", ""):
                empresa["responsavel"] = novo
                versao["atualizado_em"] = datetime.now().strftime("%Y-%m-%d %H:%M")
            # guarda uma cópia dos laudos na pasta do programa e lembra a escolha para a próxima vez
            escolhidos = []
            for a in laudos:
                if a.pop("novo", False):
                    prog.adicionar_anexo(self.prog_dados, tipo, a["arquivo"], a["titulo"])
                    a = dict(self.prog_dados[tipo]["anexos"][-1])
                escolhidos.append({"arquivo": a["arquivo"], "titulo": a.get("titulo", "")})
            self.prog_dados[tipo]["anexos"] = escolhidos
            self.prog_dados["config"].setdefault("capa", {})[tipo] = capa_escolhida["letra"]
            ui_capa = self._prog_ui.get(tipo, {}).get("capa")
            if ui_capa is not None:
                ui_capa.set(OPCOES_CAPA[capa_escolhida["letra"]])
            self._prog_salvar()
            self._prog_atualizar(tipo)
            win.grab_release()
            win.destroy()
            self._prog_gerar(tipo, escolhidos)

        ctk.CTkButton(rod, text="Gerar documento", height=34, corner_radius=8, font=(FONTE_PADRAO, 12, "bold"),
                      fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER, text_color="#ffffff",
                      command=confirmar).pack(side="right")
        ctk.CTkButton(rod, text="Cancelar", height=34, corner_radius=8, font=(FONTE_PADRAO, 12),
                      fg_color=COR_SECUNDARIA, hover_color=COR_SECUNDARIA_HOVER, text_color=COR_TEXTO_SECUNDARIA,
                      command=lambda: (win.grab_release(), win.destroy())).pack(side="right", padx=(0, 8))
        recarregar()
        self._prog_lista_laudos = lista  # usado nos testes

    def _prog_gerar(self, tipo, laudos=None):
        if not prog.versao_atual(self.prog_dados, tipo):
            messagebox.showinfo(tipo, f"Importe o {tipo} primeiro.")
            return
        dados = self.prog_dados
        capa = dados["config"].get("capa", {}).get(tipo, "A")
        pasta = self._prog_pasta_saida()

        def tarefa(progresso):
            from core.gerador_programas import gerar
            docx, pdf, avisos = gerar(dados, tipo, pasta, capa, progresso=progresso, laudos=laudos)
            self._prog_ultimo = pdf or docx
            texto = f"{tipo} gerado em:\n{pdf or docx}"
            if avisos:
                texto += "\n\n" + "\n".join(avisos)
            texto += ("\n\nLembre: o documento novo precisa ser assinado de novo pelo "
                      + ("técnico responsável." if tipo == "PGR" else "médico coordenador."))
            return ("info", texto, f"{tipo} gerado no visual novo (capa {capa})")

        self.executar_em_segundo_plano(f"Gerando {tipo}", tarefa, usa_word=True,
                                       ao_concluir=lambda _r: self._prog_ultimo and _abrir_arquivo(self._prog_ultimo))

    # ------------------------------------------------------------------ aviso na tela de Início
    def _prog_montar_aviso_inicio(self, parent):
        card = ctk.CTkFrame(parent, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=12)
        card.pack(fill="x", pady=(0, 14))
        ctk.CTkLabel(card, text="Programas de SST", font=(FONTE_PADRAO, 13, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL).pack(side="left", padx=(16, 12), pady=10)
        self._prog_avisos_inicio = {}
        for tipo, chave in (("PGR", "pgr"), ("PCMSO", "pcmso")):
            item = ctk.CTkFrame(card, fg_color=COR_CARD_INTERNO, corner_radius=8, cursor="hand2")
            item.pack(side="left", padx=(0, 10), pady=8)
            pill = ctk.CTkLabel(item, text=tipo, height=24, corner_radius=12, font=(FONTE_PADRAO, 11, "bold"),
                                text_color="#ffffff", fg_color="#64748b", cursor="hand2")
            pill.pack(side="left", padx=(8, 8), pady=6)
            lbl = ctk.CTkLabel(item, text="", font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_PRINCIPAL,
                               cursor="hand2")
            lbl.pack(side="left", padx=(0, 10))
            for w in (item, pill, lbl):
                w.bind("<Button-1>", lambda _e, c=chave: self.mostrar_secao(c))
            self._prog_avisos_inicio[tipo] = (pill, lbl)
        self._prog_atualizar_aviso_inicio()

    def _prog_atualizar_aviso_inicio(self):
        avisos = getattr(self, "_prog_avisos_inicio", None)
        if not avisos or not hasattr(self, "prog_dados"):
            return
        for tipo, (pill, lbl) in avisos.items():
            sit = prog.situacao(self.prog_dados, tipo)
            abertos = self._prog_itens(tipo)[0] if hasattr(self, "prog_divergencias") else []
            altas = sum(1 for i in abertos if i["gravidade"] == "Alta")
            txt = sit["texto"] if sit["nivel"] != "sem" else "não importado"
            if altas:
                txt += f"  ·  {altas} divergência{'s' if altas > 1 else ''} alta{'s' if altas > 1 else ''}"
            pill.configure(fg_color=CORES_SITUACAO[sit["nivel"]], text=f"{tipo} · {sit['rotulo']}")
            lbl.configure(text=txt)
