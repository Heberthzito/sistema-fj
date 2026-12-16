"""Ficha de EPI > painel "Empresas / obras".

As marcações salvas (pela aba DP > Marcar por PDF ou por Gerar em Lote)
aparecem aqui. Marcar uma empresa marca as fichas de todos que estão nela e
mostra as pessoas ao lado para conferir; quem não tem ficha ganha uma com um clique.
"""
import os
import re

import customtkinter as ctk
from tkinter import messagebox

from core import alocacao
from core.ficha_epi_nova import criar_ficha_epi_nova
from core.listas_empresas import normalizar_nome
from ui.tema import *  # noqa: F401,F403


class AbaEPIEmpresasMixin:
    def _setup_painel_empresas_epi(self, parent):
        self.vars_epi_empresas = {}
        self._epi_auto_marcadas = set()  # fichas marcadas por causa de uma empresa

        painel = ctk.CTkFrame(parent, width=300, fg_color=COR_CARD_INTERNO, border_width=1,
                              border_color=COR_BORDA, corner_radius=10)
        painel.pack(side="left", fill="y", padx=(0, 8))
        painel.pack_propagate(False)

        ctk.CTkLabel(painel, text="Empresas / obras", font=(FONTE_PADRAO, 13, "bold"),
                     text_color=COR_TEXTO_PRINCIPAL, anchor="w").pack(fill="x", padx=10, pady=(8, 0))
        ctk.CTkLabel(painel, text="Marque para selecionar as fichas de todos dela.", font=(FONTE_PADRAO, 10),
                     text_color=COR_TEXTO_SUAVE, anchor="w").pack(fill="x", padx=10)
        self.scroll_epi_empresas = ctk.CTkScrollableFrame(painel, height=120, fg_color=COR_FUNDO,
                                                          corner_radius=8)
        self.scroll_epi_empresas.pack(fill="x", padx=8, pady=(4, 6))

        self.lbl_epi_pessoas = ctk.CTkLabel(painel, text="Pessoas", font=(FONTE_PADRAO, 13, "bold"),
                                            text_color=COR_TEXTO_PRINCIPAL, anchor="w")
        self.lbl_epi_pessoas.pack(fill="x", padx=10)
        self.scroll_epi_pessoas = ctk.CTkScrollableFrame(painel, fg_color=COR_FUNDO, corner_radius=8)
        self.scroll_epi_pessoas.pack(fill="both", expand=True, padx=8, pady=(4, 6))

        self.btn_epi_criar_faltando = ctk.CTkButton(
            painel, text="➕ Criar fichas que faltam", height=32, fg_color=COR_SUCESSO,
            hover_color=COR_SUCESSO_HOVER, text_color="#ffffff", font=(FONTE_PADRAO, 12, "bold"),
            corner_radius=8, command=self._epi_criar_fichas_faltando)
        self.btn_epi_criar_faltando.pack(fill="x", padx=8, pady=(0, 8))

        self._epi_render_empresas()

    # ----------------------------------------------------------------- dados
    def _epi_empresas_marcadas(self) -> list:
        return [n for n, v in self.vars_epi_empresas.items() if v.get()]

    def _epi_pessoas_marcadas(self) -> list:
        """[(empresa, func, arquivo_ficha_ou_None, exato)] das empresas marcadas, sem repetir pessoa."""
        listas = self._obter_listas_empresas()
        arquivos = list(getattr(self, "arquivos_epi_disponiveis", []) or [])
        vistos, saida = set(), []
        for empresa in self._epi_empresas_marcadas():
            funcs, _ = listas.montar_funcionarios(empresa, [])
            for f in funcs:
                chave = normalizar_nome(f.get("nome", ""))
                if not chave or chave in vistos:
                    continue
                vistos.add(chave)
                arquivo, exato = alocacao.ficha_da_pessoa(chave, arquivos)
                saida.append((empresa, f, arquivo, exato))
        return saida

    # ------------------------------------------------------------ renderizar
    def _epi_render_empresas(self):
        if not hasattr(self, "scroll_epi_empresas"):
            return
        for w in self.scroll_epi_empresas.winfo_children():
            w.destroy()
        antes = set(self._epi_empresas_marcadas())
        self.vars_epi_empresas = {}
        listas = self._obter_listas_empresas()
        listas.listas = listas._ler()  # relê o arquivo (pode ter sido salvo em outra aba)
        nomes = listas.nomes()
        pendentes = [o for o, v in getattr(self, "aloc_vars_salvar", {}).items()
                     if v.get() and getattr(self, "aloc_obras", {}).get(o)]
        if pendentes and not getattr(self, "aloc_salvas", True):
            aviso = ctk.CTkFrame(self.scroll_epi_empresas, fg_color="transparent")
            aviso.pack(fill="x", padx=2, pady=(2, 6))
            ctk.CTkLabel(aviso, text=f"⚠ {len(pendentes)} obra(s) montada(s) em Marcar por PDF\nainda não foram salvas.",
                         font=(FONTE_PADRAO, 11, "bold"), text_color=COR_ALERTA_TEXTO, justify="left",
                         anchor="w").pack(fill="x")
            ctk.CTkButton(aviso, text="💾 Salvar agora", height=28, fg_color=COR_SUCESSO,
                          hover_color=COR_SUCESSO_HOVER, text_color="#ffffff", font=(FONTE_PADRAO, 11, "bold"),
                          corner_radius=8, command=self._aloc_salvar).pack(anchor="w", pady=(4, 0))
        if not nomes and not (pendentes and not getattr(self, "aloc_salvas", True)):
            ctk.CTkLabel(self.scroll_epi_empresas, text="Nenhuma ainda. Monte em\nDepto Pessoal > Marcar por PDF.",
                         font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, justify="left").pack(pady=8)
        for nome in nomes:
            var = ctk.BooleanVar(value=nome in antes)
            ctk.CTkCheckBox(self.scroll_epi_empresas, text=f"{nome} ({listas.quantidade(nome)})", variable=var,
                            fg_color=COR_PRIMARIA, hover_color=COR_PRIMARIA_HOVER, border_color=COR_BORDA,
                            text_color=COR_TEXTO_PRINCIPAL, font=(FONTE_PADRAO, 11), corner_radius=6,
                            command=self._epi_aplicar_empresas).pack(anchor="w", padx=4, pady=2)
            self.vars_epi_empresas[nome] = var
        self._epi_aplicar_empresas()

    def _epi_aplicar_empresas(self):
        """Marca as fichas das empresas marcadas e desmarca as que eram só de empresas desmarcadas."""
        pessoas = self._epi_pessoas_marcadas()
        alvo = {arq for _e, _f, arq, _ex in pessoas if arq}
        for item in getattr(self, "itens_epi", []):
            arq = item["arquivo"]
            if arq in alvo:
                item["var"].set(True)
            elif arq in self._epi_auto_marcadas:
                item["var"].set(False)
        self._epi_auto_marcadas = alvo
        if hasattr(self, "lbl_vazio_epi"):  # a lista de fichas já existe na tela
            self._filtrar_lista_epi()
            self._atualizar_contagem_epi()
        self._epi_render_pessoas(pessoas)

    def _epi_render_pessoas(self, pessoas=None):
        if not hasattr(self, "scroll_epi_pessoas"):
            return
        if pessoas is None:
            pessoas = self._epi_pessoas_marcadas()
        for w in self.scroll_epi_pessoas.winfo_children():
            w.destroy()
        faltando = sum(1 for p in pessoas if not p[2])
        self.lbl_epi_pessoas.configure(text=f"Pessoas ({len(pessoas)})" if pessoas else "Pessoas")
        self.btn_epi_criar_faltando.configure(
            text=f"➕ Criar fichas que faltam ({faltando})" if faltando else "Todos têm ficha",
            state="normal" if faltando else "disabled")
        if not pessoas:
            ctk.CTkLabel(self.scroll_epi_pessoas, text="Marque uma empresa acima\npara ver quem está nela.",
                         font=(FONTE_PADRAO, 11), text_color=COR_TEXTO_SUAVE, justify="left").pack(pady=8)
            return
        varias = len(self._epi_empresas_marcadas()) > 1
        empresa_anterior = None
        for empresa, func, arquivo, exato in pessoas:
            if varias and empresa != empresa_anterior:
                ctk.CTkLabel(self.scroll_epi_pessoas, text=empresa, font=(FONTE_PADRAO, 10, "bold"),
                             text_color=COR_DESTAQUE, anchor="w", wraplength=250, justify="left"
                             ).pack(fill="x", padx=4, pady=(6, 0))
                empresa_anterior = empresa
            if not arquivo:
                icone, cor, dica = "➕", COR_ERRO_TEXTO, "sem ficha"
            elif not exato:
                icone, cor = "⚠", COR_ALERTA_TEXTO
                dica = "ficha: " + alocacao.nome_da_ficha(arquivo).title()
            else:
                icone, cor, dica = "✅", COR_VERDE_TEXTO, ""
            texto = f"{icone} {func.get('nome', '')}" + (f"\n     {dica}" if dica else "")
            ctk.CTkLabel(self.scroll_epi_pessoas, text=texto, font=(FONTE_PADRAO, 11), text_color=cor,
                         anchor="w", justify="left", wraplength=260).pack(fill="x", padx=4, pady=1)

    # ----------------------------------------------------------------- ações
    def _epi_criar_fichas_faltando(self):
        faltando = [(e, f) for e, f, arq, _ex in self._epi_pessoas_marcadas() if not arq]
        if not faltando:
            return
        base = self._caminho_ficha_base_epi()
        if not base:
            messagebox.showerror("Erro", "Nenhuma ficha base na pasta 'modelos'.")
            return
        com_data = [(e, f) for e, f in faltando if re.fullmatch(r"\d{2}/\d{2}/\d{4}", str(f.get("admissao", "")))]
        sem_data = [f.get("nome", "") for e, f in faltando if (e, f) not in com_data]
        if not com_data:
            messagebox.showwarning(
                "Sem data de admissão",
                "Essas pessoas não têm a data de admissão (não vieram do holerite):\n• " + "\n• ".join(sem_data) +
                "\n\nCrie pelo botão 'Novo Funcionário'.")
            return
        lista = "\n".join(f"• {f['nome']} ({alocacao.funcao_epi(f.get('cargo', '')).title()}, "
                          f"admissão {f['admissao']})" for _e, f in com_data[:15])
        if len(com_data) > 15:
            lista += f"\n... e mais {len(com_data) - 15}"
        if not messagebox.askyesno("Criar fichas", f"Criar {len(com_data)} ficha(s) de EPI?\n\n{lista}"):
            return
        criadas, erros = 0, []
        for _e, f in com_data:
            try:
                criar_ficha_epi_nova(f["nome"], f["admissao"], alocacao.funcao_epi(f.get("cargo", "")), base, "modelos")
                criadas += 1
            except FileExistsError:
                criadas += 1  # já existia com esse nome exato
            except Exception as e:
                erros.append(f"{f['nome']}: {e}")
        self._atualizar_lista_fichas_epi()
        self._epi_aplicar_empresas()  # marca as fichas novas
        texto = f"{criadas} ficha(s) criada(s) e marcada(s) para gerar."
        if sem_data:
            texto += "\n\nSem data de admissão (crie pelo 'Novo Funcionário'):\n• " + "\n• ".join(sem_data)
        if erros:
            texto += "\n\nErros:\n• " + "\n• ".join(erros[:10])
        (messagebox.showwarning if erros or sem_data else messagebox.showinfo)("Fichas de EPI", texto)
        self.registrar_atividade(f"Fichas de EPI criadas pelas empresas: {criadas}")
