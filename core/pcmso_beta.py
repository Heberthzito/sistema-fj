"""PCMSO Beta: construtor do PCMSO a partir do PGR Beta (rascunho separado do PCMSO oficial).

Funções, riscos e dados da empresa vêm do rascunho do PGR Beta (NR-07: o PCMSO se baseia no
inventário de riscos do PGR). Aqui ficam só os médicos, os exames por função e o plano anual.

Arquivo: programas/beta/pcmso_rascunho.json  (não mexe em programas/programas.json)
"""
import copy
import json
import os
import shutil
from datetime import date, datetime

from core import pgr_beta
from core import programas_sst as prog
from core.comparador_programas import RISCOS, _chaves
from core.programas_sst import normalizar

ARQUIVO = os.path.join(pgr_beta.PASTA_BETA, "pcmso_rascunho.json")
PASTA_APROVADOS = os.path.join(pgr_beta.PASTA_BETA, "pcmso_aprovados")

PERIODICIDADES = ["6 meses", "12 meses", "24 meses", "Não se aplica"]
STATUS = {"rascunho": "Rascunho", "aguardando": "Aguardando aprovação do médico", "aprovado": "Aprovado pelo médico"}

# Sugestões de exame por risco (proposta para o médico coordenador confirmar).
EXAME_CLINICO = "Exame Clínico"
EXAMES_POR_RISCO = {
    "silica": [("Raio-X de tórax (padrão OIT)", ""), ("Espirometria", "")],
    "ruido": [("Audiometria", "0281")],
    "hidrocarbonetos": [("Hemograma Completo", "0693")],
    "altura": [("Eletrocardiograma (ECG)", "0530"), ("Glicose", "0658")],
    "balancim": [("Eletrocardiograma (ECG)", "0530"), ("Glicose", "0658")],
}


def vazio():
    hoje = date.today().isoformat()
    return {
        "formato": 1, "criado_em": datetime.now().strftime("%Y-%m-%d %H:%M"), "atualizado_em": "",
        "origem": "em branco", "status": "rascunho", "aprovado_em": "", "pdf_aprovado": "",
        "emissao": hoje, "validade": pgr_beta.mais_um_ano(hoje),
        "recusadas": [],
        "dados": {"medico_coordenador": {"nome": "", "crm": ""}, "medicos_examinadores": [], "exames": [],
                  "plano_acao": [], "secoes": []},
    }


def carregar():
    if not os.path.exists(ARQUIVO):
        return None
    try:
        with open(ARQUIVO, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def salvar(r):
    os.makedirs(pgr_beta.PASTA_BETA, exist_ok=True)
    r["atualizado_em"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    tmp = ARQUIVO + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(r, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ARQUIVO)


def do_pcmso_atual(store, pgr_rascunho=None):
    v = prog.versao_atual(store, "PCMSO") if store else None
    if not v:
        return None
    d = v["dados"]
    r = vazio()
    r["origem"] = f"PCMSO versão {v.get('numero', 1):02d} ({prog.data_br(v.get('emissao'))})"
    if pgr_rascunho:  # mesma vigência do PGR Beta
        r["emissao"], r["validade"] = pgr_rascunho.get("emissao"), pgr_rascunho.get("validade")
    mc = d.get("medico_coordenador") or {}
    nome = mc.get("nome_assinatura") or mc.get("nome", "")
    r["dados"]["medico_coordenador"] = {"nome": nome.title() if nome.isupper() else nome, "crm": mc.get("crm", "")}
    r["dados"]["medicos_examinadores"] = copy.deepcopy(d.get("medicos_examinadores", []))
    r["dados"]["exames"] = [dict(e) for e in d.get("exames", [])]
    meses_novos = pgr_beta.meses_vigencia(r["emissao"])
    r["dados"]["plano_acao"] = [
        {"acao": a.get("acao", ""), "tipo": a.get("tipo", ""), "responsavel": a.get("responsavel", ""),
         "prioridade": a.get("prioridade", ""),
         "meses": [m for m in meses_novos if pgr_beta.mes_do_ano(m) in {pgr_beta.mes_do_ano(x)
                                                                         for x in a.get("meses", [])}]}
        for a in d.get("plano_acao", [])]
    r["dados"]["secoes"] = copy.deepcopy(d.get("secoes", []))
    return r


def em_branco(store, pgr_rascunho=None):
    r = vazio()
    v = prog.versao_atual(store, "PCMSO") if store else None
    if v:
        r["dados"]["secoes"] = copy.deepcopy(v["dados"].get("secoes", []))
    if pgr_rascunho:
        r["emissao"], r["validade"] = pgr_rascunho.get("emissao"), pgr_rascunho.get("validade")
    return r


def novo_exame(funcao, exame, codigo="", periodicidade="12 meses"):
    return {"funcao": funcao, "codigo": codigo, "exame": exame, "admissional": True, "periodicidade": periodicidade,
            "mudanca": True, "retorno": True, "demissional": True}


def _tem_exame(exames, funcao, nome):
    chave = normalizar(nome).split("(")[0].strip()[:10]
    return any(normalizar(e["funcao"]) == normalizar(funcao) and chave in normalizar(e["exame"]) for e in exames)


def sugestoes(r, pgr):
    """Exames que os riscos do PGR Beta pedem e ainda não estão no quadro.
    Devolve [{funcao, exame, codigo, motivo, chave}] (sem as recusadas)."""
    if not pgr:
        return []
    exames = r["dados"]["exames"]
    recusadas = set(r.get("recusadas", []))
    out = []
    for f in pgr["dados"].get("funcoes", []):
        fn = f["nome"]
        pedidos = [(EXAME_CLINICO, "", "Obrigatório para todas as funções (NR-07)")]
        for x in pgr["dados"].get("riscos", []):
            if normalizar(fn) not in [normalizar(c) for c in x.get("cargos", [])]:
                continue
            for k in _chaves(x.get("agente", "") + " " + x.get("fonte", ""), RISCOS):
                for nome, cod in EXAMES_POR_RISCO.get(k, []):
                    pedidos.append((nome, cod, f"Risco: {x.get('agente', '')}"))
        vistos = set()
        for nome, cod, motivo in pedidos:
            chave = f"{normalizar(fn)}|{normalizar(nome)}"
            if chave in vistos or chave in recusadas or _tem_exame(exames, fn, nome):
                continue
            vistos.add(chave)
            out.append({"funcao": fn, "exame": nome, "codigo": cod, "motivo": motivo, "chave": chave})
    return out


def pendencias(r, pgr):
    out = []
    if not pgr:
        out.append(("bloqueia", "O PGR Beta ainda não foi começado: funções e riscos vêm dele."))
        return out
    d = r["dados"]
    if not (d.get("medico_coordenador", {}).get("nome") or "").strip():
        out.append(("bloqueia", "Médicos: falta o médico coordenador."))
    if not (d.get("medico_coordenador", {}).get("crm") or "").strip():
        out.append(("bloqueia", "Médicos: falta o CRM do médico coordenador."))
    funcoes = [f["nome"] for f in pgr["dados"].get("funcoes", [])]
    if not funcoes:
        out.append(("bloqueia", "PGR Beta: nenhuma função cadastrada."))
    for fn in funcoes:
        if not _tem_exame(d["exames"], fn, EXAME_CLINICO):
            out.append(("bloqueia", f"Exames: '{fn}' está sem exame clínico."))
    nomes = {normalizar(f) for f in funcoes}
    for fn in sorted({e["funcao"] for e in d["exames"]}):
        if normalizar(fn) not in nomes:
            out.append(("aviso", f"Exames: a função '{fn}' não está no PGR Beta (foi renomeada ou removida?)."))
    for s in sugestoes(r, pgr):
        if s["exame"] != EXAME_CLINICO:
            out.append(("aviso", f"Sugestão: {s['exame']} para '{s['funcao']}' ({s['motivo']}). "
                                 "Aceite ou recuse na etapa 2."))
    if pgr.get("emissao") != r.get("emissao"):
        out.append(("aviso", f"Datas: a emissão do PCMSO ({prog.data_br(r.get('emissao'))}) é diferente da do "
                             f"PGR Beta ({prog.data_br(pgr.get('emissao'))})."))
    return out


def para_dados_pcmso(r, pgr):
    dp = pgr_beta.para_dados_pgr(pgr) if pgr else {}
    d = copy.deepcopy(r["dados"])
    mc = d.get("medico_coordenador", {})
    todos_meses = pgr_beta.meses_vigencia(r.get("emissao"))
    return {
        "empresa": dp.get("empresa", {}),
        "funcoes": dp.get("funcoes", []),
        "riscos": dp.get("riscos", []),
        "epis": {"recomendados": [], "utilizados": [], "cas": []},
        "epcs": {"recomendados": [], "utilizados": []},
        "plano_acao": [dict(a, todos_meses=todos_meses) for a in d.get("plano_acao", [])],
        "secoes": d.get("secoes", []),
        "medico_coordenador": {"nome": mc.get("nome", ""), "crm": mc.get("crm", ""),
                               "nome_assinatura": mc.get("nome", "")},
        "medicos_examinadores": d.get("medicos_examinadores", []),
        "exames": d.get("exames", []),
        "emissao_documento": r.get("emissao"),
    }


def store_para_gerar(r, pgr, config):
    versao = {"numero": 1, "importado_em": r.get("criado_em", ""), "atualizado_em": r.get("atualizado_em", ""),
              "arquivo": "", "emissao": r.get("emissao"), "validade": r.get("validade"),
              "responsavel": r["dados"].get("medico_coordenador", {}).get("nome", ""),
              "observacao": "Gerado pelo PCMSO Beta", "fotos": [], "dados": para_dados_pcmso(r, pgr)}
    return {"versao_formato": 1, "config": copy.deepcopy(config or {}),
            "PGR": {"versoes": [], "anexos": [], "cientes": []},
            "PCMSO": {"versoes": [versao], "anexos": [], "cientes": []}}


def registrar_aprovacao(r, pdf_assinado):
    os.makedirs(PASTA_APROVADOS, exist_ok=True)
    destino = os.path.join(PASTA_APROVADOS, f"{date.today().isoformat()} - {os.path.basename(pdf_assinado)}")
    if os.path.abspath(pdf_assinado) != os.path.abspath(destino):
        shutil.copy2(pdf_assinado, destino)
    r["status"] = "aprovado"
    r["aprovado_em"] = date.today().isoformat()
    r["pdf_aprovado"] = destino.replace("\\", "/")
