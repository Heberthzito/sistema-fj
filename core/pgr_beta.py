"""PGR Beta: construtor do PGR dentro do sistema (rascunho separado do PGR oficial).

O rascunho usa o mesmo formato de dados do PGR importado (programas_sst), então o
gerador do visual novo (gerador_programas) monta o documento sem mudança nenhuma.

Arquivo: programas/beta/pgr_rascunho.json  (não mexe em programas/programas.json)
"""
import copy
import json
import os
import re
import ssl
import urllib.request
from datetime import date, datetime

from core import programas_sst as prog
from core.programas_sst import normalizar

PASTA_BETA = os.path.join(prog.PASTA_PROGRAMAS, "beta")
ARQUIVO = os.path.join(PASTA_BETA, "pgr_rascunho.json")

# ---------------------------------------------------------------- matriz 5x5 (a mesma do PGR atual)
PROBABILIDADES = [
    "1 - Não há exposição",
    "2 - Exposição a níveis baixos",
    "3 - Exposição moderada",
    "4 - Exposição elevada",
    "5 - Exposição elevadíssima",
]
DESC_PROBABILIDADE = [
    "Nenhum contato com o agente ou contato improvável",
    "Contatos não frequentes com o agente",
    "Contato frequente a baixas concentrações ou não frequente a altas concentrações",
    "Contato frequente com o agente a altas concentrações",
    "Contato frequente com o agente a concentrações elevadíssimas",
]
EFEITOS = [
    "1 - Pouca importância",
    "2 - Preocupantes",
    "3 - Severos",
    "4 - Irreversíveis",
    "5 - Ameaça",
]
DESC_EFEITO = [
    "Efeitos reversíveis de pouca importância, ou não conhecidos/apenas suspeitos",
    "Efeitos reversíveis preocupantes",
    "Efeitos reversíveis severos e preocupantes",
    "Efeitos irreversíveis preocupantes",
    "Ameaça à vida ou doença/lesão incapacitante",
]
# MATRIZ[efeito-1][probabilidade-1]
MATRIZ = [
    ["Trivial", "Trivial", "Trivial", "Trivial", "Baixo"],
    ["Trivial", "Baixo", "Baixo", "Baixo", "Moderado"],
    ["Trivial", "Baixo", "Moderado", "Moderado", "Moderado"],
    ["Trivial", "Moderado", "Moderado", "Alto", "Alto"],
    ["Baixo", "Moderado", "Moderado", "Alto", "Muito Alto"],
]
NIVEIS = {"Trivial": "0 - Trivial", "Baixo": "1 - Baixo", "Moderado": "2 - Moderado", "Alto": "3 - Alto",
          "Muito Alto": "4 - Muito Alto"}
CLASSIFICACAO = {"Trivial": "1 - Irrelevante", "Baixo": "1 - Irrelevante", "Moderado": "2 - De Atenção",
                 "Alto": "3 - Crítica", "Muito Alto": "4 - Não tolerável"}
TIPOS_RISCO = ["Físico", "Químico", "Biológico", "Ergonômico", "Acidentes"]
AVALIACOES = ["Qualitativa", "Quantitativa"]
CONTROLES = ["Controlado", "Parcialmente controlado", "Não controlado"]
TIPOS_ACAO = ["Treinamento", "Ação", "Avaliação", "EPC", "EPI", "Outra"]
MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]

# Grau de risco (NR-04, Quadro I) só para os CNAEs da área da FJ. Os outros: preencher à mão.
GRAU_RISCO_CNAE = {"4120-4": "3", "4321-5": "3", "4330-4": "3"}


def _indice(lista, valor):
    """'Exposição elevada' ou '4 - Exposição elevada' -> 3 (base 0); None se não achar."""
    n = normalizar(valor or "")
    if not n:
        return None
    for i, item in enumerate(lista):
        ni = normalizar(item)
        if n == ni or n == ni.split(" - ", 1)[-1] or ni.endswith(n):
            return i
    m = re.match(r"^\s*([1-5])\b", valor or "")
    return int(m.group(1)) - 1 if m else None


def calcular_nivel(probabilidade, efeito):
    """Devolve (nivel, classificacao) pela matriz 5x5, ou ('', '') se faltar algum dos dois."""
    p, e = _indice(PROBABILIDADES, probabilidade), _indice(EFEITOS, efeito)
    if p is None or e is None:
        return "", ""
    base = MATRIZ[e][p]
    return NIVEIS[base], CLASSIFICACAO[base]


def numero(texto):
    """'0,639 mg/m3' -> 0.639 ; '77.37 dB (A)' -> 77.37 ; None se não houver número."""
    m = re.search(r"\d+(?:[.,]\d+)*", str(texto or ""))
    if not m:
        return None
    s = m.group(0)
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def sugerir_probabilidade(medido, limite):
    """Probabilidade sugerida pela razão medido ÷ limite (proposta, o técnico confirma)."""
    m, l = numero(medido), numero(limite)
    if m is None or not l:
        return None, None
    r = m / l
    if r <= 0.10:
        i = 0
    elif r <= 0.50:
        i = 1
    elif r <= 1.00:
        i = 2
    elif r <= 2.00:
        i = 3
    else:
        i = 4
    return PROBABILIDADES[i], r


# ---------------------------------------------------------------- vigência e cronograma
def mais_um_ano(iso):
    try:
        d = datetime.strptime(iso[:10], "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return ""
    try:
        return d.replace(year=d.year + 1).isoformat()
    except ValueError:  # 29/02
        return d.replace(year=d.year + 1, day=28).isoformat()


def meses_vigencia(emissao_iso):
    """12 rótulos 'Jan 2026'… a partir do mês da emissão."""
    try:
        d = datetime.strptime(emissao_iso[:10], "%Y-%m-%d").date()
    except (TypeError, ValueError):
        d = date.today()
    ano, mes = d.year, d.month
    out = []
    for _ in range(12):
        out.append(f"{MESES[mes - 1]} {ano}")
        mes += 1
        if mes > 12:
            ano, mes = ano + 1, 1
    return out


def mes_do_ano(rotulo):
    n = normalizar(rotulo or "")[:3]
    nomes = [normalizar(m) for m in MESES]
    return nomes.index(n) + 1 if n in nomes else None


# ---------------------------------------------------------------- rascunho
def vazio():
    hoje = date.today().isoformat()
    return {
        "formato": 1,
        "criado_em": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "atualizado_em": "",
        "origem": "em branco",
        "emissao": hoje,
        "validade": mais_um_ano(hoje),
        "tecnicos": [],
        "dados": {
            "empresa": {},
            "tipos_servico": "",
            "trabalhadores": "",
            "responsavel_tecnico": {"nome": "", "titulo": "Técnico em Segurança do Trabalho", "registro": ""},
            "funcoes": [],
            "riscos": [],
            "epis_lista": [],
            "epcs_lista": [],
            "plano_acao": [],
            "secoes": [],
        },
        "fotos": [],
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
    os.makedirs(PASTA_BETA, exist_ok=True)
    r["atualizado_em"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    tmp = ARQUIVO + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(r, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ARQUIVO)


def _medicao_do_risco(agente, medicoes):
    chave = normalizar(agente)[:12]
    for m in medicoes:
        if chave and normalizar(m.get("agente", ""))[:12] == chave:
            return m
    return None


def do_pgr_atual(store):
    """Cria um rascunho a partir do PGR importado (cópia; o PGR oficial não muda)."""
    v = prog.versao_atual(store, "PGR") if store else None
    if not v:
        return None
    d = copy.deepcopy(v["dados"])
    r = vazio()
    r["origem"] = f"PGR versão {v.get('numero', 1):02d} ({prog.data_br(v.get('emissao'))})"
    hoje = date.today().isoformat()
    r["emissao"] = hoje
    r["validade"] = mais_um_ano(hoje)
    r["fotos"] = list(v.get("fotos") or [])
    rt = d.get("responsavel_tecnico") or {}
    if rt.get("nome"):
        r["tecnicos"] = [rt]
    meds = d.get("medicoes") or []
    riscos = []
    for x in d.get("riscos", []):
        x = dict(x)
        x["probabilidade"] = PROBABILIDADES[_indice(PROBABILIDADES, x.get("probabilidade"))] \
            if _indice(PROBABILIDADES, x.get("probabilidade")) is not None else ""
        x["efeito"] = EFEITOS[_indice(EFEITOS, x.get("efeito"))] \
            if _indice(EFEITOS, x.get("efeito")) is not None else ""
        m = _medicao_do_risco(x.get("agente", ""), meds)
        if m:
            x["medido"] = m.get("intensidade", "")
            x["limite"] = m.get("limite", "")
            x["nivel_acao"] = m.get("nivel_acao", "")
            x["tecnica"] = m.get("tecnica", "")
        x["nivel"], x["classificacao"] = calcular_nivel(x["probabilidade"], x["efeito"])
        riscos.append(x)
    epis = d.get("epis") or {}
    nomes = []
    for n in (epis.get("recomendados") or []) + (epis.get("utilizados") or []):
        if normalizar(n) not in [normalizar(a) for a in nomes]:
            nomes.append(n)
    epcs = d.get("epcs") or {}
    usados = [normalizar(n) for n in epcs.get("utilizados") or []]
    lista_epc, vistos = [], set()
    for n in (epcs.get("recomendados") or []) + (epcs.get("utilizados") or []):
        if normalizar(n) in vistos:
            continue
        vistos.add(normalizar(n))
        lista_epc.append({"nome": n, "utilizado": normalizar(n) in usados})
    meses_novos = meses_vigencia(hoje)
    plano = []
    for a in d.get("plano_acao", []):
        marcados = {mes_do_ano(m) for m in a.get("meses", [])}
        plano.append({"acao": a.get("acao", ""), "tipo": a.get("tipo", ""), "responsavel": a.get("responsavel", ""),
                      "prioridade": a.get("prioridade", ""),
                      "meses": [m for m in meses_novos if mes_do_ano(m) in marcados]})
    e = dict(d.get("empresa") or {})
    if not e.get("grau_risco"):
        e["grau_risco"] = grau_por_cnae(e.get("cnae_principal", ""))
    r["dados"].update({
        "empresa": e,
        "responsavel_tecnico": rt or r["dados"]["responsavel_tecnico"],
        "funcoes": d.get("funcoes", []),
        "riscos": riscos,
        "epis_lista": [{"nome": n, "ca": ""} for n in nomes],
        "epcs_lista": lista_epc,
        "plano_acao": plano,
        "secoes": d.get("secoes", []),
    })
    return r


def grau_por_cnae(cnae):
    digitos = re.sub(r"\D", "", cnae or "")
    if len(digitos) < 5:
        return ""
    return GRAU_RISCO_CNAE.get(f"{digitos[:4]}-{digitos[4]}", "")


# ---------------------------------------------------------------- CNPJ (BrasilAPI, dados públicos da Receita)
class ErroCNPJ(Exception):
    pass


def _fmt_cnae(codigo):
    s = re.sub(r"\D", "", str(codigo or "")).zfill(7)
    return f"{s[:4]}-{s[4]}/{s[5:]}"


def buscar_cnpj(cnpj):
    num = re.sub(r"\D", "", cnpj or "")
    if len(num) != 14:
        raise ErroCNPJ("O CNPJ precisa ter 14 números.")
    url = f"https://brasilapi.com.br/api/cnpj/v1/{num}"
    req = urllib.request.Request(url, headers={"User-Agent": "SistemaUnificado", "Accept": "application/json"})
    ultimo = None
    contextos = [ssl.create_default_context()]
    try:
        import certifi
        contextos.append(ssl.create_default_context(cafile=certifi.where()))
    except Exception:
        pass
    for ctx in contextos:
        try:
            with urllib.request.urlopen(req, timeout=20, context=ctx) as resp:
                j = json.loads(resp.read().decode("utf-8"))
            break
        except urllib.error.HTTPError as e:
            if e.code == 404:
                raise ErroCNPJ("CNPJ não encontrado na Receita.")
            ultimo = e
        except Exception as e:  # sem internet, certificado, etc.
            ultimo = e
    else:
        raise ErroCNPJ(f"Não consegui consultar o CNPJ agora ({ultimo}). Confira a internet ou preencha à mão.")
    tel = (j.get("ddd_telefone_1") or "").strip()
    secundarios = j.get("cnaes_secundarios") or []
    cnae = _fmt_cnae(j.get("cnae_fiscal"))
    end = ", ".join(x for x in [(j.get("descricao_tipo_de_logradouro") or "").strip() + " " +
                                (j.get("logradouro") or "").strip(), (j.get("numero") or "").strip()] if x.strip())
    return {
        "razao_social": j.get("razao_social") or "",
        "nome_fantasia": j.get("nome_fantasia") or "",
        "cnpj": f"{num[:2]}.{num[2:5]}.{num[5:8]}/{num[8:12]}-{num[12:]}",
        "endereco": end.strip(),
        "complemento": j.get("complemento") or "",
        "bairro": j.get("bairro") or "",
        "cidade": j.get("municipio") or "",
        "estado": j.get("uf") or "",
        "cep": re.sub(r"^(\d{5})(\d{3})$", r"\1-\2", re.sub(r"\D", "", str(j.get("cep") or ""))),
        "telefone": tel,
        "email": (j.get("email") or "").lower(),
        "cnae_principal": cnae,
        "atividade_principal": j.get("cnae_fiscal_descricao") or "",
        "cnae_secundario": ", ".join(_fmt_cnae(c.get("codigo")) for c in secundarios if c.get("codigo")),
        "atividade_secundaria": "; ".join(c.get("descricao", "") for c in secundarios if c.get("descricao")),
        "grau_risco": grau_por_cnae(cnae),
        "situacao": j.get("descricao_situacao_cadastral") or "",
    }


# ---------------------------------------------------------------- pendências e exportação
def pendencias(r):
    """Lista de (gravidade, texto). gravidade: 'bloqueia' ou 'aviso'."""
    out = []
    d = r["dados"]
    e = d.get("empresa", {})
    for campo, nome in (("razao_social", "Razão social"), ("cnpj", "CNPJ"), ("cidade", "Cidade")):
        if not (e.get(campo) or "").strip():
            out.append(("bloqueia", f"Identificação: falta {nome}."))
    if not (e.get("responsavel") or "").strip():
        out.append(("bloqueia", "Identificação: falta o responsável pela empresa."))
    if not (d.get("responsavel_tecnico", {}).get("nome") or "").strip():
        out.append(("bloqueia", "Identificação: falta o responsável técnico."))
    if not r.get("emissao") or not r.get("validade"):
        out.append(("bloqueia", "Identificação: falta a emissão ou a validade."))
    if not d.get("funcoes"):
        out.append(("bloqueia", "Funções: nenhuma função cadastrada."))
    if not d.get("riscos"):
        out.append(("bloqueia", "Riscos: nenhum risco cadastrado."))
    nomes_func = {normalizar(f["nome"]) for f in d.get("funcoes", [])}
    for f in d.get("funcoes", []):
        if not any(normalizar(f["nome"]) in [normalizar(c) for c in x.get("cargos", [])] for x in d.get("riscos", [])):
            out.append(("aviso", f"Funções: '{f['nome']}' não tem nenhum risco ligado."))
    for x in d.get("riscos", []):
        nome = x.get("agente") or "(sem nome)"
        if not x.get("nivel"):
            out.append(("bloqueia", f"Riscos: '{nome}' sem probabilidade ou efeito."))
        if not x.get("cargos"):
            out.append(("aviso", f"Riscos: '{nome}' não está ligado a nenhuma função."))
        for c in x.get("cargos", []):
            if normalizar(c) not in nomes_func:
                out.append(("aviso", f"Riscos: '{nome}' cita a função '{c}', que não está na lista de funções."))
        if x.get("avaliacao") == "Quantitativa":
            sug, razao = sugerir_probabilidade(x.get("medido"), x.get("limite"))
            if sug is None:
                out.append(("aviso", f"Riscos: '{nome}' é quantitativo, mas falta valor medido ou limite."))
            else:
                ps, pe = _indice(PROBABILIDADES, sug), _indice(PROBABILIDADES, x.get("probabilidade"))
                if pe is not None and pe < ps:
                    out.append(("aviso", f"Riscos: '{nome}' mediu {razao:.0%} do limite; a probabilidade sugerida é "
                                         f"'{sug}', mas está '{x.get('probabilidade')}'."))
        if (x.get("classificacao") or "")[:1] in ("3", "4"):
            ligado = any(normalizar(nome)[:15] in normalizar(a.get("acao", "") + " " + a.get("risco", ""))
                         for a in d.get("plano_acao", []))
            if not ligado:
                out.append(("aviso", f"Plano de ação: '{nome}' é {x['classificacao']} e não tem ação ligada."))
    for a in d.get("plano_acao", []):
        if not a.get("meses"):
            out.append(("aviso", f"Plano de ação: '{a.get('acao', '')[:50]}' não tem nenhum mês marcado."))
    return out


def para_dados_pgr(r):
    """Converte o rascunho para o formato que o gerador entende (o mesmo do PGR importado)."""
    d = copy.deepcopy(r["dados"])
    e = d.get("empresa", {})
    if d.get("tipos_servico"):
        e["atividade_secundaria"] = e.get("atividade_secundaria") or ""
    riscos, medicoes = [], []
    for x in d.get("riscos", []):
        x = dict(x)
        x["probabilidade"] = (x.get("probabilidade") or "").split(" - ", 1)[-1]
        x["efeito"] = (x.get("efeito") or "").split(" - ", 1)[-1]
        if x.get("avaliacao") == "Quantitativa" and (x.get("medido") or x.get("limite")):
            medicoes.append({"agente": x.get("agente", ""), "fonte": x.get("fonte", ""),
                             "intensidade": x.get("medido", ""), "tecnica": x.get("tecnica", ""),
                             "nivel_acao": x.get("nivel_acao", ""), "limite": x.get("limite", ""),
                             "exposicao": x.get("exposicao", "")})
        for k in ("medido", "limite", "nivel_acao", "tecnica"):
            x.pop(k, None)
        riscos.append(x)
    epis = d.pop("epis_lista", [])
    epcs = d.pop("epcs_lista", [])
    nomes = [a["nome"] for a in epis if a.get("nome")]
    todos_meses = meses_vigencia(r.get("emissao"))
    plano = [dict(a, todos_meses=todos_meses) for a in d.get("plano_acao", [])]
    d.update({
        "riscos": riscos,
        "medicoes": medicoes,
        "epis": {"recomendados": nomes, "utilizados": nomes, "cas": [a["ca"] for a in epis if a.get("ca")]},
        "epcs": {"recomendados": [a["nome"] for a in epcs],
                 "utilizados": [a["nome"] for a in epcs if a.get("utilizado")]},
        "plano_acao": plano,
        "emissao_documento": r.get("emissao"),
    })
    return d


def store_para_gerar(r, config):
    """Monta um 'store' só com o rascunho, no formato do programas.json, para o gerador."""
    versao = {"numero": 1, "importado_em": r.get("criado_em", ""), "atualizado_em": r.get("atualizado_em", ""),
              "arquivo": "", "emissao": r.get("emissao"), "validade": r.get("validade"),
              "responsavel": r["dados"].get("responsavel_tecnico", {}).get("nome", ""),
              "observacao": "Gerado pelo PGR Beta", "fotos": [f for f in r.get("fotos", []) if os.path.exists(f)],
              "dados": para_dados_pgr(r)}
    return {"versao_formato": 1, "config": copy.deepcopy(config or {}),
            "PGR": {"versoes": [versao], "anexos": [], "cientes": []},
            "PCMSO": {"versoes": [], "anexos": [], "cientes": []}}
