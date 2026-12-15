"""PGR e PCMSO: leitura do .docx, armazenamento e situação de vencimento.

Os programas ficam na pasta `programas/` ao lado do sistema:
    programas/programas.json          dados de todas as versões
    programas/PGR/originais/...docx   cópia do arquivo importado (uma por versão)
    programas/PGR/anexos/...pdf       laudos escolhidos ao gerar (vão no final do PDF do programa)
    programas/PCMSO/...               idem

Nada aqui altera o conteúdo técnico: o leitor só copia o que está no
documento para campos organizados.
"""
import json
import os
import re
import shutil
import unicodedata
from copy import deepcopy
from datetime import date, datetime, timedelta

PASTA_PROGRAMAS = "programas"
ARQUIVO_DADOS = os.path.join(PASTA_PROGRAMAS, "programas.json")
TIPOS = ("PGR", "PCMSO")
NOMES_COMPLETOS = {
    "PGR": "Programa de Gerenciamento de Riscos",
    "PCMSO": "Programa de Controle Médico de Saúde Ocupacional",
}
NORMAS = {"PGR": "NR-01", "PCMSO": "NR-07"}

MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho",
         "agosto", "setembro", "outubro", "novembro", "dezembro"]


# =============================================================================
# Utilidades
# =============================================================================
def normalizar(texto) -> str:
    if not texto:
        return ""
    nfkd = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in nfkd if not unicodedata.combining(c)).lower()
    return re.sub(r"\s+", " ", t).strip()


def _limpo(texto) -> str:
    return re.sub(r"[ \t\u00a0]+", " ", str(texto or "").replace("\n", " ")).strip()


def data_br(iso) -> str:
    if not iso:
        return ""
    try:
        return datetime.strptime(iso[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return iso


def data_iso(br) -> str:
    """'05/01/2027' -> '2027-01-05'. Lança ValueError se inválida."""
    br = (br or "").strip()
    if not br:
        return ""
    return datetime.strptime(br, "%d/%m/%Y").strftime("%Y-%m-%d")


def data_extenso(iso) -> str:
    if not iso:
        return ""
    d = datetime.strptime(iso[:10], "%Y-%m-%d")
    return f"{d.day:02d} de {MESES[d.month - 1]} de {d.year}"


def _mes_num(nome) -> int:
    n = normalizar(nome)
    for i, m in enumerate(MESES):
        if normalizar(m)[:3] == n[:3]:
            return i + 1
    return 0


# =============================================================================
# Leitura do .docx em blocos (parágrafos e tabelas, na ordem)
# =============================================================================
def _nivel_titulo(estilo: str) -> int:
    m = re.match(r"(?:heading|t[ií]tulo)\s*(\d)", (estilo or "").lower())
    return int(m.group(1)) if m else 0


def _linhas_tabela(tabela):
    linhas = []
    for row in tabela.rows:
        celulas, anterior = [], None
        try:
            cells = row.cells
        except Exception:
            continue
        for c in cells:
            if c._tc is anterior:
                continue
            anterior = c._tc
            celulas.append(_limpo(c.text))
        if any(celulas):
            linhas.append(celulas)
    return linhas


def ler_blocos(caminho):
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = docx.Document(caminho)
    blocos = []
    for el in doc.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            p = Paragraph(el, doc)
            texto = _limpo(p.text)
            if not texto:
                continue
            try:
                estilo = p.style.name if p.style is not None else ""
            except Exception:
                estilo = ""
            blocos.append({"tipo": "p", "estilo": estilo, "nivel": _nivel_titulo(estilo), "texto": texto})
        elif tag == "tbl":
            linhas = _linhas_tabela(Table(el, doc))
            if linhas:
                blocos.append({"tipo": "t", "linhas": linhas})
    return doc, blocos


def _texto_corrido(blocos):
    out = []
    for b in blocos:
        if b["tipo"] == "p":
            out.append(b["texto"])
        else:
            for linha in b["linhas"]:
                out.append(" | ".join(linha))
    return out


# =============================================================================
# Extração dos campos
# =============================================================================
_CHAVES_EMPRESA = [
    ("razao_social", r"RAZ[ÃA]O SOCIAL"), ("nome_fantasia", r"NOME FANTASIA"), ("cnpj", r"CNPJ"),
    ("endereco", r"ENDERE[ÇC]O"), ("complemento", r"COMPLEMENTO"), ("bairro", r"BAIRRO"),
    ("cidade", r"CIDADE"), ("estado", r"ESTADO"), ("cep", r"CEP"), ("telefone", r"FONE"),
    ("cnae_principal", r"CNAE \(principal\)"), ("cnae_secundario", r"CNAE \(secund[áa]rio\)"),
    ("cnae_descricao", r"CNAE 2\.0"), ("email", r"E-MAIL"),
    ("atividade_principal", r"ATIVIDADE PRINCIPAL"), ("atividade_secundaria", r"ATIVIDADE SECUND[ÁA]RIA"),
    ("grau_risco", r"GRAU DE RISCO"),
]


def _extrair_empresa(linhas):
    empresa = {}
    padrao = "|".join(f"(?P<{k}>{p})" for k, p in _CHAVES_EMPRESA)
    rx = re.compile(rf"(?:^|\s)(?:{padrao})\s*:", re.IGNORECASE)
    for linha in linhas[:80]:
        achados = list(rx.finditer(linha))
        for i, m in enumerate(achados):
            chave = m.lastgroup
            fim = achados[i + 1].start() if i + 1 < len(achados) else len(linha)
            valor = linha[m.end():fim].strip(" :\t")
            if chave and valor and chave not in empresa:
                empresa[chave] = valor
    return empresa


def _depois_de(linhas, marcador, maximo=3):
    for i, l in enumerate(linhas):
        if marcador in normalizar(l):
            return [x for x in linhas[i + 1:i + 1 + maximo]]
    return []


def _extrair_datas(linhas):
    emissao = ""
    for l in linhas:
        m = re.search(r"(\d{1,2})\s+de\s+([A-Za-zçÇãÃ]+)\s+de\s+(\d{4})", l)
        if m and normalizar(l).startswith(("goiania", "aparecida", "goiânia")) or (m and len(l) < 60):
            mes = _mes_num(m.group(2))
            if mes:
                try:
                    emissao = date(int(m.group(3)), mes, int(m.group(1))).isoformat()
                except ValueError:
                    pass
    validade = ""
    texto_validade = ""
    for i, l in enumerate(linhas[:12]):
        if "valido" in normalizar(l):
            junto = " ".join(linhas[i:i + 2])
            m = re.search(r"V[AÁ]LIDO\s+(?:AT[EÉ]\s+)?([A-Za-zçÇ]+)\s*(?:DE\s*)?(\d{4})", junto, re.IGNORECASE)
            if m:
                texto_validade = f"{m.group(1).capitalize()} {m.group(2)}"
                mes = _mes_num(m.group(1))
                if mes:
                    dia = 1
                    if emissao:
                        dia = int(emissao[8:10])
                    try:
                        validade = date(int(m.group(2)), mes, dia).isoformat()
                    except ValueError:
                        validade = date(int(m.group(2)), mes, 1).isoformat()
            break
    if not validade and emissao:
        d = datetime.strptime(emissao, "%Y-%m-%d").date()
        try:
            validade = d.replace(year=d.year + 1).isoformat()
        except ValueError:
            validade = (d + timedelta(days=365)).isoformat()
    return emissao, validade, texto_validade


def _split_lista(texto):
    partes = [p.strip(" .;") for p in re.split(r",\s*|;\s*", texto or "")]
    return [p for p in partes if p]


def _novo_risco(nome, tipo=""):
    return {"agente": nome, "tipo": tipo, "setor": "", "cargos": [], "descricao": "", "sugestoes": "",
            "danos": "", "atividade": "", "perigo": "", "fonte": "", "propagacao": "", "exposicao": "",
            "avaliacao": "", "probabilidade": "", "efeito": "", "nivel": "", "classificacao": "",
            "controle": ""}


def _achar_risco(riscos, nome):
    alvo = normalizar(nome).strip(" (")
    for r in riscos:
        a = normalizar(r["agente"]).strip(" (")
        if a == alvo or (len(alvo) > 6 and (a.startswith(alvo) or alvo.startswith(a))):
            return r
    return None


def _extrair_antecipacao(blocos, riscos):
    """Tabelas 'AGENTES DO TIPO: X' com Setor/Cargo/Descrição/Sugestões/Riscos."""
    tipo, atual, ativo = "", None, False
    rotulos = {
        "setor": "setor", "cargo": "cargos", "descri": "descricao", "sugest": "sugestoes",
        "riscos (poss": "danos",
    }
    for b in blocos:
        if b["tipo"] == "p":
            if b["nivel"] and len(b["texto"]) < 120:
                ativo = "antecipa" in normalizar(b["texto"])
            continue
        if not ativo:
            continue
        for linha in b["linhas"]:
            junto = " ".join(linha)
            m = re.match(r"AGENTES DO TIPO:\s*(.+)", junto, re.IGNORECASE)
            if m:
                tipo = m.group(1).strip().capitalize()
                continue
            if len(linha) == 1:
                nome = linha[0]
                atual = _achar_risco(riscos, nome)
                if atual is None:
                    atual = _novo_risco(nome, tipo)
                    riscos.append(atual)
                elif not atual["tipo"]:
                    atual["tipo"] = tipo
                continue
            if atual is None or len(linha) < 2:
                continue
            chave_txt = normalizar(linha[0])
            for pref, campo in rotulos.items():
                if chave_txt.startswith(pref):
                    valor = linha[1]
                    if campo == "cargos":
                        atual["cargos"] = _split_lista(valor)
                    elif not atual[campo]:
                        atual[campo] = valor
                    break


_TIPOS_AGENTE = {"fisico": "Físico", "quimico": "Químico", "biologico": "Biológico",
                 "ergonomico": "Ergonômico", "acidentes": "Acidentes", "acidente": "Acidentes"}


def _extrair_exposicoes(blocos, riscos):
    """Tabelas de EXPOSIÇÕES (reconhecimento): fonte, trajetória, tempo e nível."""
    atual, espera_niveis = None, False
    for b in blocos:
        if b["tipo"] != "t":
            continue
        for linha in b["linhas"]:
            n = [normalizar(c) for c in linha]
            eh_linha_agente = "agente" in n and (n[0].startswith("tipo agente") or any(c in _TIPOS_AGENTE for c in n))
            if eh_linha_agente:
                i = n.index("agente")
                if i + 1 < len(linha) and linha[i + 1]:
                    nome = linha[i + 1]
                    atual = _achar_risco(riscos, nome)
                    if atual is None:
                        if riscos:
                            atual, espera_niveis = None, False
                            continue
                        atual = _novo_risco(nome)
                        riscos.append(atual)
                    for c in n[:i]:
                        if c in _TIPOS_AGENTE and not atual["tipo"]:
                            atual["tipo"] = _TIPOS_AGENTE[c]
                    if "tipo avaliacao" in n:
                        j = n.index("tipo avaliacao")
                        if j + 1 < len(linha) and not atual["avaliacao"]:
                            atual["avaliacao"] = linha[j + 1]
                    else:
                        m = re.search(r"tipo avalia[çc][ãa]o\s+(\w+)", " ".join(linha), re.IGNORECASE)
                        if m and not atual["avaliacao"]:
                            atual["avaliacao"] = m.group(1)
                espera_niveis = False
                continue
            if atual is None:
                continue
            if n and n[0].startswith("atividade(s)") and len(linha) >= 2 and not atual["atividade"]:
                atual["atividade"] = linha[1]
                if len(linha) >= 4 and n[2].startswith("perigo") and not atual["perigo"]:
                    atual["perigo"] = linha[3]
            if n and n[0].startswith(("fontes gerad", "fonte gerad")) and len(linha) >= 2:
                if not atual["fonte"]:
                    atual["fonte"] = linha[1]
                for k, c in enumerate(n):
                    if c.startswith("meio de propag") and k + 1 < len(linha) and not atual["propagacao"]:
                        atual["propagacao"] = linha[k + 1]
                    if c.startswith("tipo / tempo") and k + 1 < len(linha) and not atual["exposicao"]:
                        atual["exposicao"] = linha[k + 1]
            juntos = " ".join(linha)
            m = re.search(r"Situa[çc][ãa]o de Controle da Avalia[çc][ãa]o:\s*([^/|]+)", juntos)
            if m and not atual["controle"]:
                atual["controle"] = re.split(r"\s+N[íi]vel", m.group(1))[0].strip()
            valores = [c for c in linha if c]
            if (len(valores) >= 4 and re.match(r"^Exposi[çc][ãa]o ", valores[0])
                    and re.match(r"^\d", valores[2]) and not atual["probabilidade"]):
                atual["probabilidade"], atual["efeito"], atual["nivel"], atual["classificacao"] = valores[:4]
                espera_niveis = False
                continue
            if "probabilidade" in n and any(c.startswith("efeito") or "efeito" in c for c in n):
                espera_niveis = True
                continue
            if espera_niveis:
                valores = [c for c in linha if c]
                if len(valores) >= 4 and not atual["probabilidade"]:
                    atual["probabilidade"], atual["efeito"], atual["nivel"], atual["classificacao"] = valores[:4]
                espera_niveis = False


def _extrair_inventario(blocos, riscos):
    """Inventário de riscos do PGR: tabela + parágrafos Atividade/Perigo/Riscos."""
    atual = None
    for b in blocos:
        if b["tipo"] == "t":
            cab = [normalizar(c) for c in b["linhas"][0]]
            if cab[:2] == ["setor", "agente"] and "probabilidade" in cab and len(b["linhas"]) > 1:
                v = b["linhas"][1]
                atual = _achar_risco(riscos, v[1])
                if atual is None:
                    atual = _novo_risco(v[1])
                    riscos.append(atual)
                atual["setor"] = atual["setor"] or v[0]
                if not atual["cargos"]:
                    atual["cargos"] = _split_lista(v[2])
                atual["probabilidade"], atual["efeito"], atual["nivel"], atual["classificacao"] = (v + [""] * 7)[3:7]
            else:
                atual = None
        elif atual is not None:
            t = b["texto"]
            m = re.match(r"Atividade\(s\)/Processo\(s\):\s*(.*)", t)
            if m:
                atual["atividade"] = m.group(1).strip() or atual["atividade"]
                continue
            m = re.match(r"Perigo\(s\):\s*(.*)", t)
            if m:
                atual["perigo"] = m.group(1).strip() or atual["perigo"]
                continue
            if t.startswith("Riscos (Poss"):
                continue
            if b["nivel"]:
                atual = None


def _extrair_medicoes(blocos):
    medicoes, vistos = [], set()
    ativo = False
    for b in blocos:
        if b["tipo"] != "t":
            continue
        for linha in b["linhas"]:
            j = normalizar(" ".join(linha))
            if j.startswith("avaliacoes quantitativas"):
                ativo = True
                continue
            if not ativo:
                continue
            n0 = normalizar(linha[0])
            if n0 == "agente":
                continue
            if n0.startswith(("epi(s)", "epc(s)", "recomendados", "reconhecimento")):
                ativo = False
                continue
            valores = [c for c in linha if c != ""]
            if len(valores) >= 6:
                chave = (normalizar(valores[0]), normalizar(valores[1]))
                if chave in vistos:
                    continue
                vistos.add(chave)
                v = valores + [""] * 8
                medicoes.append({"agente": v[0], "fonte": v[1], "intensidade": v[2], "tecnica": v[3],
                                 "nivel_acao": v[4], "limite": v[5], "exposicao": v[6]})
    return medicoes


def _extrair_epis(blocos):
    epis, cas, epcs_rec, epcs_uti = [], [], [], []
    epis_uti = []
    modo, linhas_modo = None, []
    for b in blocos:
        if b["tipo"] != "t":
            continue
        for linha in b["linhas"]:
            n0 = normalizar(linha[0])
            if n0 in ("epi(s)", "epis"):
                modo, linhas_modo = "epi", []
                continue
            if n0 in ("epc(s)", "epcs"):
                modo, linhas_modo = "epc", []
                continue
            if modo and n0.startswith("recomendados") and len(linha) >= 2:
                linhas_modo.append(linha[1])
                if modo == "epi" and len(linhas_modo) == 3:
                    if not epis:
                        epis = _split_lista(linhas_modo[0])
                        epis_uti = _split_lista(linhas_modo[1])
                        cas = [c for c in _split_lista(linhas_modo[2]) if re.match(r"^\d+$", c)]
                    modo = None
                elif modo == "epc" and len(linhas_modo) == 2:
                    if not epcs_rec:
                        epcs_rec = _split_lista(linhas_modo[0])
                        epcs_uti = _split_lista(linhas_modo[1])
                    modo = None
                continue
            if modo and not n0.startswith("recomendados"):
                modo = None
    return {"recomendados": epis, "utilizados": epis_uti or epis, "cas": cas}, \
        {"recomendados": epcs_rec, "utilizados": epcs_uti}


def _extrair_funcoes(blocos, riscos):
    funcoes = []

    def add(nome, descricao=""):
        nome = _limpo(nome)
        if not nome or len(nome) > 60:
            return
        for f in funcoes:
            if normalizar(f["nome"]) == normalizar(nome):
                if descricao and not f["descricao"]:
                    f["descricao"] = descricao
                return
        funcoes.append({"nome": nome, "setor": "OBRAS", "descricao": descricao})

    pendente = None
    for b in blocos:
        if b["tipo"] == "t":
            for linha in b["linhas"]:
                n = [normalizar(c) for c in linha]
                idx_f = [k for k, c in enumerate(n) if c == "funcao" or c.endswith(" funcao")]
                if idx_f:
                    i = idx_f[-1]
                    if i + 1 < len(linha):
                        nome = linha[i + 1]
                        if normalizar(nome) != "0":
                            pendente = nome
                            add(nome)
                            continue
                if pendente and linha:
                    ultimo = linha[-1]
                    if len(ultimo) > 40 and not n[-1].startswith(("tipo agente", "exposi")):
                        add(pendente, ultimo)
                        pendente = None
        else:
            if pendente and len(b["texto"]) > 40 and not b["nivel"]:
                add(pendente, b["texto"])
                pendente = None
    # Primeiro cargo do PCMSO vem em parágrafos soltos ("Encarregado de obras" ... "Descrição das atividades").
    textos = [b["texto"] for b in blocos if b["tipo"] == "p"]
    for i, t in enumerate(textos):
        if normalizar(t) == "descricao das atividades" and i + 1 < len(textos):
            anteriores = textos[max(0, i - 8):i]
            for cand in anteriores:
                for r in riscos:
                    for c in r["cargos"]:
                        if normalizar(c) == normalizar(cand):
                            add(c, textos[i + 1])
    for r in riscos:
        for c in r["cargos"]:
            add(c)
    return funcoes


def _extrair_plano(blocos):
    acoes = []
    responsaveis, prioridades = {}, {}
    for b in blocos:
        if b["tipo"] != "t":
            continue
        cab = b["linhas"][0]
        ncab = [normalizar(c) for c in cab]
        if ncab and ncab[0] == "acao" and len(cab) > 3:
            meses = cab[1:]
            for linha in b["linhas"][1:]:
                marcas = [i for i, c in enumerate(linha[1:]) if c.strip().upper() == "X"]
                texto = linha[0]
                if not marcas and acoes and texto[:1].islower() and not acoes[-1]["acao"].endswith("."):
                    acoes[-1]["acao"] = f"{acoes[-1]['acao']} {texto}".strip()
                    continue
                acoes.append({"acao": texto, "meses": [meses[i] for i in marcas if i < len(meses)],
                              "tipo": "", "responsavel": "", "prioridade": ""})
            for a in acoes:
                a["todos_meses"] = meses
        elif ncab[:2] == ["tipo", "acao"] and len(cab) >= 3:
            destino = responsaveis if ncab[2].startswith("respons") else prioridades
            for linha in b["linhas"][1:]:
                if len(linha) >= 3:
                    destino[normalizar(linha[1])[:60]] = (linha[0], linha[2])
    for a in acoes:
        k = normalizar(a["acao"])[:60]
        for chave, (tipo, resp) in responsaveis.items():
            if k[:40] == chave[:40]:
                a["tipo"], a["responsavel"] = tipo, resp
        for chave, (tipo, prio) in prioridades.items():
            if k[:40] == chave[:40]:
                a["tipo"] = a["tipo"] or tipo
                a["prioridade"] = prio
    return acoes


def _extrair_exames(blocos, funcoes):
    """Quadro de exames do PCMSO: (código) exame | adm | periódico | mud | ret | dem."""
    exames = []
    funcao_atual = None
    nomes = {normalizar(f["nome"]): f["nome"] for f in funcoes}
    for b in blocos:
        if b["tipo"] == "p":
            if normalizar(b["texto"]) in nomes:
                funcao_atual = nomes[normalizar(b["texto"])]
            continue
        for linha in b["linhas"]:
            n = [normalizar(c) for c in linha]
            idx_f = [k for k, c in enumerate(n) if c == "funcao" or c.endswith(" funcao")]
            if idx_f:
                i = idx_f[-1]
                if i + 1 < len(linha) and normalizar(linha[i + 1]) in nomes:
                    funcao_atual = nomes[normalizar(linha[i + 1])]
            j = " ".join(linha)
            if len(linha) >= 3 and (re.match(r"^\(\s*\d{3,4}\)", linha[0]) or n[0] == "exame clinico"):
                m = re.match(r"^\(\s*(\d{3,4})\)\s*(.*)", linha[0])
                codigo, nome = (m.group(1), m.group(2).strip()) if m else ("", linha[0])
                v = (linha + [""] * 6)[:6]
                exames.append({"funcao": funcao_atual or "", "codigo": codigo, "exame": nome,
                               "admissional": v[1].upper() == "X", "periodicidade": v[2],
                               "mudanca": v[3].upper() == "X", "retorno": v[4].upper() == "X",
                               "demissional": v[5].upper() == "X"})
            del j
    # Exames que vieram no texto corrido (o 1º quadro às vezes não é tabela no Word).
    return exames


def _exames_texto_xml(doc, funcoes):
    """Recupera linhas de exame escritas fora de tabela (ex.: 'Exame Clínico X 12 meses X X X')."""
    texto = re.sub(r"\s+", " ", " ".join(t.text or "" for t in doc.element.body.iter(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t")))
    achados = []
    for m in re.finditer(r"(Exame Cl[íi]nico|\(\s*\d{3,4}\)\s*.{3,60}?)\s+(X?)\s*(\d+\s*meses)\s*((?:X\s*){0,3})", texto):
        nome = m.group(1).strip()
        cm = re.match(r"\(\s*(\d{3,4})\)\s*(.*)", nome)
        codigo, nome = (cm.group(1), cm.group(2).strip(" .")) if cm else ("", nome)
        achados.append((codigo, nome, m.group(2) == "X", m.group(3)))
    return achados


def _secoes_texto(blocos, nivel_secao):
    """Seções na ordem do documento, com parágrafos e tabelas (para o gerador)."""
    secoes, atual = [], None
    for b in blocos:
        if b["tipo"] == "p":
            t = b["texto"]
            nivel = b["nivel"]
            eh_secao = nivel and nivel <= nivel_secao and len(t) < 120 and "SUMÁRIO" not in t.upper()
            if not eh_secao and nivel and normalizar(t).lstrip("- ").startswith(("plano de acao",)):
                eh_secao = True
            if eh_secao:
                atual = {"titulo": t.lstrip("-– ").strip(), "blocos": []}
                secoes.append(atual)
                continue
            if atual is None:
                continue
            if nivel >= 3 and len(t) < 90 and not t.endswith(";"):
                atual["blocos"].append({"tipo": "subtitulo", "texto": t.lstrip("-– ").strip()})
            else:
                estilo = "lista" if "list" in (b["estilo"] or "").lower() else "texto"
                atual["blocos"].append({"tipo": estilo, "texto": t})
        elif atual is not None:
            atual["blocos"].append({"tipo": "tabela", "linhas": b["linhas"]})
    return secoes


def _nivel_secao(blocos):
    for b in blocos:
        if b["tipo"] == "p" and b["nivel"] and "SUMÁRIO" in b["texto"].upper():
            return b["nivel"]
    niveis = [b["nivel"] for b in blocos if b["tipo"] == "p" and b["nivel"]]
    return min(niveis) if niveis else 1


def _fotos(doc):
    """Fotos do relatório fotográfico (sem logos e assinaturas), sem repetidas."""
    from io import BytesIO
    import hashlib
    try:
        from PIL import Image
    except Exception:
        Image = None
    fotos, vistos = [], set()
    # Só as imagens da parte de anexos fotográficos (quando o documento tem essa seção).
    permitidos = None
    corpo = list(doc.element.body.iterchildren())
    inicio = None
    for i, el in enumerate(corpo):
        t = normalizar("".join(el.itertext()))
        if "relatorio fotografico" in t and len(t) < 200:
            inicio = i
    if inicio is not None:
        permitidos = set()
        chave = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
        for el in corpo[inicio:]:
            t = normalizar("".join(el.itertext()))
            if "relatorio de analise" in t or "identificacao do cliente" in t:
                break
            for x in el.iter():
                rid = x.get(chave)
                if rid:
                    permitidos.add(rid)
    for rid, rel in doc.part.rels.items():
        if "image" not in rel.reltype:
            continue
        if permitidos is not None and rid not in permitidos:
            continue
        try:
            blob = rel.target_part.blob
        except Exception:
            continue
        h = hashlib.md5(blob).hexdigest()
        if h in vistos:
            continue
        vistos.add(h)
        if Image is None:
            continue
        try:
            im = Image.open(BytesIO(blob))
            w, hgt = im.size
            if w < 250 or hgt < 200 or hgt > w * 1.4:
                continue  # logos pequenos e páginas digitalizadas/assinaturas
            cores = im.convert("RGB").resize((24, 24)).getcolors(24 * 24) or []
            if len(cores) < 120:
                continue  # logotipos de poucas cores
        except Exception:
            continue
        fotos.append((rel.target_part.partname, blob))
    fotos.sort(key=lambda x: int(re.sub(r"\D", "", str(x[0])) or 0))
    return [b for _, b in fotos]


def detectar_tipo(blocos) -> str:
    texto = normalizar(" ".join(_texto_corrido(blocos[:400])))
    pcmso = texto.count("pcmso") + texto.count("controle medico") + texto.count("crm")
    pgr = texto.count("pgr") + texto.count("gerenciamento de riscos") + texto.count("inventario de riscos")
    return "PCMSO" if pcmso > pgr else "PGR"


def ler_programa(caminho, tipo=None):
    """Lê o .docx e devolve (tipo, dados, fotos)."""
    doc, blocos = ler_blocos(caminho)
    tipo = tipo or detectar_tipo(blocos)
    linhas = _texto_corrido(blocos)
    empresa = _extrair_empresa(linhas)
    resp_emp = ""
    for i, l in enumerate(linhas):
        if "responsavel da empresa" in normalizar(l) and i + 1 < len(linhas):
            resp_emp = re.sub(r"^\d+\.\s*", "", linhas[i + 1]).strip()
            break
    empresa["responsavel"] = resp_emp
    emissao, validade, texto_validade = _extrair_datas(linhas)

    riscos = []
    _extrair_antecipacao(blocos, riscos)
    _extrair_inventario(blocos, riscos)
    _extrair_exposicoes(blocos, riscos)
    funcoes = _extrair_funcoes(blocos, riscos)
    epis, epcs = _extrair_epis(blocos)
    dados = {
        "empresa": empresa,
        "emissao_documento": emissao,
        "validade_texto": texto_validade,
        "funcoes": funcoes,
        "riscos": riscos,
        "epis": epis,
        "epcs": epcs,
        "plano_acao": _extrair_plano(blocos),
        "secoes": _secoes_texto(blocos, _nivel_secao(blocos)),
    }
    if tipo == "PGR":
        dados["medicoes"] = _extrair_medicoes(blocos)
        tec = {}
        for l in _depois_de(linhas, "tecnico(s) responsavel", 4):
            m = re.match(r"(NOME|REGISTRO|TITULA[ÇC][ÃA]O)\s*:\s*(.*)", l, re.IGNORECASE)
            if m:
                tec[normalizar(m.group(1))[:4]] = m.group(2).strip()
        dados["responsavel_tecnico"] = {"nome": tec.get("nome", ""), "registro": tec.get("regi", ""),
                                        "titulo": tec.get("titu", "")}
    else:
        medicos = []
        for i, l in enumerate(linhas[:120]):
            m = re.match(r"NOME:\s*(.+)", l, re.IGNORECASE)
            if m and i + 1 < len(linhas):
                c = re.match(r"CRM:\s*(.+)", linhas[i + 1], re.IGNORECASE)
                if c:
                    medicos.append({"nome": m.group(1).strip(), "crm": c.group(1).strip()})
        coord = {"nome": "", "crm": ""}
        for i in range(len(linhas) - 1, 0, -1):
            c = re.search(r"CRM:\s*([\w\-/]+)", linhas[i])
            if c and i > 120:
                coord["crm"] = c.group(1)
                coord["nome"] = linhas[i - 1].strip()
                break
        for l in linhas:
            m = re.search(r"Assinado de forma digital por ([^:]+):", l)
            if m:
                coord["nome_assinatura"] = m.group(1).strip()
                coord["assinado_digitalmente"] = True
        dados["medico_coordenador"] = coord
        dados["medicos_examinadores"] = medicos
        exames = _extrair_exames(blocos, funcoes)
        # Linhas de exame que no Word não estão em tabela (ficam no texto corrido).
        extras = _exames_texto_xml(doc, funcoes)
        nomes_tab = {normalizar(e["exame"]) for e in exames}
        faltando = [x for x in extras if normalizar(x[1]) not in nomes_tab]
        if faltando:
            novos = []
            for f in (funcoes or [{"nome": ""}]):
                for codigo, nome, adm, per in faltando:
                    if any(normalizar(n["exame"]) == normalizar(nome) and n["funcao"] == f["nome"] for n in novos):
                        continue
                    novos.append({"funcao": f["nome"], "codigo": codigo, "exame": nome, "admissional": adm,
                                  "periodicidade": per, "mudanca": True, "retorno": True, "demissional": True})
            exames = novos + exames
        # Quadros iguais para todas as funções: se algum veio sem função, replica.
        sem_funcao = [e for e in exames if not e["funcao"]]
        if sem_funcao and funcoes:
            exames = [e for e in exames if e["funcao"]]
            for f in funcoes:
                for e in sem_funcao:
                    exames.append(dict(e, funcao=f["nome"]))
        vistos, unicos = set(), []
        for e in exames:
            k = (normalizar(e["funcao"]), normalizar(e["exame"]))
            if k not in vistos:
                vistos.add(k)
                unicos.append(e)
        # Ordem: exame clínico primeiro
        unicos.sort(key=lambda e: (normalizar(e["funcao"]), 0 if "clinico" in normalizar(e["exame"]) else 1))
        dados["exames"] = unicos
    return tipo, dados, emissao, validade, _fotos(doc) if tipo == "PGR" else []


# =============================================================================
# Armazenamento
# =============================================================================
def _vazio():
    return {
        "versao_formato": 1,
        "config": {"aviso_dias": 60, "urgente_dias": 30, "capa": {"PGR": "A", "PCMSO": "A"}},
        "PGR": {"versoes": [], "anexos": [], "cientes": []},
        "PCMSO": {"versoes": [], "anexos": [], "cientes": []},
    }


def carregar():
    if not os.path.exists(ARQUIVO_DADOS):
        return _vazio()
    try:
        with open(ARQUIVO_DADOS, "r", encoding="utf-8") as f:
            dados = json.load(f)
    except (OSError, ValueError):
        return _vazio()
    base = _vazio()
    for k, v in base.items():
        dados.setdefault(k, v)
    for t in TIPOS:
        for k, v in base[t].items():
            dados[t].setdefault(k, deepcopy(v))
    for k, v in base["config"].items():
        dados["config"].setdefault(k, v)
    return dados


def salvar(dados):
    os.makedirs(PASTA_PROGRAMAS, exist_ok=True)
    tmp = ARQUIVO_DADOS + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=1)
    os.replace(tmp, ARQUIVO_DADOS)


def versao_atual(dados, tipo):
    versoes = dados.get(tipo, {}).get("versoes") or []
    return versoes[-1] if versoes else None


def _nome_seguro(nome):
    return re.sub(r'[\\/:*?"<>|]+', "_", nome).strip()


def adicionar_versao(dados, tipo, caminho_origem, conteudo, emissao, validade, responsavel="", observacao="",
                     fotos=None):
    """Copia o arquivo original para programas/<tipo>/originais e registra a versão."""
    pasta = os.path.join(PASTA_PROGRAMAS, tipo, "originais")
    os.makedirs(pasta, exist_ok=True)
    nome = f"{emissao or date.today().isoformat()} - {_nome_seguro(os.path.basename(caminho_origem))}"
    destino = os.path.join(pasta, nome)
    if os.path.abspath(caminho_origem) != os.path.abspath(destino):
        shutil.copy2(caminho_origem, destino)
    lista_fotos = []
    if fotos:
        pasta_fotos = os.path.join(PASTA_PROGRAMAS, tipo, "fotos", (emissao or "sem_data"))
        os.makedirs(pasta_fotos, exist_ok=True)
        for i, blob in enumerate(fotos, 1):
            ext = ".png" if blob[:4] == b"\x89PNG" else ".jpg"
            cam = os.path.join(pasta_fotos, f"foto_{i:02d}{ext}")
            with open(cam, "wb") as f:
                f.write(blob)
            lista_fotos.append(cam.replace("\\", "/"))
    versoes = dados[tipo]["versoes"]
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    versoes.append({
        "numero": len(versoes) + 1,
        "importado_em": agora,
        "atualizado_em": agora,
        "arquivo": destino.replace("\\", "/"),
        "emissao": emissao,
        "validade": validade,
        "responsavel": responsavel,
        "observacao": observacao,
        "fotos": lista_fotos,
        "dados": conteudo,
    })
    return versoes[-1]


def atualizar_datas(dados, tipo, emissao, validade, responsavel=None, observacao=None):
    v = versao_atual(dados, tipo)
    if not v:
        return
    v["emissao"], v["validade"] = emissao, validade
    if responsavel is not None:
        v["responsavel"] = responsavel
    if observacao is not None:
        v["observacao"] = observacao
    v["atualizado_em"] = datetime.now().strftime("%Y-%m-%d %H:%M")


def adicionar_anexo(dados, tipo, caminho, titulo="", data=""):
    """Copia um laudo para a pasta do programa (lista dos laudos que vão no PDF gerado)."""
    pasta = os.path.join(PASTA_PROGRAMAS, tipo, "anexos")
    os.makedirs(pasta, exist_ok=True)
    destino = os.path.join(pasta, _nome_seguro(os.path.basename(caminho)))
    if os.path.abspath(caminho) != os.path.abspath(destino):
        shutil.copy2(caminho, destino)
    anexos = dados[tipo]["anexos"]
    anexos[:] = [a for a in anexos if os.path.normpath(a["arquivo"]) != os.path.normpath(destino)]
    anexos.append({"arquivo": destino.replace("\\", "/"),
                   "titulo": titulo or os.path.splitext(os.path.basename(caminho))[0],
                   "data": data or "", "anexado_em": datetime.now().strftime("%Y-%m-%d %H:%M")})


def remover_anexo(dados, tipo, arquivo):
    dados[tipo]["anexos"] = [a for a in dados[tipo]["anexos"] if a["arquivo"] != arquivo]


# =============================================================================
# Situação (vencimento)
# =============================================================================
NIVEIS = {
    "sem": ("Não cadastrado", "Importe o documento para acompanhar o vencimento."),
    "ok": ("Em dia", ""),
    "atencao": ("Atenção", ""),
    "urgente": ("Urgente", ""),
    "vencido": ("Vencido", ""),
}


def situacao(dados, tipo, hoje=None):
    hoje = hoje or date.today()
    v = versao_atual(dados, tipo)
    if not v or not v.get("validade"):
        return {"nivel": "sem", "rotulo": NIVEIS["sem"][0], "texto": NIVEIS["sem"][1], "dias": None}
    validade = datetime.strptime(v["validade"][:10], "%Y-%m-%d").date()
    dias = (validade - hoje).days
    cfg = dados.get("config", {})
    if dias < 0:
        nivel, texto = "vencido", f"Venceu há {-dias} dia{'s' if -dias != 1 else ''} ({data_br(v['validade'])})."
    elif dias <= int(cfg.get("urgente_dias", 30)):
        nivel, texto = "urgente", f"Vence em {dias} dia{'s' if dias != 1 else ''} ({data_br(v['validade'])})."
    elif dias <= int(cfg.get("aviso_dias", 60)):
        nivel, texto = "atencao", f"Vence em {dias} dias ({data_br(v['validade'])})."
    else:
        nivel, texto = "ok", f"Válido até {data_br(v['validade'])} ({dias} dias)."
    return {"nivel": nivel, "rotulo": NIVEIS[nivel][0], "texto": texto, "dias": dias}
