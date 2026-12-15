"""Compara PGR/PCMSO com as Ordens de Serviço, Fichas de EPI e o cadastro.

Tudo é feito por palavras-chave (sinônimos abaixo), então "Máscara" e
"Respirador PFF2" contam como o mesmo EPI. Para ensinar um sinônimo novo,
acrescente a palavra na lista correspondente.
"""
import glob
import hashlib
import os
import re

from core.programas_sst import normalizar, versao_atual

try:
    from core.modelos_vigencia import modelo_vigente
except Exception:  # pragma: no cover
    def modelo_vigente(c, hoje=None):
        return c

# --------------------------------------------------------------------------- sinônimos
RISCOS = {
    "ruido": ("Ruído", ["ruido"]),
    "hidrocarbonetos": ("Hidrocarbonetos / solventes", ["hidrocarboneto", "solvente", "diluente", "verniz", "tintas a base"]),
    "silica": ("Sílica / poeira", ["silica", "poeira"]),
    "postura": ("Postura / ergonomia", ["postura"]),
    "altura": ("Trabalho em altura", ["altura"]),
    "balancim": ("Balancim / cadeira suspensa", ["balancim", "cadeira suspensa", "cadeirinha", "andaime suspenso",
                                                 "andaimes suspensos"]),
    "calor": ("Calor", ["calor"]),
    "radiacao_solar": ("Radiação solar / céu aberto", ["ceu aberto", "radiacao solar", "radiacao nao ionizante"]),
    "projecao": ("Projeção de partículas", ["projecao de particulas"]),
}

EPIS = {
    "protetor_auricular": ("Protetor auricular (plug)", ["protetor auricular", "proteror auricular", "auricular",
                                                         "plug", "tampao"]),
    "abafador": ("Protetor auricular tipo concha", ["concha", "abafador"]),
    "respirador": ("Respirador / máscara PFF2", ["respirador", "mascara", "pff2", "pff 2"]),
    "capacete": ("Capacete", ["capacete"]),
    "cinturao": ("Cinturão paraquedista", ["cinturao", "cinto de seguranca", "paraquedista", "para-quedista",
                                           "trava queda e cinto", "cinto"]),
    "trava_quedas": ("Trava-quedas", ["trava-queda", "trava queda", "trava quedas"]),
    "talabarte": ("Talabarte", ["talabarte"]),
    "botina": ("Botina / calçado de segurança", ["botina", "calcado", "sapato"]),
    "luva": ("Luvas", ["luva"]),
    "oculos": ("Óculos de segurança", ["oculos"]),
    "uniforme": ("Uniforme", ["uniforme"]),
    "protetor_solar": ("Protetor solar", ["protetor solar", "protetor pele", "protetor de pele", "creme protetor",
                                          "cremes protetores"]),
}

# Controle médico que costuma acompanhar cada risco (confirmar sempre com o médico coordenador).
EXAMES_POR_RISCO = {
    "silica": [("Raio-X de tórax (padrão OIT)", ["raio", "rx", "radiografia"], "Alta"),
               ("Espirometria", ["espirometria"], "Alta")],
    "ruido": [("Audiometria", ["audiometria"], "Média")],
    "hidrocarbonetos": [("Hemograma", ["hemograma"], "Média")],
    "altura": [("Eletrocardiograma", ["eletrocardiograma", "ecg"], "Baixa"),
               ("Glicemia", ["glicose", "glicemia"], "Baixa")],
}

FUNCOES_CANON = {"pintor": "Pintor de obras", "servente": "Servente de obras", "encarregado": "Encarregado de obras"}

GRAVIDADE_ORDEM = {"Alta": 0, "Média": 1, "Baixa": 2}


def _chaves(texto, dicionario):
    n = normalizar(texto)
    achadas = set()
    for chave, (_rot, palavras) in dicionario.items():
        for p in palavras:
            if p in n:
                if chave == "protetor_auricular" and ("concha" in n or "abafador" in n) and "plug" not in n:
                    continue
                achadas.add(chave)
                break
    if dicionario is EPIS and "trava" in n and "cinto" in n:
        achadas.add("cinturao")
    return achadas


def rotulo_risco(c):
    return RISCOS.get(c, (c,))[0]


def rotulo_epi(c):
    return EPIS.get(c, (c,))[0]


def funcao_canonica(nome):
    n = normalizar(nome)
    for k, v in FUNCOES_CANON.items():
        if k in n:
            return v
    return (nome or "").strip().capitalize()


# --------------------------------------------------------------------------- leitura dos modelos
def _linhas_docx(caminho):
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    d = docx.Document(caminho)
    linhas, tabelas = [], []
    for el in d.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            t = Paragraph(el, d).text.strip()
            if t:
                linhas.append(t)
        elif tag == "tbl":
            tb = Table(el, d)
            linhas_tb = []
            for row in tb.rows:
                cels, ant = [], None
                for c in row.cells:
                    if c._tc is ant:
                        continue
                    ant = c._tc
                    cels.append(c.text.strip())
                linhas_tb.append(cels)
                for c in cels:
                    for parte in c.split("\n"):
                        if parte.strip():
                            linhas.append(parte.strip())
            tabelas.append(linhas_tb)
    return linhas, tabelas


def _trecho(linhas, inicio_rx, fim_rx):
    out, dentro = [], False
    for l in linhas:
        u = normalizar(l)
        if not dentro and re.search(inicio_rx, u):
            dentro = True
            resto = re.split(inicio_rx, u, maxsplit=1)[-1]
            if len(resto) > 3:
                out.append(l)
            continue
        if dentro and re.search(fim_rx, u):
            break
        if dentro:
            out.append(l)
    return out


def _tabela_epis(tabelas):
    """Linhas QTD | EQUIPAMENTO | ... | C.A. das fichas de EPI."""
    itens = []
    for tb in tabelas:
        idx_eq = idx_ca = None
        for linha in tb:
            n = [normalizar(c) for c in linha]
            if "equipamento" in n and any(c in ("c.a.", "ca", "c.a") for c in n):
                idx_eq = n.index("equipamento")
                idx_ca = [i for i, c in enumerate(n) if c in ("c.a.", "ca", "c.a")][0]
                continue
            if idx_eq is not None and len(linha) > max(idx_eq, idx_ca):
                eq, ca = linha[idx_eq].strip(), linha[idx_ca].strip()
                if eq and normalizar(eq) != "equipamento":
                    itens.append((eq, ca if re.match(r"^\d+$", ca) else ""))
    return itens


def ler_ordens_servico(pasta_modelos="modelos"):
    """Devolve [{nome, arquivo, funcoes, riscos:set, epis:set, entregues:[(eq, ca)]}]."""
    modelos = [
        ("OS Pintor", "modelo_certificado_pintor.docx", ["Pintor de obras"]),
        ("OS Servente", "modelo_certificado_servente.docx", ["Servente de obras"]),
        ("OS Balancim", "modelo_certificado_balancim.docx", None),
    ]
    saida = []
    for nome, arq, funcoes in modelos:
        caminho = modelo_vigente(os.path.join(pasta_modelos, arq))
        if not os.path.exists(caminho):
            continue
        try:
            linhas, tabelas = _linhas_docx(caminho)
        except Exception:
            continue
        inicio_os = next((i for i, l in enumerate(linhas) if "ordem de servico" in normalizar(l)), 0)
        corpo = linhas[inicio_os:]
        riscos_txt = _trecho(corpo, r"riscos? e avalia|agentes associados|risco e avalia",
                             r"^(•\s*)?(epis?\b|equipamentos de protecao individual)")
        epis_txt = _trecho(corpo, r"^(epis?\b|equipamentos de protecao individual)",
                           r"^(epcs?\b|equipamentos de protecao coletiva|medidas preventivas)")
        riscos = set()
        for l in riscos_txt:
            if "nao identificado" in normalizar(l):
                continue
            riscos |= _chaves(l, RISCOS)
        epis = set()
        for l in epis_txt:
            epis |= _chaves(l, EPIS)
        entregues = _tabela_epis(tabelas)
        saida.append({"nome": nome, "arquivo": caminho, "funcoes": funcoes, "riscos": riscos, "epis": epis,
                      "entregues": entregues})
    return saida


def ler_fichas_epi(pasta_modelos="modelos"):
    """Une os EPIs/CAs de todas as fichas de EPI: {(eq_chave, ca): {"eq": texto, "funcoes": set, "arquivos": n}}."""
    arquivos = sorted(glob.glob(os.path.join(pasta_modelos, "FICHA EPI *.docx")))
    base = os.path.join(pasta_modelos, "modelo_ficha_epi_base.docx")
    if os.path.exists(base):
        arquivos.append(base)
    agregado = {}
    funcoes_vistas = set()
    for arq in arquivos:
        caminho = modelo_vigente(arq)
        if not os.path.exists(caminho):
            caminho = arq
        try:
            linhas, tabelas = _linhas_docx(caminho)
        except Exception:
            continue
        funcao = ""
        for tb in tabelas:
            for linha in tb:
                n = [normalizar(c) for c in linha]
                for i, c in enumerate(n):
                    m = re.search(r"funcao:\s*([a-z ]+)", c)
                    if m and m.group(1).strip():
                        funcao = funcao or funcao_canonica(m.group(1))
                    elif c == "funcao" and i + 1 < len(linha) and linha[i + 1] and "{{" not in linha[i + 1]:
                        funcao = funcao or funcao_canonica(linha[i + 1])
        if funcao:
            funcoes_vistas.add(funcao)
        for eq, ca in _tabela_epis(tabelas):
            for chave in (_chaves(eq, EPIS) or {normalizar(eq)}):
                k = (chave, ca)
                item = agregado.setdefault(k, {"eq": eq, "funcoes": set(), "arquivos": 0})
                item["arquivos"] += 1
                if funcao:
                    item["funcoes"].add(funcao)
    return agregado, funcoes_vistas, len(arquivos)


def ler_cargos_cadastro(caminho="funcionarios.xlsx"):
    if not os.path.exists(caminho):
        return {}
    try:
        import openpyxl
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
        ws = wb.active
        linhas = list(ws.iter_rows(values_only=True))
        wb.close()
    except Exception:
        return {}
    if not linhas:
        return {}
    cab = [normalizar(c) for c in linhas[0]]
    if "cargo" not in cab:
        return {}
    i = cab.index("cargo")
    contagem = {}
    for r in linhas[1:]:
        if r and i < len(r) and r[i]:
            c = str(r[i]).strip()
            contagem[c] = contagem.get(c, 0) + 1
    return contagem


# --------------------------------------------------------------------------- comparação
def _item(lista, programa, gravidade, categoria, funcao, texto, onde):
    chave = f"{programa}|{categoria}|{funcao}|{normalizar(texto)}"
    lista.append({
        "id": hashlib.md5(chave.encode("utf-8")).hexdigest()[:12],
        "programa": programa, "gravidade": gravidade, "categoria": categoria,
        "funcao": funcao or "Todas", "texto": texto, "onde": onde,
    })


def comparar(dados, pasta_modelos="modelos", cadastro="funcionarios.xlsx"):
    """Devolve {"itens": [...], "fontes": [...]} com as divergências encontradas."""
    itens, fontes = [], []
    pgr = versao_atual(dados, "PGR")
    pcmso = versao_atual(dados, "PCMSO")
    pgr_d = pgr["dados"] if pgr else None
    pcmso_d = pcmso["dados"] if pcmso else None

    ordens = ler_ordens_servico(pasta_modelos)
    fontes += [o["nome"] + (" (modelo antigo, vale até 31/12/2026)" if "modelo antigo" in o["arquivo"] else "")
               for o in ordens]
    fichas, funcoes_fichas, n_fichas = ler_fichas_epi(pasta_modelos)
    if n_fichas:
        fontes.append(f"{n_fichas} fichas de EPI")
    cargos = ler_cargos_cadastro(cadastro)
    if cargos:
        fontes.append("cadastro de funcionários")

    if pgr_d:
        funcoes_pgr = {funcao_canonica(f["nome"]) for f in pgr_d.get("funcoes", [])}
        riscos_pgr = set()
        riscos_por_funcao = {}
        for r in pgr_d.get("riscos", []):
            ch = _chaves(r["agente"], RISCOS)
            riscos_pgr |= ch
            for c in r.get("cargos") or []:
                riscos_por_funcao.setdefault(funcao_canonica(c), set()).update(ch)
        epis_txt = (pgr_d.get("epis") or {}).get("recomendados", []) + (pgr_d.get("epis") or {}).get("utilizados", [])
        epis_pgr = set()
        for e in epis_txt:
            epis_pgr |= _chaves(e, EPIS)
        for r in pgr_d.get("riscos", []):  # EPIs citados nas sugestões de controle
            pass
        cas_pgr = set((pgr_d.get("epis") or {}).get("cas", []))

        # Funções usadas no programa x funções do PGR
        usadas = {}
        for c, n in cargos.items():
            usadas.setdefault(funcao_canonica(c), 0)
            usadas[funcao_canonica(c)] += n
        for f in funcoes_fichas:
            usadas.setdefault(f, 0)
        for f, n in sorted(usadas.items()):
            if f not in funcoes_pgr:
                extra = f" ({n} no cadastro)" if n else ""
                _item(itens, "PGR", "Alta", "Função", f,
                      f"A função '{f}'{extra} é usada no sistema, mas não existe no PGR.",
                      "PGR (incluir a função) ou cadastro de funcionários")
        for f in sorted(funcoes_pgr):
            tem_os = any(o["funcoes"] and f in o["funcoes"] for o in ordens)
            if ordens and not tem_os:
                _item(itens, "PGR", "Baixa", "Ordem de Serviço", f,
                      f"A função '{f}' está no PGR, mas não tem modelo de Ordem de Serviço próprio.",
                      "modelos (criar OS da função)")

        # Riscos e EPIs das Ordens de Serviço e fichas (agrupados por item)
        riscos_fora, epis_fora = {}, {}
        for o in ordens:
            funcs = o["funcoes"]
            alvo = ", ".join(funcs) if funcs else "Todas"
            for r in o["riscos"] - riscos_pgr:
                riscos_fora.setdefault(r, []).append(o["nome"])
            if funcs:
                riscos_ref = set()
                for f in funcs:
                    riscos_ref |= riscos_por_funcao.get(f, riscos_pgr)
                for r in sorted(riscos_ref - o["riscos"]):
                    _item(itens, "PGR", "Média", "Risco", alvo,
                          f"O PGR aponta '{rotulo_risco(r)}', mas a {o['nome']} não informa esse risco ao trabalhador.",
                          os.path.basename(o["arquivo"]))
            if epis_pgr:
                for e in o["epis"] - epis_pgr:
                    epis_fora.setdefault(e, []).append(o["nome"])
                if funcs:
                    for e in sorted(epis_pgr - o["epis"]):
                        _item(itens, "PGR", "Baixa", "EPI", alvo,
                              f"O PGR recomenda '{rotulo_epi(e)}', mas a {o['nome']} não lista esse EPI.",
                              os.path.basename(o["arquivo"]))
        entregues = dict(fichas)
        for o in ordens:
            for eq, ca in o["entregues"]:
                for ch in (_chaves(eq, EPIS) or {normalizar(eq)}):
                    entregues.setdefault((ch, ca), {"eq": eq, "funcoes": set(o["funcoes"] or []), "arquivos": 1})
        if epis_pgr:
            for ch in {k[0] for k in entregues} - epis_pgr:
                if ch in EPIS:
                    epis_fora.setdefault(ch, []).append("fichas de EPI")

        def _junta(nomes):
            nomes = list(dict.fromkeys(nomes))
            return nomes[0] if len(nomes) == 1 else ", ".join(nomes[:-1]) + " e " + nomes[-1]

        for r, origem in sorted(riscos_fora.items()):
            _item(itens, "PGR", "Média", "Risco", "Todas",
                  f"'{rotulo_risco(r)}' aparece em {_junta(origem)}, mas não foi avaliado no PGR.",
                  "PGR (avaliar o risco) ou a Ordem de Serviço")
        for e, origem in sorted(epis_fora.items()):
            _item(itens, "PGR", "Média", "EPI", "Todas",
                  f"'{rotulo_epi(e)}' aparece em {_junta(origem)}, mas não consta na lista de EPIs do PGR.",
                  "PGR (lista de EPIs) ou OS/fichas")
        if cas_pgr:
            cas_fichas = {}
            for (ch, ca), info in entregues.items():
                if ca:
                    cas_fichas.setdefault(ca, info["eq"])
            fora = {ca: eq for ca, eq in cas_fichas.items() if ca not in cas_pgr}
            if fora and len(fora) == len(cas_fichas):
                lista = ", ".join(f"{ca} ({eq.title()})" for ca, eq in sorted(fora.items()))
                _item(itens, "PGR", "Alta", "CA", "Todas",
                      f"Nenhum CA das fichas de EPI consta no PGR. Fichas: {lista}. PGR: {', '.join(sorted(cas_pgr))}.",
                      "PGR (CAs utilizados) ou fichas de EPI")
            else:
                for ca, eq in sorted(fora.items()):
                    _item(itens, "PGR", "Alta", "CA", "Todas",
                          f"CA {ca} ({eq.title()}) é usado nas fichas de EPI, mas não consta no PGR.",
                          "PGR (CAs utilizados) ou fichas de EPI")

        # Classificação crítica sem ação imediata
        criticos = [r for r in pgr_d.get("riscos", []) if re.match(r"^[34]", r.get("classificacao", ""))]
        acoes = [a for a in pgr_d.get("plano_acao", []) if a.get("meses")]
        textos_secoes = " ".join(" ".join(b.get("texto", "") for b in s["blocos"])
                                 for s in pgr_d.get("secoes", []) if "metas" in normalizar(s["titulo"]))
        if criticos and "nenhuma acao imediata" in normalizar(textos_secoes):
            nomes = ", ".join(r["agente"] for r in criticos)
            _item(itens, "PGR", "Alta", "Plano de ação", "Todas",
                  f"Riscos classificados como críticos ({nomes}), mas o plano diz 'Nenhuma ação imediata'.",
                  "PGR (metas e prioridades)")
        for a in pgr_d.get("plano_acao", []):
            if not a.get("meses"):
                _item(itens, "PGR", "Média", "Plano de ação", "Todas",
                      f"A ação '{a['acao'][:80]}' não tem nenhum mês marcado no cronograma.",
                      "PGR (cronograma de ações)")
        del acoes

        # Medições acima do nível de ação / limite
        for m in pgr_d.get("medicoes", []):
            def num(t):
                mm = re.search(r"(\d+(?:[.,]\d+)?)", t or "")
                return float(mm.group(1).replace(",", ".")) if mm else None
            v, na, lt = num(m["intensidade"]), num(m["nivel_acao"]), num(m["limite"])
            if v is not None and lt is not None and v >= lt:
                _item(itens, "PGR", "Alta", "Medição", "Todas",
                      f"{m['agente']}: {m['intensidade']} acima do limite de tolerância ({m['limite']}).", "PGR")
            elif v is not None and na is not None and v >= na:
                _item(itens, "PGR", "Média", "Medição", "Todas",
                      f"{m['agente']}: {m['intensidade']} acima do nível de ação ({m['nivel_acao']}).", "PGR")

    # PCMSO x PGR
    if pcmso_d:
        funcoes_pcmso = {funcao_canonica(f["nome"]) for f in pcmso_d.get("funcoes", [])}
        riscos_pcmso = set()
        for r in pcmso_d.get("riscos", []):
            riscos_pcmso |= _chaves(r["agente"], RISCOS)
        if pgr_d:
            funcoes_pgr = {funcao_canonica(f["nome"]) for f in pgr_d.get("funcoes", [])}
            for f in sorted(funcoes_pgr - funcoes_pcmso):
                _item(itens, "PCMSO", "Alta", "Função", f,
                      f"A função '{f}' está no PGR, mas não está no PCMSO.", "PCMSO")
            for f in sorted(funcoes_pcmso - funcoes_pgr):
                _item(itens, "PCMSO", "Média", "Função", f,
                      f"A função '{f}' está no PCMSO, mas não está no PGR.", "PGR ou PCMSO")
            riscos_pgr = set()
            for r in pgr_d.get("riscos", []):
                riscos_pgr |= _chaves(r["agente"], RISCOS)
            for r in sorted(riscos_pgr - riscos_pcmso):
                _item(itens, "PCMSO", "Alta", "Risco", "Todas",
                      f"O PGR aponta '{rotulo_risco(r)}', mas o PCMSO não considera esse risco.", "PCMSO")
            for r in sorted(riscos_pcmso - riscos_pgr):
                _item(itens, "PCMSO", "Média", "Risco", "Todas",
                      f"O PCMSO cita '{rotulo_risco(r)}', que não está no PGR.", "PGR ou PCMSO")
        else:
            riscos_pgr = riscos_pcmso
        exames = pcmso_d.get("exames", [])
        por_funcao = {}
        for e in exames:
            por_funcao.setdefault(funcao_canonica(e["funcao"]) or "Todas", []).append(normalizar(e["exame"]))
        faltas = {}
        for f, lista in sorted(por_funcao.items()):
            junto = " ".join(lista)
            for risco in sorted(riscos_pgr | riscos_pcmso):
                for nome_ex, palavras, grav in EXAMES_POR_RISCO.get(risco, []):
                    if not any(re.search(rf"\b{re.escape(p)}", junto) for p in palavras):
                        faltas.setdefault((risco, nome_ex, grav), []).append(f)
        for (risco, nome_ex, grav), funcs in faltas.items():
            alvo = "Todas" if len(funcs) == len(por_funcao) else ", ".join(funcs)
            _item(itens, "PCMSO", grav, "Exame", alvo,
                  f"Há exposição a '{rotulo_risco(risco)}', mas o PCMSO não prevê {nome_ex} "
                  f"(confirmar com o médico coordenador).", "PCMSO (quadro de exames)")
        if usadas_cadastro := {funcao_canonica(c) for c in cargos}:
            for f in sorted(usadas_cadastro - funcoes_pcmso):
                _item(itens, "PCMSO", "Alta", "Função", f,
                      f"A função '{f}' está no cadastro de funcionários, mas não tem exames definidos no PCMSO.",
                      "PCMSO")

    itens.sort(key=lambda i: (GRAVIDADE_ORDEM.get(i["gravidade"], 9), i["programa"], i["categoria"], i["funcao"]))
    return {"itens": itens, "fontes": fontes}
