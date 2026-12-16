"""Monta as marcações por empresa/obra a partir dos PDFs do mês.

Entram dois PDFs:
- a lista de alocados ("FOLHA DE PAGAMENTO 11"): obras como títulos
  ("• TERRAL 134...", "➡️SPE CABRAL...") e, embaixo, os funcionários escritos
  à mão, às vezes com apelido, nome incompleto ou erro de digitação
  ("Vitor Gabriel admissão 05/05 falta 02 a 06");
- os holerites: trazem o nome completo e certo, o cargo e a admissão.

Cada nome da lista é ligado ao holerite mais parecido (palavra por palavra,
tolerando letra trocada e nome cortado). Quem foi ligado por semelhança fica
marcado para conferir; quem está no holerite e não apareceu em nenhuma obra
vai para "Sem obra". O resultado é uma sugestão: a tela mostra tudo antes de salvar.
"""
import io
import re
from difflib import SequenceMatcher
from typing import Dict, List, Optional, Tuple

from . import empresas
from .listas_empresas import normalizar_nome

# Uma linha com essas palavras é de pessoa (anotação do mês), não título de obra.
_PALAVRAS_PESSOA = ("ADMISS", "FALTA", "RESCIS", "FERIAS", "AFAST", "ATESTADO", "DEMIT", "DESLIG",
                    "ABANDONO", "LICENCA", "TRANSFER", "SAIU", "ENTROU")
# Palavras típicas de nome de obra/empresa.
_PALAVRAS_EMPRESA = ("SPE", "LTDA", "EMPREEND", "INCORPORA", "CONSTRU", "RESIDENCIAL", "CONDOMINIO",
                     "EDIFICIO", "ENGENHARIA", "IMOBILIARI", "ALAMEDA", "OBRA", "S/A", "EIRELI",
                     "PARTICIPACOES", "SERVICO", "PINTURA", "TORRE", "LOTEAMENTO")
_CONTINUACAO_TITULO = {"LTDA", "S/A", "SA", "EIRELI", "ME", "EPP", "SPE", "LTDA."}
_RE_CPF = re.compile(r"\d{3}\.?\d{3}\.?\d{3}-?\d{2}")
_RE_CORTE_NOME = re.compile(
    r"\b(?:ADMISS|FALTA|FALTOU|FAZER|RESCIS|FERIAS|AFAST|ATESTADO|DEMIT|DESLIG|ABANDONO|LICENCA|DIA|DIAS|"
    r"CPF|ENTROU|SAIU|TRANSFER|OBS)\w*|[\d.,;:()=/\-–]", re.IGNORECASE)
_PARTICULAS = {"DA", "DE", "DO", "DAS", "DOS", "E"}

LIMITE_NOTA = 0.72  # 0..1: abaixo disso o nome não é ligado a ninguém
LIMITE_SOBRA = 0.6  # 2ª rodada: só entre quem sobrou dos dois lados (sempre fica para conferir)
LIMITE_EXATO = 0.97  # acima disso não precisa conferir

# Quem tem holerite e não está em nenhuma obra da lista fica alocado na própria empresa.
# A FJ mantém o nome de sempre, para as listas já salvas continuarem sendo substituídas.
OBRA_PADRAO_FJ = "FJ SERVICO E PINTURA LTDA"


def obra_padrao() -> str:
    """Nome da "obra" da própria empresa aberta (onde fica quem não está em nenhuma obra)."""
    emp = empresas.ativa()
    if emp["id"] == empresas.EMPRESA_INICIAL["id"]:
        return OBRA_PADRAO_FJ
    return normalizar_nome(emp["nome"])


def _prefixo_propria_empresa() -> str:
    """Começo do título que indica a própria empresa na lista de alocados (ex.: "FJ SERVI")."""
    palavras = normalizar_nome(empresas.nome_ativa()).split()
    if not palavras:
        return ""
    return palavras[0] + (" " + palavras[1][:5] if len(palavras) > 1 else "")

# Função da ficha de EPI conforme o cargo do holerite.
FUNCAO_POR_CARGO = (("ENCARREG", "ENCARREGADO DE OBRAS"), ("PINTOR", "PINTOR DE OBRAS"))
FUNCAO_PADRAO = "SERVENTE DE OBRAS"


def funcao_epi(cargo: str) -> str:
    cargo_n = normalizar_nome(cargo)
    for chave, funcao in FUNCAO_POR_CARGO:
        if chave in cargo_n:
            return funcao
    return FUNCAO_PADRAO


def _limpar_simbolos(texto: str) -> str:
    """Tira setas, emojis e marcadores ("•", "➡️") e normaliza (maiúsculo, sem acento)."""
    texto = "".join(c if (c.isalnum() or c in " .,;:/-–()=&'") else " " for c in str(texto or ""))
    return normalizar_nome(texto)


# ---------------------------------------------------------------------------
# Comparação de nomes
# ---------------------------------------------------------------------------
def _palavras(nome: str) -> List[str]:
    return [p for p in normalizar_nome(nome).replace("-", " ").split() if p not in _PARTICULAS]


def _sim(a: str, b: str) -> float:
    if a == b:
        return 1.0
    if min(len(a), len(b)) >= 3 and (b.startswith(a) or a.startswith(b)):
        return 0.9
    return SequenceMatcher(None, a, b).ratio()


def nota_nome(escrito: str, oficial: str) -> float:
    """Quanto o nome escrito (às vezes incompleto/errado) combina com o nome oficial. 0..1.

    Cada palavra escrita procura a palavra mais parecida do nome oficial; o primeiro
    nome pesa mais. Nome incompleto ("Vitor Gabriel") não é penalizado.
    """
    pe, po = _palavras(escrito), _palavras(oficial)
    if not pe or not po:
        return 0.0
    if pe == po:
        return 1.0
    primeiro = _sim(pe[0], po[0])
    if primeiro < 0.6:
        return 0.0
    usadas, notas = set(), []
    for p in pe[1:]:
        melhor, idx = 0.0, None
        for i, q in enumerate(po[1:], start=1):
            if i in usadas:
                continue
            s = _sim(p, q)
            if s > melhor:
                melhor, idx = s, i
        if idx is not None and melhor >= 0.6:
            usadas.add(idx)
        notas.append(melhor)
    if not notas:  # só o primeiro nome ("Eumar", "Robson")
        return primeiro * 0.9
    resto = sum(notas) / len(notas)
    return 0.4 * primeiro + 0.6 * resto


def nomes_batem(a: str, b: str) -> bool:
    return max(nota_nome(a, b), nota_nome(b, a)) >= LIMITE_EXATO


def mais_parecido(nome: str, candidatos) -> Tuple[Optional[str], float]:
    """(candidato, nota) do mais parecido acima do limite, ou (None, 0)."""
    melhor, nota = None, 0.0
    for c in candidatos:
        s = max(nota_nome(nome, c), nota_nome(c, nome))
        if s > nota:
            melhor, nota = c, s
    return (melhor, nota) if nota >= LIMITE_NOTA else (None, 0.0)


# ---------------------------------------------------------------------------
# Leitura da lista de alocados
# ---------------------------------------------------------------------------
def ler_linhas_pdf(pdf_bytes: bytes) -> List[str]:
    """Texto do PDF, uma linha por item (todas as páginas em sequência)."""
    import pdfplumber

    linhas: List[str] = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text() or ""
            linhas += [l.strip() for l in texto.split("\n") if l.strip()]
            pagina.flush_cache()
    return linhas


def _tem(palavras, texto_norm: str) -> bool:
    return any(re.search(r"(?<![A-Z])" + re.escape(p), texto_norm) for p in palavras)


def _limpar_titulo(linha: str) -> str:
    t = _limpar_simbolos(linha)
    t = re.sub(r"CNPJ.*$", "", t)
    t = re.sub(r"^[\s\-–:=.]+|[\s\-–:=.]+$", "", t)
    return re.sub(r"\s+", " ", t).strip()


def _nome_na_linha(linha: str) -> str:
    """"Vitor Gabriel admissão 05/05 falta 02 a 06" -> "VITOR GABRIEL"."""
    t = _limpar_simbolos(_RE_CPF.sub(" ", linha))
    t = re.sub(r"^\d+\s*[-.)]?\s*", "", t)  # numeração "1 - "
    m = _RE_CORTE_NOME.search(t)
    if m:
        t = t[:m.start()]
    return re.sub(r"\s+", " ", t).strip()


def classificar_linha(linha: str) -> str:
    """'titulo', 'pessoa' ou 'ignorar'."""
    bruto = linha.strip()
    norm = _limpar_simbolos(bruto)
    if not norm or len(norm) < 3:
        return "ignorar"
    if re.match(r"^(FOLHA|RELACAO|LISTA)\b", norm) and not _tem(_PALAVRAS_EMPRESA, norm):
        return "ignorar"  # cabeçalho do documento ("FOLHA DE PAGAMENTO 11")
    if _tem(_PALAVRAS_PESSOA, norm):
        return "pessoa"
    marcador = bruto[:1] in "•●▪■*►➡→"
    if marcador or _tem(_PALAVRAS_EMPRESA, norm) or bruto.endswith(("=", ":")):
        return "titulo"
    nome = _nome_na_linha(bruto)
    if nome and re.fullmatch(r"[A-Z ]+", nome):
        return "pessoa"
    return "ignorar"


def _novo_func(reg: Optional[dict], escrito: str = "", nota: float = 1.0, obs: str = "") -> dict:
    reg = reg or {}
    return {
        "nome": normalizar_nome(reg.get("Nome") or escrito),
        "cargo": reg.get("Cargo", ""),
        "cpf": reg.get("CPF", ""),
        "empresa": reg.get("Empresa", ""),
        "admissao": reg.get("Admissão", ""),
        "cbo": "",
        "alocacao": "",
        "faltas_totais": 0,
        "faltas_seg_sex": False,
        # Só para a tela de conferência:
        "_escrito": escrito,
        "_nota": round(nota, 2),
        "_sem_holerite": not reg,
        "_obs": obs,
    }


def montar_alocacao(linhas_alocados: List[str], registros_holerites: List[dict]) -> Dict[str, object]:
    """Devolve {"obras": {obra: [func...]}, "sem_obra": [func...], "nao_achados": [(obra, escrito)]}.

    `func` tem o formato da lista do DP (nome, cargo, cpf, empresa, admissao...)
    e mais as chaves "_escrito", "_nota", "_sem_holerite" e "_obs" para a conferência.
    """
    OBRA_PADRAO = obra_padrao()
    prefixo_empresa = _prefixo_propria_empresa()
    # Holerites sem repetição (o mesmo funcionário pode ter 2 páginas).
    holerites: Dict[str, dict] = {}
    for r in registros_holerites or []:
        chave = normalizar_nome(r.get("Nome", ""))
        if chave and chave not in holerites:
            holerites[chave] = r

    # 1) Separa títulos e pessoas.
    entradas = []  # (obra, escrito, obs, cpfs)
    obra_atual, ultimo_tipo = None, None
    for linha in linhas_alocados or []:
        tipo = classificar_linha(linha)
        if tipo == "titulo":
            titulo = _limpar_titulo(linha)
            if not titulo:
                continue
            if prefixo_empresa and normalizar_nome(titulo).startswith(prefixo_empresa):
                titulo = OBRA_PADRAO  # sempre o mesmo nome, para a lista do mês seguinte substituir a anterior
            if ultimo_tipo == "titulo" and obra_atual and obra_atual != OBRA_PADRAO and (
                    titulo in _CONTINUACAO_TITULO or len(titulo.split()) == 1):
                obra_atual = f"{obra_atual} {titulo}"  # título quebrado em duas linhas
            else:
                obra_atual = titulo
            ultimo_tipo = "titulo"
        elif tipo == "pessoa":
            escrito = _nome_na_linha(linha)
            if not escrito:
                continue
            obs = _limpar_simbolos(linha)
            obs = obs[obs.find(escrito) + len(escrito):] if escrito in obs else ""
            cpfs = [re.sub(r"\D", "", c) for c in _RE_CPF.findall(linha)]
            entradas.append((obra_atual or "SEM OBRA NO TITULO", escrito, obs.strip(" .,-").lower(), cpfs))
            ultimo_tipo = "pessoa"

    # 2) Liga cada nome escrito a um holerite. Primeiro os pares mais certos,
    #    para um nome vago ("Rafael") não roubar o holerite de outro.
    pares = []
    cpf_para_nome = {re.sub(r"\D", "", r.get("CPF", "")): n for n, r in holerites.items() if r.get("CPF")}
    for i, (_obra, escrito, _obs, cpfs) in enumerate(entradas):
        for c in cpfs:
            if c in cpf_para_nome:
                pares.append((2.0, i, cpf_para_nome[c]))
        for nome_hol in holerites:
            nota = nota_nome(escrito, nome_hol)
            if nota >= LIMITE_NOTA:
                pares.append((nota, i, nome_hol))
    pares.sort(key=lambda p: -p[0])
    ligacao: Dict[int, Tuple[str, float]] = {}
    usados = set()
    for nota, i, nome_hol in pares:
        if i in ligacao or nome_hol in usados:
            continue
        ligacao[i] = (nome_hol, min(nota, 1.0))
        usados.add(nome_hol)

    # 2ª rodada: nome muito diferente ("Rafael Constantino Soares" x "RAPHAEL DE JESUS
    # CONSTANTINO"), mas só entre quem ficou sem par dos dois lados.
    sobras = []
    for i, (_obra, escrito, _obs, _cpfs) in enumerate(entradas):
        if i in ligacao:
            continue
        for nome_hol in holerites:
            if nome_hol not in usados:
                nota = max(nota_nome(escrito, nome_hol), nota_nome(nome_hol, escrito))
                if nota >= LIMITE_SOBRA:
                    sobras.append((nota, i, nome_hol))
    for nota, i, nome_hol in sorted(sobras, key=lambda p: -p[0]):
        if i in ligacao or nome_hol in usados:
            continue
        ligacao[i] = (nome_hol, min(nota, LIMITE_NOTA - 0.01))
        usados.add(nome_hol)

    obras: Dict[str, List[dict]] = {}
    nao_achados = []
    for i, (obra, escrito, obs, _cpfs) in enumerate(entradas):
        lista = obras.setdefault(obra, [])
        if i in ligacao:
            nome_hol, nota = ligacao[i]
            lista.append(_novo_func(holerites[nome_hol], escrito, nota, obs))
        else:
            lista.append(_novo_func(None, escrito, 0.0, obs))
            nao_achados.append((obra, escrito))

    # 3) Quem tem holerite e não apareceu em nenhuma obra fica na própria empresa.
    sem_obra = [_novo_func(r, "", 1.0, f"não estava na lista: ficou na {empresas.sigla_ativa()}")
                for n, r in holerites.items() if n not in usados]
    if sem_obra:
        obras.setdefault(OBRA_PADRAO, []).extend(sem_obra)
        obras[OBRA_PADRAO].sort(key=lambda f: f["nome"])
    return {"obras": obras, "sem_obra": [], "nao_achados": nao_achados}


# ---------------------------------------------------------------------------
# Fichas de EPI
# ---------------------------------------------------------------------------
def nome_da_ficha(arquivo: str) -> str:
    """"FICHA EPI JOAO DA SILVA -.docx" -> "JOAO DA SILVA"."""
    nome = re.sub(r"\.docx$", "", arquivo, flags=re.IGNORECASE)
    nome = re.sub(r"^FICHA\s+EPI\s+", "", nome, flags=re.IGNORECASE)
    return normalizar_nome(nome.strip().rstrip("-").strip())


def ficha_da_pessoa(nome: str, arquivos_fichas: List[str]):
    """(arquivo, exato) da ficha de EPI dessa pessoa, ou (None, False).

    exato=False quando ligou por nome parecido (erro de digitação): vale conferir.
    """
    alvo = normalizar_nome(nome)
    por_nome = {nome_da_ficha(a): a for a in arquivos_fichas}
    if alvo in por_nome:
        return por_nome[alvo], True
    parecido, nota = mais_parecido(alvo, list(por_nome))
    if parecido and nota >= 0.85:
        return por_nome[parecido], nota >= LIMITE_EXATO
    return None, False
