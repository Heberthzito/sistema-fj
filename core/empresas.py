"""Empresas atendidas pelo sistema (multiempresa).

Cada empresa tem a sua própria pasta de trabalho, com os mesmos arquivos de sempre:
    modelos\\            fichas de EPI, modelos de documentos
    saidas\\             documentos gerados
    programas\\          PGR / PCMSO (programas.json, originais, anexos, beta)
    funcionarios.xlsx    cadastro de funcionários
    listas_empresas.json listas de obras (Gerar em Lote) e o resto das configurações

A empresa que já existia (FJ) continua usando a pasta do próprio sistema, então
nada precisa ser movido. Empresas novas ficam em  empresas\\<NOME>\\.

Ao abrir, o sistema entra (os.chdir) na pasta da empresa escolhida por último. Assim
todo o código que já usava "modelos", "saidas", "programas"... passa a ler e gravar
os dados daquela empresa, sem misturar com as outras.

Arquivos do próprio sistema (tema, menu, log, ícone, atualização) ficam sempre na
pasta do sistema: use caminho_sistema().

A lista fica em empresas.json, na pasta do sistema:
    {"ativa": "fj", "empresas": [{"id", "nome", "sigla", "cnpj", "pasta"}]}
"""
import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata

NOME_SISTEMA = "Sistema Unificado"
SUBTITULO_SISTEMA = "RH · SST · EPI · DP"

PASTA_EMPRESAS = "empresas"

# Empresa que já existia antes do multiempresa: usa a pasta do sistema.
EMPRESA_INICIAL = {
    "id": "fj",
    "nome": "FJ SERVIÇOS E PINTURAS LTDA",
    "sigla": "FJ",
    "cnpj": "",
    "pasta": ".",
}

# Modelos genéricos copiados para uma empresa nova (as fichas de EPI de cada pessoa não).
_MODELOS_COPIAVEIS = ("modelo",)


def _pasta_do_sistema() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


PASTA_SISTEMA = _pasta_do_sistema()
ARQUIVO = os.path.join(PASTA_SISTEMA, "empresas.json")


def caminho_sistema(*partes) -> str:
    """Caminho de um arquivo que é do sistema (não de uma empresa)."""
    return os.path.join(PASTA_SISTEMA, *partes)


# ---------------------------------------------------------------- leitura

def _padrao() -> dict:
    return {"ativa": EMPRESA_INICIAL["id"], "empresas": [dict(EMPRESA_INICIAL)]}


def carregar() -> dict:
    try:
        with open(ARQUIVO, "r", encoding="utf-8") as f:
            dados = json.load(f)
    except (OSError, ValueError):
        return _padrao()
    empresas = [e for e in dados.get("empresas", []) if isinstance(e, dict) and e.get("id") and e.get("nome")]
    if not empresas:
        return _padrao()
    for e in empresas:
        e.setdefault("sigla", sigla_de(e["nome"]))
        e.setdefault("cnpj", "")
        e.setdefault("pasta", os.path.join(PASTA_EMPRESAS, e["id"]))
    ativa = dados.get("ativa")
    if ativa not in {e["id"] for e in empresas}:
        ativa = empresas[0]["id"]
    return {"ativa": ativa, "empresas": empresas}


def salvar(dados: dict):
    tmp = ARQUIVO + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ARQUIVO)


def listar() -> list:
    return carregar()["empresas"]


def buscar(id_empresa: str):
    return next((e for e in listar() if e["id"] == id_empresa), None)


_ATIVA = None  # empresa em uso nesta janela (definida por entrar())


def ativa() -> dict:
    """Empresa em uso agora."""
    if _ATIVA:
        return _ATIVA
    dados = carregar()
    return next(e for e in dados["empresas"] if e["id"] == dados["ativa"])


def nome_ativa() -> str:
    return ativa()["nome"]


def sigla_ativa() -> str:
    return ativa().get("sigla") or sigla_de(nome_ativa())


def pasta_absoluta(empresa: dict) -> str:
    pasta = empresa.get("pasta") or "."
    return os.path.normpath(pasta if os.path.isabs(pasta) else os.path.join(PASTA_SISTEMA, pasta))


# ---------------------------------------------------------------- nomes

def _sem_acento(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(c for c in nfkd if not unicodedata.combining(c))


_PALAVRAS_IGNORADAS = {"DA", "DE", "DO", "DAS", "DOS", "E", "LTDA", "ME", "EPP", "EIRELI", "SA"}


def sigla_de(nome: str) -> str:
    """'FJ SERVIÇOS E PINTURAS LTDA' -> 'FJ'; 'Construtora Alfa' -> 'CA'."""
    palavras = [re.sub(r"[^A-Z0-9]", "", p) for p in re.split(r"\s+", _sem_acento(nome).upper().strip())]
    palavras = [p for p in palavras if p]
    uteis = [p for p in palavras if p not in _PALAVRAS_IGNORADAS] or palavras
    if not uteis:
        return "?"
    if 2 <= len(uteis[0]) <= 3:
        return uteis[0]
    return "".join(p[0] for p in uteis[:2])


def nome_para_arquivo(nome: str) -> str:
    """Nome da empresa sem acento e sem caracteres proibidos no Windows."""
    limpo = re.sub(r'[<>:"/\\|?*]', " ", _sem_acento(nome)).upper()
    limpo = re.sub(r"\b(LTDA|ME|EPP|EIRELI|S\.?A\.?)\b\.?", " ", limpo)
    return re.sub(r"\s+", " ", limpo).strip(" .") or "EMPRESA"


def _id_de(nome: str, existentes) -> str:
    base = re.sub(r"[^a-z0-9]+", "_", _sem_acento(nome).lower()).strip("_")[:40] or "empresa"
    novo, n = base, 2
    while novo in existentes:
        novo, n = f"{base}_{n}", n + 1
    return novo


def mesmo_nome(a: str, b: str) -> bool:
    """Compara nomes de empresa ignorando acentos, LTDA, pontuação etc."""
    def norm(t):
        return re.sub(r"[^A-Z0-9]", "", nome_para_arquivo(t))
    return bool(a and b) and norm(a) == norm(b)


# ---------------------------------------------------------------- ações

def entrar(id_empresa: str = None) -> dict:
    """Entra na pasta da empresa (a escolhida por último, se não disser qual)."""
    global _ATIVA
    dados = carregar()
    id_empresa = id_empresa or dados["ativa"]
    empresa = next((e for e in dados["empresas"] if e["id"] == id_empresa), dados["empresas"][0])
    pasta = pasta_absoluta(empresa)
    for sub in ("modelos", "saidas"):
        os.makedirs(os.path.join(pasta, sub), exist_ok=True)
    os.chdir(pasta)
    _ATIVA = empresa
    return empresa


def definir_ativa(id_empresa: str):
    dados = carregar()
    if id_empresa not in {e["id"] for e in dados["empresas"]}:
        raise ValueError("Empresa não encontrada.")
    dados["ativa"] = id_empresa
    salvar(dados)


def criar(nome: str, sigla: str = "", cnpj: str = "", copiar_modelos_de: str = None) -> dict:
    """Cadastra uma empresa nova com a pasta dela pronta.

    copiar_modelos_de: id de uma empresa cujos modelos genéricos (modelo_*.docx, Relação,
    planilha de funcionários só com o cabeçalho) servem de ponto de partida.
    """
    nome = re.sub(r"\s+", " ", (nome or "").strip())
    if len(nome) < 2:
        raise ValueError("Digite o nome da empresa.")
    dados = carregar()
    if any(mesmo_nome(nome, e["nome"]) for e in dados["empresas"]):
        raise ValueError("Já existe uma empresa com esse nome.")
    id_novo = _id_de(nome, {e["id"] for e in dados["empresas"]})
    pasta_rel = os.path.join(PASTA_EMPRESAS, nome_para_arquivo(nome))
    n = 2
    while os.path.exists(os.path.join(PASTA_SISTEMA, pasta_rel)):
        pasta_rel = os.path.join(PASTA_EMPRESAS, f"{nome_para_arquivo(nome)} {n}")
        n += 1
    empresa = {
        "id": id_novo,
        "nome": nome.upper(),
        "sigla": (sigla or "").strip().upper()[:3] or sigla_de(nome),
        "cnpj": (cnpj or "").strip(),
        "pasta": pasta_rel,
    }
    destino = pasta_absoluta(empresa)
    for sub in ("modelos", "saidas", "programas"):
        os.makedirs(os.path.join(destino, sub), exist_ok=True)

    origem = buscar(copiar_modelos_de) if copiar_modelos_de else None
    if origem:
        _copiar_modelos(pasta_absoluta(origem), destino)

    dados["empresas"].append(empresa)
    salvar(dados)
    return empresa


def editar(id_empresa: str, nome: str = None, sigla: str = None, cnpj: str = None) -> dict:
    """Muda nome, sigla ou CNPJ. A pasta continua a mesma (os dados não se movem)."""
    dados = carregar()
    empresa = next((e for e in dados["empresas"] if e["id"] == id_empresa), None)
    if not empresa:
        raise ValueError("Empresa não encontrada.")
    if nome is not None:
        nome = re.sub(r"\s+", " ", nome.strip())
        if len(nome) < 2:
            raise ValueError("Digite o nome da empresa.")
        if any(mesmo_nome(nome, e["nome"]) for e in dados["empresas"] if e["id"] != id_empresa):
            raise ValueError("Já existe uma empresa com esse nome.")
        empresa["nome"] = nome.upper()
    if sigla is not None:
        empresa["sigla"] = sigla.strip().upper()[:3] or sigla_de(empresa["nome"])
    if cnpj is not None:
        empresa["cnpj"] = cnpj.strip()
    salvar(dados)
    global _ATIVA
    if _ATIVA and _ATIVA["id"] == id_empresa:
        _ATIVA = empresa
    return empresa


def _copiar_modelos(origem: str, destino: str):
    pasta_o = os.path.join(origem, "modelos")
    pasta_d = os.path.join(destino, "modelos")
    try:
        nomes = os.listdir(pasta_o)
    except OSError:
        nomes = []
    for nome in nomes:
        n = _sem_acento(nome).lower()
        if not n.endswith(".docx") or n.startswith("~$"):
            continue
        if n.startswith(_MODELOS_COPIAVEIS) or ("rela" in n and "func" in n):
            try:
                shutil.copy2(os.path.join(pasta_o, nome), os.path.join(pasta_d, nome))
            except OSError:
                pass
    _copiar_cabecalho_planilha(os.path.join(origem, "funcionarios.xlsx"),
                               os.path.join(destino, "funcionarios.xlsx"))


def _copiar_cabecalho_planilha(origem: str, destino: str):
    """Cria funcionarios.xlsx vazio com as mesmas colunas (sem os funcionários da outra empresa)."""
    if not os.path.exists(origem) or os.path.exists(destino):
        return
    try:
        from openpyxl import Workbook, load_workbook
        wb_o = load_workbook(origem, read_only=True)
        cabecalho = next(wb_o.active.iter_rows(min_row=1, max_row=1, values_only=True), ())
        wb_o.close()
        wb = Workbook()
        wb.active.append([c for c in cabecalho])
        wb.save(destino)
    except Exception:
        pass


# ---------------------------------------------------------------- reabrir

def reiniciar_programa():
    """Abre o sistema de novo (quem chama fecha a janela atual)."""
    env = {k: v for k, v in os.environ.items() if not (k.startswith("_MEI") or k.startswith("_PYI"))}
    if getattr(sys, "frozen", False):
        # Sem isso o .exe novo poderia reaproveitar a pasta temporária deste.
        env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
        cmd = [sys.executable]
    else:
        cmd = [sys.executable, os.path.join(PASTA_SISTEMA, "main.py")]
    flags = 0x00000008 if os.name == "nt" else 0  # DETACHED_PROCESS
    subprocess.Popen(cmd, cwd=PASTA_SISTEMA, env=env, creationflags=flags, close_fds=True)
