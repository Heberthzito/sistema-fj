"""Atualização automática pelo GitHub Releases.

Fluxo: verificar() consulta a última versão publicada; baixar() salva o .exe novo
ao lado do atual; aplicar_e_reiniciar() cria um pequeno script que espera o
programa fechar, troca o .exe e abre de novo.

Só o .exe é trocado: modelos\\, saidas\\, programas\\, listas e funcionarios.xlsx
ficam exatamente como estão.
"""
import json
import os
import subprocess
import sys
import ssl
import tempfile
import urllib.error
import urllib.request

from core.versao import REPO_GITHUB, TOKEN_LEITURA, VERSAO

NOME_EXE = "Sistema_Unificado_FJ.exe"
_TIMEOUT = 20


class ErroAtualizacao(Exception):
    pass


def configurado() -> bool:
    return bool(REPO_GITHUB.strip())


def rodando_como_exe() -> bool:
    return bool(getattr(sys, "frozen", False))


def _versao_tupla(texto: str):
    partes = []
    for p in texto.strip().lstrip("vV").split("."):
        num = "".join(ch for ch in p if ch.isdigit())
        partes.append(int(num) if num else 0)
    while len(partes) < 3:
        partes.append(0)
    return tuple(partes)


def _requisicao(url: str, binario: bool = False):
    cab = {"User-Agent": "SistemaUnificado-Atualizador"}
    cab["Accept"] = "application/octet-stream" if binario else "application/vnd.github+json"
    if TOKEN_LEITURA:
        cab["Authorization"] = f"Bearer {TOKEN_LEITURA}"
    return urllib.request.Request(url, headers=cab)


def _contextos_ssl():
    """Primeiro os certificados do Windows; se falhar, os do pacote certifi."""
    yield ssl.create_default_context()
    try:
        import certifi
        yield ssl.create_default_context(cafile=certifi.where())
    except Exception:  # noqa: BLE001
        pass


def _abrir(req):
    ultimo = None
    for ctx in _contextos_ssl():
        try:
            return urllib.request.urlopen(req, timeout=_TIMEOUT, context=ctx)
        except urllib.error.HTTPError:
            raise
        except urllib.error.URLError as e:
            ultimo = e
            if not isinstance(getattr(e, "reason", None), ssl.SSLError):
                break  # não é problema de certificado: não adianta tentar de novo
    raise ultimo


def _motivo(e) -> str:
    motivo = getattr(e, "reason", e)
    return f"{type(motivo).__name__}: {motivo}"


def verificar():
    """Retorna dict com versao, notas, url e tamanho se houver versão nova; senão None."""
    if not configurado():
        raise ErroAtualizacao("O endereço das atualizações ainda não foi configurado.")
    url = f"https://api.github.com/repos/{REPO_GITHUB}/releases/latest"
    try:
        with _abrir(_requisicao(url)) as r:
            dados = json.load(r)
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return None  # nenhuma versão publicada ainda
        raise ErroAtualizacao(f"O GitHub respondeu com erro {e.code}.") from e
    except OSError as e:
        raise ErroAtualizacao(
            "Sem conexão com a internet (ou o GitHub não respondeu).\n\nDetalhe: " + _motivo(e)
        ) from e

    tag = dados.get("tag_name", "")
    if _versao_tupla(tag) <= _versao_tupla(VERSAO):
        return None
    for asset in dados.get("assets", []):
        if asset.get("name", "").lower() == NOME_EXE.lower():
            # Repositório privado precisa do endereço da API; público usa o link direto.
            url_exe = asset["url"] if TOKEN_LEITURA else asset["browser_download_url"]
            return {
                "versao": tag.lstrip("vV"),
                "notas": (dados.get("body") or "").strip(),
                "url": url_exe,
                "tamanho": asset.get("size", 0),
            }
    raise ErroAtualizacao(f"A versão {tag} foi publicada sem o arquivo {NOME_EXE}.")


def _pasta_programa() -> str:
    from .empresas import PASTA_SISTEMA  # o diretório atual é a pasta da empresa aberta
    return os.path.dirname(sys.executable) if rodando_como_exe() else PASTA_SISTEMA


def baixar(info: dict, progresso=None) -> str:
    """Baixa o .exe novo para a pasta do programa e devolve o caminho."""
    destino = os.path.join(_pasta_programa(), NOME_EXE + ".novo")
    parcial = destino + ".parcial"
    total = info.get("tamanho") or 0
    feito = 0
    try:
        with _abrir(_requisicao(info["url"], binario=True)) as r, \
                open(parcial, "wb") as f:
            total = total or int(r.headers.get("Content-Length") or 0)
            while True:
                bloco = r.read(256 * 1024)
                if not bloco:
                    break
                f.write(bloco)
                feito += len(bloco)
                if progresso:
                    progresso(feito, total)
    except OSError as e:
        try:
            os.remove(parcial)
        except OSError:
            pass
        raise ErroAtualizacao("O download foi interrompido. Tente de novo.\n\nDetalhe: " + _motivo(e)) from e
    if total and feito != total:
        os.remove(parcial)
        raise ErroAtualizacao("O arquivo baixado veio incompleto. Tente de novo.")
    with open(parcial, "rb") as f:
        if f.read(2) != b"MZ":
            os.remove(parcial)
            raise ErroAtualizacao("O arquivo baixado não é um programa válido.")
    os.replace(parcial, destino)
    return destino


def aplicar_e_reiniciar(novo_exe: str):
    """Agenda a troca do .exe para depois que o programa fechar. Quem chama deve fechar a janela."""
    if not rodando_como_exe():
        raise ErroAtualizacao("A troca automática só funciona no programa instalado (.exe).")
    atual = sys.executable
    backup = atual + ".anterior"
    script = os.path.join(tempfile.gettempdir(), "atualizar_sistema_fj.bat")
    # Tenta por até ~60 s: o .exe só pode ser trocado depois que o programa fechar.
    conteudo = f"""@echo off
chcp 65001 >nul
set /a tentativas=0
:trocar
set /a tentativas+=1
if %tentativas% gtr 60 goto falhou
timeout /t 1 /nobreak >nul
move /y "{atual}" "{backup}" >nul 2>&1 || goto trocar
move /y "{novo_exe}" "{atual}" >nul 2>&1 || (move /y "{backup}" "{atual}" >nul 2>&1 & goto falhou)
start "" /d "{os.path.dirname(atual)}" "{atual}"
del "%~f0"
exit /b 0
:falhou
start "" /d "{os.path.dirname(atual)}" "{atual}"
del "%~f0"
"""
    with open(script, "w", encoding="utf-8") as f:
        f.write(conteudo)

    # Ambiente limpo: sem isso o .exe novo poderia reaproveitar a pasta temporária do antigo.
    env = {k: v for k, v in os.environ.items() if not (k.startswith("_MEI") or k.startswith("_PYI"))}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    sem_janela = 0x08000000 | 0x00000008  # CREATE_NO_WINDOW | DETACHED_PROCESS
    subprocess.Popen(["cmd", "/c", script], env=env, creationflags=sem_janela, close_fds=True)
