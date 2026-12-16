"""Personalização do menu lateral: ordem, itens ocultos e selos ("beta" / "novo").

Fica salvo em menu_config.json, na pasta do sistema (cada computador tem o seu).

- O selo "beta" fica até você tirar.
- O selo "novo" some sozinho depois de DIAS_SELO_NOVO dias.
- Uma seção que chegar numa atualização e ainda não existia no seu menu
  entra com o selo "novo" automaticamente.
"""
import json
import os
from datetime import date, datetime

from .empresas import caminho_sistema

ARQUIVO = caminho_sistema("menu_config.json")  # o menu é do computador, não da empresa
DIAS_SELO_NOVO = 3
SELOS = ("", "beta", "novo")

# Seções que não podem ser ocultadas (senão o menu poderia ficar vazio).
FIXAS = {"inicio"}

# Selos de fábrica, usados na primeira vez e em "Restaurar padrão".
SELOS_PADRAO = {"pgr_beta": "beta", "pcmso_beta": "beta", "holerites": "novo"}


def _hoje() -> date:
    return date.today()


def _ler_data(texto):
    try:
        return datetime.strptime(texto, "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return None


def padrao(chaves, hoje=None) -> dict:
    hoje = hoje or _hoje()
    selos = {}
    for chave, tipo in SELOS_PADRAO.items():
        if chave in chaves:
            selos[chave] = {"tipo": tipo, "desde": hoje.isoformat()}
    return {"ordem": list(chaves), "ocultos": [], "selos": selos, "conhecidas": list(chaves)}


def normalizar(cfg: dict, chaves, hoje=None) -> tuple:
    """Ajusta a configuração às seções que existem hoje.

    Retorna (cfg, mudou): mudou=True quando vale a pena salvar de novo
    (selo "novo" vencido, seção nova que chegou numa atualização etc.).
    """
    hoje = hoje or _hoje()
    chaves = list(chaves)
    mudou = False

    ordem = [c for c in cfg.get("ordem", []) if c in chaves]
    ordem = list(dict.fromkeys(ordem))
    conhecidas = set(cfg.get("conhecidas", ordem))
    selos = {c: dict(s) for c, s in (cfg.get("selos") or {}).items()
             if c in chaves and isinstance(s, dict) and s.get("tipo") in ("beta", "novo")}

    # Seções que não estavam no menu salvo: entram na posição de fábrica.
    for i, chave in enumerate(chaves):
        if chave in ordem:
            continue
        anterior = next((c for c in reversed(chaves[:i]) if c in ordem), None)
        ordem.insert(ordem.index(anterior) + 1 if anterior else 0, chave)
        mudou = True
        if chave not in conhecidas:
            selos[chave] = {"tipo": "novo", "desde": hoje.isoformat()}

    # Selo "novo" vence sozinho.
    for chave in list(selos):
        s = selos[chave]
        if s["tipo"] != "novo":
            continue
        desde = _ler_data(s.get("desde"))
        if desde is None:
            s["desde"] = hoje.isoformat()
            mudou = True
        elif (hoje - desde).days >= DIAS_SELO_NOVO:
            del selos[chave]
            mudou = True

    ocultos = [c for c in dict.fromkeys(cfg.get("ocultos", [])) if c in chaves and c not in FIXAS]
    if set(conhecidas) != set(chaves):
        mudou = True
    novo = {"ordem": ordem, "ocultos": ocultos, "selos": selos, "conhecidas": chaves}
    if novo["ordem"] != cfg.get("ordem") or novo["ocultos"] != cfg.get("ocultos"):
        mudou = True
    return novo, mudou


def dias_restantes_novo(selo: dict, hoje=None) -> int:
    hoje = hoje or _hoje()
    desde = _ler_data(selo.get("desde")) or hoje
    return max(0, DIAS_SELO_NOVO - (hoje - desde).days)


def carregar(chaves, caminho=ARQUIVO, hoje=None) -> dict:
    cfg = None
    try:
        if os.path.exists(caminho):
            with open(caminho, "r", encoding="utf-8") as f:
                cfg = json.load(f)
    except (OSError, ValueError):
        cfg = None
    if not isinstance(cfg, dict):
        cfg = padrao(chaves, hoje)
        salvar(cfg, caminho)
        return cfg
    cfg, mudou = normalizar(cfg, chaves, hoje)
    if mudou:
        salvar(cfg, caminho)
    return cfg


def salvar(cfg: dict, caminho=ARQUIVO):
    try:
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except OSError:
        pass
