"""Tema visual, cores e helpers compartilhados."""
import os
import unicodedata

def _carregar_tema_salvo() -> str:
    from core.empresas import caminho_sistema  # o tema é do computador, não da empresa
    try:
        if os.path.exists(caminho_sistema("tema_config.txt")):
            with open(caminho_sistema("tema_config.txt"), "r", encoding="utf-8") as f:
                modo = f.read().strip()
                if modo in ("Light", "Dark"):
                    return modo
    except Exception:
        pass
    return "Light"

def _normalizar_texto_busca(texto: str) -> str:
    if not texto:
        return ""
    nfkd = unicodedata.normalize("NFKD", str(texto))
    sem_acento = "".join(c for c in nfkd if not unicodedata.combining(c))
    return sem_acento.lower().strip()


# Paletas ergonômicas: (Modo Dia, Modo Noite)
COR_FUNDO = ("#eef2f6", "#18181b")
COR_CARD = ("#ffffff", "#242429")
COR_CARD_INTERNO = ("#f8fafc", "#1e1e23")
COR_INPUT = ("#ffffff", "#1c1c21")
COR_BORDA = ("#cbd5e1", "#36363e")

COR_PRIMARIA = ("#2563eb", "#3b82f6")
COR_PRIMARIA_HOVER = ("#1d4ed8", "#2563eb")
COR_SUCESSO = ("#15803d", "#16a34a")
COR_SUCESSO_HOVER = ("#166534", "#15803d")

COR_SECUNDARIA = ("#e2e8f0", "#32323a")
COR_SECUNDARIA_HOVER = ("#cbd5e1", "#3f3f48")
COR_TEXTO_SECUNDARIA = ("#1e293b", "#f4f4f5")

COR_TEXTO_PRINCIPAL = ("#1e293b", "#e4e4e7")
COR_TEXTO_SUAVE = ("#475569", "#a1a1aa")
COR_DESTAQUE = ("#0369a1", "#60a5fa")
COR_VERDE_TEXTO = ("#15803d", "#4ade80")
COR_ALERTA_TEXTO = ("#b45309", "#fbbf24")
COR_ERRO_TEXTO = ("#b91c1c", "#f87171")

COR_ABA_ATIVA = ("#dbeafe", "#2563eb")
COR_ABA_ATIVA_HOVER = ("#bfdbfe", "#1d4ed8")
COR_ABA_TEXTO = ("#0f172a", "#f8fafc")

FONTE_PADRAO = "Segoe UI"

DOCS_SST_ORDEM = ["ASO", "Ficha de Registro", "Certificado", "Certificado - Balancim"]
CAMPOS_COMPARTILHADOS_SST = {
    "nome", "cpf", "rg", "nascimento",
    "nacionalidade", "estado_civil", "cor", "mae", "pai",
    "endereco", "cidade", "estado",
    "funcao", "sal_servente", "sal_pintor", "sal_encarregado"
}

# Menu lateral (escuro nos dois modos)
COR_MENU = ("#0f172a", "#111114")
COR_MENU_HOVER = ("#1e293b", "#1f1f25")
COR_MENU_TEXTO = ("#cbd5e1", "#a1a1aa")
COR_MENU_TEXTO_ATIVO = ("#ffffff", "#ffffff")
