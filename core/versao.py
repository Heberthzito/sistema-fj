"""Versão do sistema e de onde vêm as atualizações.

Para publicar uma versão nova: aumente VERSAO e envie para o GitHub (branch main).
O GitHub gera o .exe e publica sozinho (.github/workflows/publicar.yml).
"""

VERSAO = "1.0.0"

# Repositório do GitHub onde ficam as versões publicadas ("usuario/repositorio").
REPO_GITHUB = "Heberthzito/sistema-fj"

# Só para repositório privado: chave de leitura (fine-grained, "Contents: Read-only").
TOKEN_LEITURA = ""
