"""Listas salvas de funcionários por empresa/obra + nomes padronizados de arquivos.

As listas ficam em `listas_empresas.json`, ao lado do programa, no formato:
    {"NOME DA EMPRESA": {"funcionarios": [{"nome": ..., "cargo": ..., ...}],
                         "atualizado_em": "13/12/2026 18:30"}}

Guardamos uma cópia dos dados de cada funcionário para a lista funcionar mesmo
sem planilha importada; quando há planilha (ou holerites) carregada, os dados
de lá têm prioridade (faltas do mês, cargo atualizado etc.).
"""
import json
import os
import re
import unicodedata
from datetime import datetime

ARQUIVO_LISTAS = "listas_empresas.json"

MESES_PT = {1: "JANEIRO", 2: "FEVEREIRO", 3: "MARÇO", 4: "ABRIL", 5: "MAIO", 6: "JUNHO",
            7: "JULHO", 8: "AGOSTO", 9: "SETEMBRO", 10: "OUTUBRO", 11: "NOVEMBRO", 12: "DEZEMBRO"}

# Campos que valem a pena guardar (faltas mudam todo mês, então ficam de fora).
_CAMPOS_FIXOS = ("nome", "empresa", "cargo", "cpf", "cbo", "alocacao", "admissao")


def normalizar_nome(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", str(texto or ""))
    sem_acento = "".join(c for c in nfkd if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", sem_acento).strip().upper()


def nome_arquivo(tipo: str, empresa: str, mes: int, extensao: str) -> str:
    """Ex.: nome_arquivo("Folha de Ponto", "Construtora X", 12, ".docx")
    -> "Folha de Ponto - CONSTRUTORA X - DEZEMBRO.docx"."""
    partes = [tipo]
    empresa_limpa = re.sub(r'[\\/*?:"<>|]', " ", str(empresa or "")).strip()
    empresa_limpa = re.sub(r"\s+", " ", empresa_limpa).upper()[:80].rstrip(" .")
    if empresa_limpa:
        partes.append(empresa_limpa)
    partes.append(MESES_PT.get(int(mes), f"{int(mes):02d}"))
    return " - ".join(partes) + extensao


def caminho_sem_sobrescrever(caminho: str) -> str:
    """Se o arquivo já existe e está aberto no Word, salvar falharia; usa (2), (3)..."""
    if not os.path.exists(caminho):
        return caminho
    try:
        with open(caminho, "a+b"):
            return caminho  # existe mas não está travado: pode sobrescrever
    except OSError:
        base, ext = os.path.splitext(caminho)
        n = 2
        while os.path.exists(f"{base} ({n}){ext}"):
            n += 1
        return f"{base} ({n}){ext}"


class GerenciadorListas:
    def __init__(self, caminho: str = ARQUIVO_LISTAS):
        self.caminho = caminho
        self.listas = self._ler()

    def _ler(self) -> dict:
        try:
            if os.path.exists(self.caminho):
                with open(self.caminho, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                if isinstance(dados, dict):
                    return dados
        except Exception:
            pass
        return {}

    def _gravar(self):
        temp = self.caminho + ".tmp"
        with open(temp, "w", encoding="utf-8") as f:
            json.dump(self.listas, f, ensure_ascii=False, indent=2)
        os.replace(temp, self.caminho)

    def nomes(self) -> list:
        return sorted(self.listas.keys(), key=normalizar_nome)

    def quantidade(self, nome_lista: str) -> int:
        return len(self.listas.get(nome_lista, {}).get("funcionarios", []))

    def salvar(self, nome_lista: str, funcionarios: list):
        nome_lista = re.sub(r"\s+", " ", nome_lista).strip()
        if not nome_lista:
            raise ValueError("Informe o nome da empresa/lista.")
        # Se já existe com outra grafia (acento/maiúscula), substitui a mesma lista.
        for existente in list(self.listas):
            if normalizar_nome(existente) == normalizar_nome(nome_lista) and existente != nome_lista:
                del self.listas[existente]
        self.listas[nome_lista] = {
            "funcionarios": [{c: str(f.get(c, "") or "") for c in _CAMPOS_FIXOS} for f in funcionarios],
            "atualizado_em": datetime.now().strftime("%d/%m/%Y %H:%M"),
        }
        self._gravar()
        return nome_lista

    def excluir(self, nome_lista: str):
        if nome_lista in self.listas:
            del self.listas[nome_lista]
            self._gravar()

    def montar_funcionarios(self, nome_lista: str, funcionarios_importados: list):
        """Devolve (funcionarios, nomes_so_na_lista).

        Usa os dados importados quando o nome bate; senão usa a cópia salva.
        """
        importados = {normalizar_nome(f.get("nome", "")): f for f in (funcionarios_importados or [])}
        resultado, sem_dados_atuais = [], []
        for salvo in self.listas.get(nome_lista, {}).get("funcionarios", []):
            atual = importados.get(normalizar_nome(salvo.get("nome", "")))
            if atual is not None:
                resultado.append(atual)
            else:
                copia = dict(salvo)
                copia.setdefault("faltas_totais", 0)
                copia.setdefault("faltas_seg_sex", True)
                resultado.append(copia)
                if funcionarios_importados:
                    sem_dados_atuais.append(salvo.get("nome", ""))
        return resultado, sem_dados_atuais


def paginas_dos_holerites(registros_holerites: list, funcionarios: list):
    """Acha as páginas do PDF de holerites de cada funcionário da lista.

    Compara o nome sem acento/maiúsculas; se o holerite cortou o nome
    (ex.: "JOAO DA SILVA SAN"), aceita quando um nome começa com o outro.
    Devolve (paginas_em_ordem, nomes_sem_holerite).
    """
    por_nome = {}
    for r in registros_holerites or []:
        por_nome.setdefault(normalizar_nome(r.get("Nome", "")), []).append(int(r.get("Página", 0)))

    paginas, faltando = [], []
    for f in funcionarios:
        alvo = normalizar_nome(f.get("nome", ""))
        achadas = por_nome.get(alvo)
        if not achadas and len(alvo) >= 8:
            for nome_hol, pags in por_nome.items():
                if len(nome_hol) >= 8 and (nome_hol.startswith(alvo) or alvo.startswith(nome_hol)):
                    achadas = pags
                    break
        if achadas:
            paginas += [p for p in achadas if p not in paginas]
        else:
            faltando.append(f.get("nome", ""))
    return paginas, faltando
