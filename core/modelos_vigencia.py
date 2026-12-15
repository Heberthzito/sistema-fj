"""Escolhe qual versão de um modelo usar conforme a data.

Os modelos novos (visual FJ) valem para documentos com data a partir de DATA_INICIO_MODELOS_NOVOS
(a data é a do DOCUMENTO: mês da folha/VR-VT, data da relação, data do documento/admissão no SST,
data de entrega da ficha de EPI). Documento com data anterior usa o modelo antigo.
Para datas anteriores o programa usa a versão antiga guardada ao lado:
  modelos/modelo_vrvt.docx            -> modelos/modelo_vrvt - modelo antigo.docx
  modelos/Relação de funcionarios FJSP.docx -> modelos/Relação de funcionarios FJSP - modelo antigo.docx
  modelos/FICHA EPI FULANO -.docx     -> modelos/fichas_epi - modelo antigo/FICHA EPI FULANO -.docx
Se a versão antiga não existir, usa o modelo normal.

Para mudar a data, altere DATA_INICIO_MODELOS_NOVOS abaixo.
"""
import os
import re
from datetime import date, datetime

DATA_INICIO_MODELOS_NOVOS = date(2027, 1, 1)
PASTA_FICHAS_EPI_ANTIGAS = "fichas_epi - modelo antigo"


def _para_data(referencia):
    """Aceita date, datetime, "dd/mm/aaaa", (ano, mes) ou None (= hoje)."""
    if referencia is None or referencia == "":
        return date.today()
    if isinstance(referencia, datetime):
        return referencia.date()
    if isinstance(referencia, date):
        return referencia
    if isinstance(referencia, (tuple, list)) and len(referencia) >= 2:
        return date(int(referencia[0]), int(referencia[1]), 1)
    texto = str(referencia).strip()
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", texto)
    if m:
        d, mth, a = (int(x) for x in m.groups())
        if a < 100:
            a += 2000
        try:
            return date(a, mth, d)
        except ValueError:
            pass
    m = re.search(r"(20\d{2})", texto)  # ex.: "Janeiro de 2027"
    if m:
        return date(int(m.group(1)), _mes_num(texto.lower()), 1)
    return date.today()


def _mes_num(texto):
    nomes = {"janeiro": 1, "fevereiro": 2, "marco": 3, "março": 3, "abril": 4, "maio": 5, "junho": 6, "julho": 7,
             "agosto": 8, "setembro": 9, "outubro": 10, "novembro": 11, "dezembro": 12}
    for n, v in nomes.items():
        if n in texto:
            return v
    return 1


def usar_modelos_novos(referencia=None) -> bool:
    """referencia = data do documento (data de admissão/entrega/mês de referência).
    Sem data, usa a data de hoje."""
    return _para_data(referencia) >= DATA_INICIO_MODELOS_NOVOS


def caminho_antigo(caminho: str) -> str:
    pasta, nome = os.path.split(caminho)
    base, ext = os.path.splitext(nome)
    if nome.upper().startswith("FICHA EPI") or nome == "modelo_ficha_epi_base.docx":
        return os.path.join(pasta, PASTA_FICHAS_EPI_ANTIGAS, nome)
    return os.path.join(pasta, f"{base} - modelo antigo{ext}")


def modelo_vigente(caminho: str, hoje=None) -> str:
    """Devolve o caminho do modelo que vale para a data do documento (`hoje`: data do documento;
    se não for informada, usa a data de hoje)."""
    if not caminho or usar_modelos_novos(hoje):
        return caminho
    antigo = caminho_antigo(caminho)
    return antigo if os.path.exists(antigo) else caminho
