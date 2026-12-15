"""Cria a ficha de EPI de um funcionário novo a partir de uma ficha já existente.

A ficha base é copiada e só três dados mudam: nome, data de admissão e função.
Os campos {{MES}} e {{DATA}} continuam no documento, então a ficha nova entra
normalmente na geração mensal da aba "Fichas de EPI".
"""
import copy
import os
import re
import unicodedata

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .modelos_vigencia import caminho_antigo, PASTA_FICHAS_EPI_ANTIGAS

FUNCOES_PADRAO = ["SERVENTE DE OBRAS", "PINTOR DE OBRAS", "ENCARREGADO DE OBRAS"]

# Ficha usada como base (fica em modelos/ e não aparece na lista de funcionários,
# porque o nome contém "modelo").
NOME_MODELO_BASE = "modelo_ficha_epi_base.docx"

# Medidas da linha "Admissao / Função" (em twips: 1 cm = 567 twips)
_LARGURA_UTIL_CELULA = 11884 - 2 * 108   # largura da célula menos margens internas
_POSICAO_FUNCAO = 7200                   # onde começa "Função:" (12,7 cm)
_FOLGA = 300


def _sem_acento(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn").lower()


def _largura_aproximada_twips(texto: str, pt: float, serifa: bool) -> float:
    """Largura aproximada de texto em negrito MAIÚSCULO (Times/Arial)."""
    # média de largura por caractere em negrito maiúsculo, em "em"
    media = 0.70 if serifa else 0.72
    espacos = texto.count(" ")
    return ((len(texto) - espacos) * media + espacos * 0.27) * pt * 20


def nome_arquivo_ficha(nome: str) -> str:
    nome_limpo = re.sub(r'[\\/:*?"<>|]', "", nome).strip().upper()
    nome_limpo = re.sub(r"\s+", " ", nome_limpo)
    return f"FICHA EPI {nome_limpo} -.docx"


def _paragrafos(doc):
    for p in doc.paragraphs:
        yield p
    for tabela in doc.tables:
        for linha in tabela.rows:
            vistos = set()
            for celula in linha.cells:
                if id(celula._tc) in vistos:
                    continue
                vistos.add(id(celula._tc))
                for p in celula.paragraphs:
                    yield p


def _indice_run_com(runs, trecho):
    """Índice do run em que o texto acumulado passa a conter `trecho`."""
    acumulado = ""
    alvo = _sem_acento(trecho)
    for i, r in enumerate(runs):
        acumulado += r.text
        if alvo in _sem_acento(acumulado):
            return i
    return None


def _clonar_run(run_modelo, texto=None, tab=False):
    novo = copy.deepcopy(run_modelo._r)
    for filho in list(novo):
        if filho.tag != qn("w:rPr"):
            novo.remove(filho)
    if tab:
        novo.append(OxmlElement("w:tab"))
    if texto is not None:
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = texto
        novo.append(t)
    return novo


def _remover_runs(runs):
    for r in runs:
        r._r.getparent().remove(r._r)


def _definir_tabulacao(paragrafo, posicao):
    pPr = paragrafo._p.get_or_add_pPr()
    antigo = pPr.find(qn("w:tabs"))
    if antigo is not None:
        pPr.remove(antigo)
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "left")
    tab.set(qn("w:pos"), str(int(posicao)))
    tabs.append(tab)
    # Pela ordem do Word, w:tabs vem antes destes elementos
    ref = None
    for tag in ("w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct", "w:topLinePunct",
                "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing",
                "w:ind", "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:rPr"):
        ref = pPr.find(qn(tag))
        if ref is not None:
            break
    if ref is not None:
        ref.addprevious(tabs)
    else:
        pPr.append(tabs)


def _trocar_nome(doc, nome):
    for p in _paragrafos(doc):
        if "nome do funcionario:" not in _sem_acento(p.text):
            continue
        runs = p.runs
        i = _indice_run_com(runs, "funcionário:")
        if i is None:
            continue
        modelo = runs[-1]
        j = i + 1
        while j < len(runs) and runs[j].text.strip() == "":
            j += 1
        if j == i + 1:  # sem espaço depois do rótulo
            p._p.append(_clonar_run(runs[i], " "))
        novo = _clonar_run(modelo, nome)
        _remover_runs(runs[j:])
        p._p.append(novo)
        return True
    return False


def _trocar_admissao_funcao(doc, admissao, funcao):
    for p in _paragrafos(doc):
        txt = _sem_acento(p.text)
        if "admissao" not in txt or "funcao" not in txt:
            continue
        runs = p.runs
        i_adm = _indice_run_com(runs, "Admissao:")
        i_fun = _indice_run_com(runs, "Função:")
        if i_adm is None or i_fun is None or i_fun <= i_adm:
            continue
        # Formatação: data = primeiro run depois de "Admissao:", função = último run
        run_data = runs[i_adm + 1] if i_adm + 1 < i_fun else runs[i_adm]
        run_rotulo_funcao = runs[i_fun]
        run_funcao = runs[-1] if len(runs) - 1 > i_fun else runs[i_fun]

        novo_data = _clonar_run(run_data, admissao)
        novo_tab = _clonar_run(run_data, tab=True)
        novo_rotulo = _clonar_run(run_rotulo_funcao, "Função: ")
        novo_funcao = _clonar_run(run_funcao, funcao)

        # "Admissao: " pode estar junto da data em alguns modelos: deixa só o rótulo
        r_adm = runs[i_adm]
        if r_adm.text.strip().lower().rstrip(":") not in ("admissao", "admissão"):
            r_adm.text = "Admissao: "

        _remover_runs(runs[i_adm + 1:])
        for el in (novo_data, novo_tab, novo_rotulo, novo_funcao):
            p._p.append(el)

        # Posição de "Função:" fixa, recuando só se o texto não couber na linha
        largura = (_largura_aproximada_twips("Função: ", 10, serifa=False)
                   + _largura_aproximada_twips(funcao, 12, serifa=True))
        posicao = min(_POSICAO_FUNCAO, _LARGURA_UTIL_CELULA - largura - _FOLGA)
        _definir_tabulacao(p, max(posicao, 3000))
        return True
    return False


def _definir_texto_mantendo_formato(paragrafo, texto):
    runs = paragrafo.runs
    if not runs:
        paragrafo.add_run(texto)
        return
    runs[0].text = texto
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def _preencher_layout_novo(doc, nome, admissao, funcao):
    """Ficha no visual novo (tabela de identificação com rótulos COLABORADOR / FUNÇÃO / ADMISSÃO).
    Troca o valor ao lado de cada rótulo e o nome embaixo da linha de assinatura."""
    rotulos = {"colaborador": nome, "funcao": funcao, "admissao": admissao}
    nome_antigo = None
    achados = set()
    for tabela in doc.tables:
        for linha in tabela.rows:
            celulas = []
            for c in linha.cells:
                if not celulas or c._tc is not celulas[-1]._tc:
                    celulas.append(c)
            for i, c in enumerate(celulas[:-1]):
                chave = _sem_acento(c.text.strip())
                if chave in rotulos and chave not in achados:
                    alvo = celulas[i + 1]
                    if chave == "colaborador":
                        nome_antigo = alvo.text.strip()
                    _definir_texto_mantendo_formato(alvo.paragraphs[0], rotulos[chave])
                    achados.add(chave)
    if achados != set(rotulos):
        return False
    if nome_antigo:
        for p in doc.paragraphs:
            if p.text.strip() == nome_antigo:
                _definir_texto_mantendo_formato(p, nome)
    return True


def criar_ficha_epi_nova(nome, admissao, funcao, caminho_modelo, pasta_destino="modelos", sobrescrever=False):
    """Gera "FICHA EPI <NOME> -.docx" em `pasta_destino` e devolve o caminho."""
    nome = re.sub(r"\s+", " ", (nome or "").strip()).upper()
    funcao = re.sub(r"\s+", " ", (funcao or "").strip()).upper()
    admissao = (admissao or "").strip()
    if not nome:
        raise ValueError("Informe o nome do funcionário.")
    if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", admissao):
        raise ValueError("Data de admissão inválida (use dd/mm/aaaa).")
    if not funcao:
        raise ValueError("Informe a função.")
    if not os.path.exists(caminho_modelo):
        raise FileNotFoundError(f"Ficha base não encontrada: {caminho_modelo}")

    destino = os.path.join(pasta_destino, nome_arquivo_ficha(nome))
    if os.path.exists(destino) and not sobrescrever:
        raise FileExistsError(destino)

    doc = Document(caminho_modelo)
    if not _preencher_layout_novo(doc, nome, admissao, funcao):
        # ficha no layout antigo
        if not _trocar_nome(doc, nome):
            raise ValueError("Não achei o campo 'Nome do funcionário' na ficha base.")
        if not _trocar_admissao_funcao(doc, admissao, funcao):
            raise ValueError("Não achei a linha 'Admissao / Função' na ficha base.")

    os.makedirs(pasta_destino, exist_ok=True)
    doc.save(destino)

    # Até a data dos modelos novos o programa usa a ficha antiga: cria também a versão antiga
    # (na subpasta de fichas antigas), para o funcionário novo já sair nos dois modelos.
    base_antiga = caminho_antigo(caminho_modelo)
    if os.path.exists(base_antiga) and os.path.abspath(base_antiga) != os.path.abspath(caminho_modelo):
        pasta_antiga = os.path.join(pasta_destino, PASTA_FICHAS_EPI_ANTIGAS)
        try:
            criar_ficha_epi_nova(nome, admissao, funcao, base_antiga, pasta_antiga, sobrescrever=True)
        except Exception:
            pass  # sem a versão antiga o programa usa a nova, que já foi criada
    return destino
