"""Gera o PGR / PCMSO no visual do sistema a partir dos dados guardados.

O texto técnico é copiado como está no documento importado; muda só a forma
(capa, cabeçalho, tabelas, cores por nível de risco, ficha por função).

Capas:
    A  Institucional  - faixa azul no topo, título grande, quadro de dados embaixo
    B  Faixa lateral  - barra azul vertical com a sigla, dados à direita
    C  Com foto       - foto da obra em duotone azul + faixa com o título
"""
import os
import re
import shutil
import subprocess
from datetime import date, datetime
from io import BytesIO

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor, Emu

from core import empresas
from core.programas_sst import (NOMES_COMPLETOS, NORMAS, data_br, data_extenso, normalizar,
                                versao_atual)

AZUL = "1E3A5F"
AZUL_CLARO = "E8EEF5"
AZUL_MEDIO = "3B5B82"
CINZA_TEXTO = "333D4A"
CINZA_SUAVE = "55606E"
BRANCO = "FFFFFF"
FONTE = "Calibri"

CORES_NIVEL = {
    "trivial": "E5E7EB", "baixo": "D1FAE5", "moderado": "FEF3C7", "alto": "FED7AA", "muito alto": "FECACA",
    "irrelevante": "D1FAE5", "de atencao": "FEF3C7", "atencao": "FEF3C7", "critica": "FED7AA",
    "nao toleravel": "FECACA",
}
# Cores do mapa de riscos (NR-05): físico verde, químico vermelho, biológico marrom,
# ergonômico amarelo, acidentes azul.
CORES_TIPO = {"fisico": "15803D", "quimico": "B91C1C", "biologico": "7C4A1E", "ergonomico": "B45309",
              "acidentes": "1D4ED8", "acidente": "1D4ED8"}

CAPAS = {"A": "Institucional", "B": "Faixa lateral", "C": "Com foto"}


# =============================================================================
# Helpers de baixo nível
# =============================================================================
def _rgb(hexa):
    return RGBColor.from_string(hexa)


def _sombrear(cell, cor):
    tcPr = cell._tc.get_or_add_tcPr()
    for s in tcPr.findall(qn("w:shd")):
        tcPr.remove(s)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), cor)
    tcPr.append(shd)


def _margens_celula(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for nome, v in (("top", top), ("bottom", bottom), ("start", left), ("end", right), ("left", left),
                    ("right", right)):
        el = OxmlElement(f"w:{nome}")
        el.set(qn("w:w"), str(v))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def _bordas_tabela(tabela, cor="C9D3DF", tamanho=4, internas=True):
    tblPr = tabela._tbl.tblPr
    for b in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(b)
    borders = OxmlElement("w:tblBorders")
    nomes = ["top", "left", "bottom", "right"] + (["insideH", "insideV"] if internas else [])
    for nome in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        el = OxmlElement(f"w:{nome}")
        if nome in nomes and tamanho:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(tamanho))
            el.set(qn("w:color"), cor)
        else:
            el.set(qn("w:val"), "nil")
        borders.append(el)
    tblPr.append(borders)


def _sem_bordas(tabela):
    _bordas_tabela(tabela, tamanho=0)


def _largura_tabela(tabela, larguras_cm):
    tabela.autofit = False
    tblPr = tabela._tbl.tblPr
    for el in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(el)
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    for w in tblPr.findall(qn("w:tblW")):
        tblPr.remove(w)
    tw = OxmlElement("w:tblW")
    tw.set(qn("w:w"), str(int(sum(larguras_cm) * 567)))
    tw.set(qn("w:type"), "dxa")
    tblPr.append(tw)
    grid = tabela._tbl.tblGrid
    for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
        if i < len(larguras_cm):
            gc.set(qn("w:w"), str(int(larguras_cm[i] * 567)))
    for row in tabela.rows:
        for i, cell in enumerate(row.cells):
            if i < len(larguras_cm):
                cell.width = Cm(larguras_cm[i])


def _repetir_cabecalho(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def _nao_quebrar_linha(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def _altura_linha(row, cm, exata=True):
    trPr = row._tr.get_or_add_trPr()
    h = OxmlElement("w:trHeight")
    h.set(qn("w:val"), str(int(cm * 567)))
    h.set(qn("w:hRule"), "exact" if exata else "atLeast")
    trPr.append(h)


def _manter_com_proximo(par):
    pPr = par._p.get_or_add_pPr()
    el = OxmlElement("w:keepNext")
    pPr.append(el)


def _borda_inferior(par, cor=AZUL, tamanho=8, espaco=4):
    pPr = par._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), str(tamanho))
    b.set(qn("w:space"), str(espaco))
    b.set(qn("w:color"), cor)
    pbdr.append(b)
    pPr.append(pbdr)


def _campo(par, instrucao, texto_padrao="", tamanho=None, cor=None, negrito=False):
    def run_xml(el):
        r = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        if tamanho:
            sz = OxmlElement("w:sz")
            sz.set(qn("w:val"), str(int(tamanho * 2)))
            rpr.append(sz)
        if cor:
            c = OxmlElement("w:color")
            c.set(qn("w:val"), cor)
            rpr.append(c)
        if negrito:
            rpr.append(OxmlElement("w:b"))
        r.append(rpr)
        r.append(el)
        par._p.append(r)

    b = OxmlElement("w:fldChar")
    b.set(qn("w:fldCharType"), "begin")
    b.set(qn("w:dirty"), "true")
    run_xml(b)
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instrucao} "
    run_xml(it)
    s = OxmlElement("w:fldChar")
    s.set(qn("w:fldCharType"), "separate")
    run_xml(s)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = texto_padrao
    run_xml(t)
    e = OxmlElement("w:fldChar")
    e.set(qn("w:fldCharType"), "end")
    run_xml(e)


def _run(par, texto, tamanho=None, cor=None, negrito=False, italico=False, versalete=False, espacamento=None):
    r = par.add_run(texto)
    f = r.font
    f.name = FONTE
    r._element.get_or_add_rPr()
    if tamanho:
        f.size = Pt(tamanho)
    if cor:
        f.color.rgb = _rgb(cor)
    f.bold = negrito
    f.italic = italico
    if versalete:
        f.small_caps = True
    if espacamento is not None:
        rpr = r._element.get_or_add_rPr()
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(int(espacamento * 20)))
        rpr.append(sp)
    return r


def _par(container, texto="", tamanho=10.5, cor=CINZA_TEXTO, negrito=False, alinhamento=None, antes=0, depois=6,
         italico=False, entrelinhas=None):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(antes)
    pf.space_after = Pt(depois)
    if entrelinhas:
        pf.line_spacing = entrelinhas
    if alinhamento:
        p.alignment = alinhamento
    if texto:
        _run(p, texto, tamanho, cor, negrito, italico)
    return p


def _cel_texto(cell, texto, tamanho=9.5, cor=CINZA_TEXTO, negrito=False, alinhamento=None, italico=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    if alinhamento:
        p.alignment = alinhamento
    linhas = str(texto or "").split("\n")
    for i, linha in enumerate(linhas):
        if i:
            p = cell.add_paragraph()
            p.paragraph_format.space_after = Pt(0)
            if alinhamento:
                p.alignment = alinhamento
        _run(p, linha, tamanho, cor, negrito, italico)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    return p


def _cor_nivel(texto):
    n = normalizar(texto)
    n = re.sub(r"^\d+\s*-\s*", "", n)
    return CORES_NIVEL.get(n)


def _largura_util(doc):
    s = doc.sections[-1]
    return (s.page_width - s.left_margin - s.right_margin) / 360000.0


# =============================================================================
# Estilos do documento
# =============================================================================
def _configurar_estilos(doc):
    st = doc.styles
    normal = st["Normal"]
    normal.font.name = FONTE
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = _rgb(CINZA_TEXTO)
    rpr = normal.element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.append(fonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(a), FONTE)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.12
    for nome, tam, antes, depois in (("Heading 1", 15, 18, 8), ("Heading 2", 12, 12, 4), ("Heading 3", 11, 8, 2)):
        h = st[nome]
        h.font.name = FONTE
        h.font.size = Pt(tam)
        h.font.bold = True
        h.font.italic = False
        h.font.color.rgb = _rgb(AZUL if nome != "Heading 3" else AZUL_MEDIO)
        hr = h.element.get_or_add_rPr()
        f = hr.find(qn("w:rFonts"))
        if f is None:
            f = OxmlElement("w:rFonts")
            hr.append(f)
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            f.set(qn(a), FONTE)
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            if f.get(qn(a)) is not None:
                del f.attrib[qn(a)]
        h.paragraph_format.space_before = Pt(antes)
        h.paragraph_format.space_after = Pt(depois)
        h.paragraph_format.keep_with_next = True
    for nome in ("TOC 1", "TOC 2"):
        try:
            t = st[nome]
        except KeyError:
            from docx.enum.style import WD_STYLE_TYPE
            t = st.add_style(nome, WD_STYLE_TYPE.PARAGRAPH)
        t.font.name = FONTE
        t.font.size = Pt(10.5 if nome == "TOC 1" else 10)
        t.font.color.rgb = _rgb(CINZA_TEXTO)
        t.paragraph_format.space_after = Pt(3)
    # Pede ao Word para atualizar sumário e nº de páginas ao abrir.
    settings = doc.settings.element
    upd = OxmlElement("w:updateFields")
    upd.set(qn("w:val"), "true")
    settings.append(upd)


def _titulo(doc, texto, nivel=1, numero=None):
    rotulo = f"{numero}. {texto}" if numero else texto
    p = doc.add_heading(level=nivel)
    _run(p, rotulo.upper() if nivel == 1 else rotulo, None, AZUL if nivel == 1 else AZUL_MEDIO, True)
    if nivel == 1:
        _borda_inferior(p, AZUL_CLARO, 12, 4)
    return p


# =============================================================================
# Cabeçalho e rodapé
# =============================================================================
def _cabecalho_rodape(secao, tipo, versao, empresa):
    secao.header.is_linked_to_previous = False
    secao.footer.is_linked_to_previous = False
    secao.different_first_page_header_footer = False
    cab = secao.header
    for p in cab.paragraphs:
        p.text = ""
    largura = (secao.page_width - secao.left_margin - secao.right_margin) / 360000.0
    t = cab.add_table(rows=1, cols=2, width=Cm(largura))
    _sem_bordas(t)
    _largura_tabela(t, [largura * 0.62, largura * 0.38])
    c0, c1 = t.rows[0].cells
    c0.text = ""
    p = c0.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    _run(p, (empresa.get("razao_social") or empresas.nome_ativa()).upper(), 9, AZUL, True)
    p2 = c0.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    _run(p2, f"{tipo} – {NOMES_COMPLETOS[tipo]}", 8.5, CINZA_SUAVE)
    c1.text = ""
    q = c1.paragraphs[0]
    q.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    q.paragraph_format.space_after = Pt(0)
    _run(q, f"Versão {versao.get('numero', 1):02d}", 8.5, AZUL, True)
    q2 = c1.add_paragraph()
    q2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    q2.paragraph_format.space_after = Pt(0)
    _run(q2, f"Emissão {data_br(versao.get('emissao'))}  ·  Validade {data_br(versao.get('validade'))}", 8.5,
         CINZA_SUAVE)
    linha = cab.add_paragraph()
    linha.paragraph_format.space_after = Pt(0)
    _borda_inferior(linha, AZUL, 6, 1)

    rod = secao.footer
    for p in rod.paragraphs:
        p.text = ""
    p = rod.paragraphs[0]
    _borda_inferior(p, "C9D3DF", 4, 1)
    t2 = rod.add_table(rows=1, cols=2, width=Cm(largura))
    _sem_bordas(t2)
    _largura_tabela(t2, [largura * 0.7, largura * 0.3])
    a, b = t2.rows[0].cells
    end = ", ".join(x for x in [empresa.get("endereco"), empresa.get("bairro"),
                                f"{empresa.get('cidade', '')} – {empresa.get('estado', '')}".strip(" –")] if x)
    _cel_texto(a, f"CNPJ {empresa.get('cnpj', '')}  ·  {end}", 7.5, CINZA_SUAVE)
    b.text = ""
    pb = b.paragraphs[0]
    pb.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _run(pb, "Página ", 8, CINZA_SUAVE)
    _campo(pb, "PAGE", "1", 8, AZUL, True)
    _run(pb, " de ", 8, CINZA_SUAVE)
    _campo(pb, "NUMPAGES", "1", 8, CINZA_SUAVE)


# =============================================================================
# Capas
# =============================================================================
def _linhas_info(tipo, versao, dados):
    emp = dados.get("empresa", {})
    if tipo == "PGR":
        rt = dados.get("responsavel_tecnico", {})
        resp = rt.get("nome", "")
        if rt.get("titulo"):
            resp += f" – {rt['titulo']}"
        if rt.get("registro"):
            resp += f" (Reg. {rt['registro']})"
        rotulo_resp = "Responsável técnico"
    else:
        mc = dados.get("medico_coordenador", {})
        resp = mc.get("nome_assinatura") or mc.get("nome", "")
        resp = resp.title() if resp.isupper() else resp
        if mc.get("crm"):
            resp += f" – CRM {mc['crm']}"
        rotulo_resp = "Médico coordenador"
    end = ", ".join(x for x in [emp.get("endereco"), emp.get("complemento"), emp.get("bairro"),
                                f"{emp.get('cidade', '')} – {emp.get('estado', '')}".strip(" –")] if x)
    return [
        ("Empresa", emp.get("razao_social", "")),
        ("CNPJ", emp.get("cnpj", "")),
        ("Endereço", end),
        ("Emissão", data_br(versao.get("emissao"))),
        ("Validade", data_br(versao.get("validade"))),
        ("Versão", f"{versao.get('numero', 1):02d}"),
        (rotulo_resp, resp),
    ]


def _capa_secao(doc):
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(0)
    s.left_margin = s.right_margin = Cm(0)
    s.header_distance = s.footer_distance = Cm(0)
    return s


def _capa_A(doc, tipo, versao, dados, foto=None):
    emp = dados.get("empresa", {})
    t = doc.add_table(rows=1, cols=1)
    _sem_bordas(t)
    _largura_tabela(t, [21])
    _altura_linha(t.rows[0], 6.2)
    c = t.rows[0].cells[0]
    _sombrear(c, AZUL)
    c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    c.text = ""
    p = c.paragraphs[0]
    p.paragraph_format.left_indent = Cm(2.2)
    p.paragraph_format.space_after = Pt(2)
    _run(p, (emp.get("razao_social") or "").upper(), 20, BRANCO, True, espacamento=1)
    p = c.add_paragraph()
    p.paragraph_format.left_indent = Cm(2.2)
    _run(p, f"CNPJ {emp.get('cnpj', '')}   ·   {emp.get('cidade', '').title()} – {emp.get('estado', '')}", 11,
         "C9D6E8")

    _par(doc, "", depois=0).paragraph_format.space_before = Pt(70)
    p = _par(doc, alinhamento=None, depois=0)
    p.paragraph_format.left_indent = Cm(2.2)
    _run(p, tipo, 78, AZUL, True, espacamento=2)
    p = _par(doc, depois=4)
    p.paragraph_format.left_indent = Cm(2.2)
    _run(p, NOMES_COMPLETOS[tipo], 22, CINZA_TEXTO)
    p = _par(doc, depois=0)
    p.paragraph_format.left_indent = Cm(2.2)
    _run(p, f"Elaborado conforme a {NORMAS[tipo]}", 12, CINZA_SUAVE, italico=True)
    linha = _par(doc, depois=0)
    linha.paragraph_format.left_indent = Cm(2.2)
    linha.paragraph_format.right_indent = Cm(12)
    _borda_inferior(linha, "60A5FA", 24, 6)

    _par(doc, "", depois=0).paragraph_format.space_before = Pt(150)
    info = _linhas_info(tipo, versao, dados)
    t2 = doc.add_table(rows=len(info), cols=2)
    _sem_bordas(t2)
    _largura_tabela(t2, [4.6, 12])
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), str(int(2.2 * 567)))
    ind.set(qn("w:type"), "dxa")
    t2._tbl.tblPr.append(ind)
    for i, (k, v) in enumerate(info):
        a, b = t2.rows[i].cells
        for cel in (a, b):
            _sombrear(cel, AZUL_CLARO)
            _margens_celula(cel, 50, 50, 160, 120)
        _cel_texto(a, k.upper(), 8.5, CINZA_SUAVE, True)
        _cel_texto(b, v, 10.5, AZUL if k in ("Validade", "Empresa") else CINZA_TEXTO, k in ("Validade", "Empresa"))


def _capa_B(doc, tipo, versao, dados, foto=None):
    emp = dados.get("empresa", {})
    ano = (versao.get("emissao") or str(date.today().year))[:4]
    t = doc.add_table(rows=1, cols=2)
    _sem_bordas(t)
    _largura_tabela(t, [7, 14])
    _altura_linha(t.rows[0], 29.6)
    esq, dir_ = t.rows[0].cells
    _sombrear(esq, AZUL)
    esq.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    dir_.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    esq.text = ""
    p = esq.paragraphs[0]
    p.paragraph_format.space_before = Pt(60)
    p.paragraph_format.left_indent = Cm(1.2)
    _run(p, empresas.sigla_ativa(), 30, "93C5FD", True)
    p = esq.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.2)
    p.paragraph_format.space_before = Pt(250)
    p.paragraph_format.space_after = Pt(0)
    _run(p, tipo, 60 if len(tipo) <= 3 else 44, BRANCO, True)
    p = esq.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.2)
    _run(p, NORMAS[tipo], 14, "C9D6E8")
    p = esq.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.2)
    p.paragraph_format.space_before = Pt(200)
    _run(p, ano, 26, "93C5FD", True)

    dir_.text = ""
    p = dir_.paragraphs[0]
    p.paragraph_format.left_indent = Cm(1.6)
    p.paragraph_format.right_indent = Cm(1.4)
    p.paragraph_format.space_before = Pt(64)
    _run(p, (emp.get("razao_social") or "").upper(), 12, CINZA_SUAVE, True, espacamento=1.5)
    p = dir_.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.6)
    p.paragraph_format.right_indent = Cm(1.4)
    p.paragraph_format.space_before = Pt(200)
    p.paragraph_format.space_after = Pt(6)
    _run(p, NOMES_COMPLETOS[tipo], 28, AZUL, True)
    p.paragraph_format.line_spacing = 1.0
    p = dir_.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.6)
    p.paragraph_format.right_indent = Cm(6)
    _borda_inferior(p, "60A5FA", 24, 2)
    p.paragraph_format.space_after = Pt(140)
    for k, v in _linhas_info(tipo, versao, dados):
        p = dir_.add_paragraph()
        p.paragraph_format.left_indent = Cm(1.6)
        p.paragraph_format.right_indent = Cm(1.4)
        p.paragraph_format.space_after = Pt(0)
        _run(p, k.upper(), 8, CINZA_SUAVE, True, espacamento=1)
        p = dir_.add_paragraph()
        p.paragraph_format.left_indent = Cm(1.6)
        p.paragraph_format.right_indent = Cm(1.4)
        p.paragraph_format.space_after = Pt(8)
        _run(p, v, 11, AZUL if k == "Validade" else CINZA_TEXTO, k == "Validade")


def _foto_duotone(caminho, largura_px=2100, altura_px=1250):
    from PIL import Image, ImageFilter, ImageOps
    im = Image.open(caminho).convert("RGB")
    alvo = largura_px / altura_px
    w, h = im.size
    if w / h > alvo:
        nw = int(h * alvo)
        im = im.crop(((w - nw) // 2, 0, (w - nw) // 2 + nw, h))
    else:
        nh = int(w / alvo)
        topo = max(0, (h - nh) // 3)
        im = im.crop((0, topo, w, topo + nh))
    im = im.resize((largura_px, altura_px), Image.LANCZOS).filter(ImageFilter.GaussianBlur(1.2))
    cinza = ImageOps.grayscale(im)
    cinza = ImageOps.autocontrast(cinza, cutoff=2)
    duo = ImageOps.colorize(cinza, black="#0B1F36", white="#9EC1EA", mid="#2F5687")
    buf = BytesIO()
    duo.save(buf, "JPEG", quality=88)
    buf.seek(0)
    return buf


def _capa_C(doc, tipo, versao, dados, foto=None):
    emp = dados.get("empresa", {})
    t = doc.add_table(rows=3, cols=1)
    _sem_bordas(t)
    _largura_tabela(t, [21])
    _altura_linha(t.rows[0], 12.5)
    c = t.rows[0].cells[0]
    c.text = ""
    _margens_celula(c, 0, 0, 0, 0)
    p = c.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    if foto and os.path.exists(foto):
        try:
            p.add_run().add_picture(_foto_duotone(foto), width=Cm(21), height=Cm(12.5))
        except Exception:
            _sombrear(c, AZUL_MEDIO)
    else:
        _sombrear(c, AZUL_MEDIO)
    _altura_linha(t.rows[1], 5.6)
    b = t.rows[1].cells[0]
    _sombrear(b, AZUL)
    b.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    b.text = ""
    p = b.paragraphs[0]
    p.paragraph_format.left_indent = Cm(2)
    p.paragraph_format.space_after = Pt(0)
    _run(p, tipo, 54, BRANCO, True)
    p = b.add_paragraph()
    p.paragraph_format.left_indent = Cm(2)
    p.paragraph_format.space_after = Pt(2)
    _run(p, NOMES_COMPLETOS[tipo], 18, "DCE7F5")
    p = b.add_paragraph()
    p.paragraph_format.left_indent = Cm(2)
    _run(p, f"{(emp.get('razao_social') or '').upper()}   ·   {NORMAS[tipo]}", 10.5, "93C5FD", True,
         espacamento=1)
    _altura_linha(t.rows[2], 11.3)
    d = t.rows[2].cells[0]
    d.text = ""
    d.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    info = _linhas_info(tipo, versao, dados)
    p = d.paragraphs[0]
    p.paragraph_format.space_before = Pt(26)
    p.paragraph_format.space_after = Pt(0)
    inner = d.add_table(rows=(len(info) + 1) // 2, cols=2)
    _sem_bordas(inner)
    _largura_tabela(inner, [8.5, 8.5])
    inner.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, (k, v) in enumerate(info):
        cel = inner.rows[i // 2].cells[i % 2]
        cel.text = ""
        q = cel.paragraphs[0]
        q.paragraph_format.space_after = Pt(0)
        _run(q, k.upper(), 8, CINZA_SUAVE, True, espacamento=1)
        q = cel.add_paragraph()
        q.paragraph_format.space_after = Pt(10)
        _run(q, v, 10.5, AZUL if k == "Validade" else CINZA_TEXTO, k == "Validade")


CAPAS_FUNCOES = {"A": _capa_A, "B": _capa_B, "C": _capa_C}


# =============================================================================
# Blocos de conteúdo
# =============================================================================
def _tabela_chave_valor(doc, pares, larguras=(5, 12)):
    pares = [(k, v) for k, v in pares if v]
    if not pares:
        return None
    t = doc.add_table(rows=len(pares), cols=2)
    _bordas_tabela(t)
    _largura_tabela(t, list(larguras))
    for i, (k, v) in enumerate(pares):
        a, b = t.rows[i].cells
        _sombrear(a, AZUL_CLARO)
        _margens_celula(a)
        _margens_celula(b)
        _cel_texto(a, k, 9, AZUL, True)
        _cel_texto(b, v, 9.5)
        _nao_quebrar_linha(t.rows[i])
    _par(doc, depois=4)
    return t


def _tabela(doc, cabecalho, linhas, larguras=None, cor_nivel_cols=(), centralizar_cols=(), tamanho=9):
    ncols = len(cabecalho)
    largura = _largura_util(doc)
    larguras = larguras or [largura / ncols] * ncols
    fator = largura / sum(larguras)
    larguras = [l * fator for l in larguras]
    t = doc.add_table(rows=1 + len(linhas), cols=ncols)
    _bordas_tabela(t)
    _largura_tabela(t, larguras)
    for j, h in enumerate(cabecalho):
        c = t.rows[0].cells[j]
        _sombrear(c, AZUL)
        _margens_celula(c)
        _cel_texto(c, h, tamanho, BRANCO, True,
                   WD_ALIGN_PARAGRAPH.CENTER if j in centralizar_cols else None)
    _repetir_cabecalho(t.rows[0])
    for i, linha in enumerate(linhas, start=1):
        _nao_quebrar_linha(t.rows[i])
        for j in range(ncols):
            v = linha[j] if j < len(linha) else ""
            c = t.rows[i].cells[j]
            _margens_celula(c)
            cor = _cor_nivel(v) if j in cor_nivel_cols else None
            if cor:
                _sombrear(c, cor)
            elif i % 2 == 0:
                _sombrear(c, "F5F8FB")
            _cel_texto(c, v, tamanho, CINZA_TEXTO, j in cor_nivel_cols and bool(cor),
                       WD_ALIGN_PARAGRAPH.CENTER if j in centralizar_cols else None)
    _par(doc, depois=4)
    return t


def _limpar_tabela_bruta(linhas):
    """Arruma tabelas copiadas do documento original (linhas quebradas, cabeçalhos colados)."""
    if not linhas:
        return linhas
    ncols = max(len(l) for l in linhas)
    out = []
    for i, l in enumerate(linhas):
        if len(l) == 1 and ncols > 1 and i + 1 < len(linhas) and len(linhas[i + 1]) == ncols:
            partes = l[0].split()
            if len(partes) == ncols and all(len(p) < 15 for p in partes):
                out.append(partes)
                continue
        if out and len(l) == ncols and len(out[-1]) == ncols and (not l[0] or re.match(r"^\d$", l[0])) \
                and any(l[1:]) and i > 0:
            anterior = out[-1]
            out[-1] = [f"{a} {b}".strip() for a, b in zip(anterior, l)]
            continue
        out.append(l)
    return out


def _tabela_bruta(doc, linhas):
    linhas = _limpar_tabela_bruta(linhas)
    ncols = max(len(l) for l in linhas)
    largura = _largura_util(doc)
    t = doc.add_table(rows=len(linhas), cols=ncols)
    _bordas_tabela(t)
    # Largura de cada coluna proporcional ao tamanho do texto (mínimo 2,2 cm).
    pesos = [0.0] * ncols
    for l in linhas:
        if len(l) == ncols:
            for j, v in enumerate(l):
                pesos[j] += min(len(v), 400) ** 0.7
    if sum(pesos) <= 0:
        pesos = [1.0] * ncols
    larg = [max(2.2, largura * p / sum(pesos)) for p in pesos]
    fator = largura / sum(larg)
    _largura_tabela(t, [l * fator for l in larg])
    for i, l in enumerate(linhas):
        row = t.rows[i]
        _nao_quebrar_linha(row)
        if len(l) < ncols:
            a = row.cells[0]
            if len(l) == 1:
                a = a.merge(row.cells[ncols - 1])
                _sombrear(a, AZUL if i == 0 else AZUL_CLARO)
                _margens_celula(a)
                _cel_texto(a, l[0], 9, BRANCO if i == 0 else AZUL, True)
                continue
            # menos colunas: estica a última
            for j, v in enumerate(l):
                c = row.cells[j]
                if j == len(l) - 1:
                    c = c.merge(row.cells[ncols - 1])
                _margens_celula(c)
                cor = _cor_nivel(v)
                if cor:
                    _sombrear(c, cor)
                _cel_texto(c, v, 9)
            continue
        cabeca = i == 0 or (i == 1 and len(linhas[0]) < ncols)
        for j, v in enumerate(l):
            c = row.cells[j]
            _margens_celula(c)
            cor = _cor_nivel(v)
            if cabeca:
                _sombrear(c, AZUL_CLARO if i else AZUL)
                _cel_texto(c, v, 9, AZUL if i else BRANCO, True)
            else:
                if cor:
                    _sombrear(c, cor)
                _cel_texto(c, v, 9, CINZA_TEXTO, bool(cor))
    _par(doc, depois=4)


def _assinatura_corta(texto):
    n = normalizar(texto)
    return n.startswith(("goiania,", "goiania -", "aparecida de goiania,")) or "assinado de forma digital" in n


def _blocos_texto(doc, blocos, parar_em_assinatura=False):
    for b in blocos:
        if b["tipo"] == "tabela":
            _tabela_bruta(doc, b["linhas"])
            continue
        texto = b["texto"]
        if parar_em_assinatura and _assinatura_corta(texto):
            return
        if b["tipo"] == "subtitulo":
            p = doc.add_heading(level=3)
            _run(p, texto, None, AZUL_MEDIO, True)
        elif b["tipo"] == "lista":
            p = doc.add_paragraph(style="List Bullet") if "List Bullet" in [s.name for s in doc.styles] else \
                doc.add_paragraph()
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.left_indent = Cm(0.8)
            if p.style.name != "List Bullet":
                _run(p, "•  ", 10.5, AZUL, True)
            _run(p, texto.lstrip("»•- "), 10.5, CINZA_TEXTO)
        else:
            p = _par(doc, alinhamento=WD_ALIGN_PARAGRAPH.JUSTIFY, depois=6)
            if texto.startswith("»"):
                p.paragraph_format.left_indent = Cm(0.8)
                _run(p, "•  ", 10.5, AZUL, True)
                texto = texto.lstrip("» ")
            m = re.search(r"(\d+)\s+p[áa]ginas", texto)
            if m and "composto" in texto:
                _run(p, texto[:m.start()], 10.5, CINZA_TEXTO)
                _campo(p, "NUMPAGES", m.group(1), 10.5, CINZA_TEXTO)
                _run(p, texto[m.start() + len(m.group(1)):], 10.5, CINZA_TEXTO)
            else:
                _run(p, texto, 10.5, CINZA_TEXTO)


def _secao(dados, *chaves):
    """Primeira seção cujo título contém uma das chaves (sem acento, minúsculas)."""
    for s in dados.get("secoes", []):
        t = normalizar(s["titulo"])
        if any(c in t for c in chaves):
            return s
    return None


def _assinaturas(doc, pessoas, local_data):
    _par(doc, local_data, 10.5, CINZA_TEXTO, antes=18, depois=36, alinhamento=WD_ALIGN_PARAGRAPH.CENTER)
    t = doc.add_table(rows=1, cols=len(pessoas))
    _sem_bordas(t)
    largura = _largura_util(doc)
    _largura_tabela(t, [largura / len(pessoas)] * len(pessoas))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, (nome, cargo) in zip(t.rows[0].cells, pessoas):
        c.text = ""
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        _run(p, "_" * 38, 10, "9AA7B6")
        p = c.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        _run(p, nome, 10.5, AZUL, True)
        p = c.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, cargo, 9, CINZA_SUAVE)


def _controle_revisoes(doc, tipo, store_tipo, versao):
    _titulo(doc, "Controle de revisões", 1)
    linhas = []
    for v in store_tipo.get("versoes", []):
        desc = v.get("observacao") or "Documento importado"
        linhas.append([f"{v.get('numero', 1):02d}", data_br(v.get("emissao")), desc, v.get("responsavel", "")])
    linhas.append([f"{versao.get('numero', 1):02d}", date.today().strftime("%d/%m/%Y"),
                   "Revisão de layout (novo visual). Conteúdo técnico mantido.", ""])
    _tabela(doc, ["Versão", "Data", "Descrição", "Responsável"], linhas, [2, 2.6, 8.5, 4], centralizar_cols=(0, 1))
    p = _par(doc, "Atenção: este documento só tem validade depois de assinado pelos responsáveis técnicos.", 9,
             CINZA_SUAVE, italico=True, antes=6)
    del p


def _sumario(doc):
    _titulo(doc, "Sumário", 1)
    p = doc.add_paragraph()
    _campo(p, 'TOC \\o "1-2" \\h \\z \\u',
           "Clique com o botão direito aqui e escolha 'Atualizar campo' para montar o sumário.", 10, CINZA_SUAVE)
    p.add_run().add_break(WD_BREAK.PAGE)


def _identificacao(doc, dados, n):
    e = dados.get("empresa", {})
    _titulo(doc, "Identificação da empresa", 1, n)
    end = ", ".join(x for x in [e.get("endereco"), e.get("complemento")] if x)
    _tabela_chave_valor(doc, [
        ("Razão social", e.get("razao_social")), ("Nome fantasia", e.get("nome_fantasia")),
        ("CNPJ", e.get("cnpj")), ("Endereço", end), ("Bairro", e.get("bairro")),
        ("Cidade / UF", f"{e.get('cidade', '')} / {e.get('estado', '')}".strip(" /")), ("CEP", e.get("cep")),
        ("Telefone", e.get("telefone")), ("E-mail", e.get("email")),
        ("CNAE principal", e.get("cnae_principal")), ("CNAE secundário", e.get("cnae_secundario")),
        ("CNAE 2.0", e.get("cnae_descricao")), ("Atividade principal", e.get("atividade_principal")),
        ("Atividade secundária", e.get("atividade_secundaria")), ("Grau de risco", e.get("grau_risco")),
        ("Responsável da empresa", e.get("responsavel")),
    ])


def _cartao_risco(doc, r):
    tipo_n = normalizar(r.get("tipo", ""))
    cor = CORES_TIPO.get(tipo_n, AZUL)
    pares = [
        ("Setor", r.get("setor")), ("Cargos expostos", ", ".join(r.get("cargos") or [])),
        ("Descrição", r.get("descricao")), ("Atividade / processo", r.get("atividade")),
        ("Fontes geradoras", r.get("fonte")), ("Meio de propagação", r.get("propagacao")),
        ("Tipo / tempo de exposição", r.get("exposicao")), ("Tipo de avaliação", r.get("avaliacao")),
        ("Perigo", r.get("perigo")), ("Possíveis danos à saúde", r.get("danos")),
        ("Medidas sugeridas", r.get("sugestoes")), ("Situação de controle", r.get("controle")),
    ]
    pares = [(k, v) for k, v in pares if v]
    t = doc.add_table(rows=1 + len(pares), cols=2)
    _bordas_tabela(t)
    larg = _largura_util(doc)
    _largura_tabela(t, [4.6, larg - 4.6])
    cab = t.rows[0].cells[0].merge(t.rows[0].cells[1])
    _sombrear(cab, cor)
    _margens_celula(cab, 80, 80, 120, 120)
    cab.text = ""
    p = cab.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    _run(p, f"{(r.get('tipo') or 'Risco').upper()}   ", 8.5, "E5E7EB", True, espacamento=1)
    _run(p, r.get("agente", ""), 11, BRANCO, True)
    if r.get("classificacao"):
        _run(p, f"    Nível {r.get('nivel', '')}  ·  {r.get('classificacao', '')}", 9, "F1F5F9")
    _nao_quebrar_linha(t.rows[0])
    for i, (k, v) in enumerate(pares, start=1):
        a, b = t.rows[i].cells
        _sombrear(a, "F5F8FB")
        _margens_celula(a)
        _margens_celula(b)
        _cel_texto(a, k, 9, AZUL, True)
        _cel_texto(b, v, 9.5)
        _nao_quebrar_linha(t.rows[i])
    _par(doc, depois=8)


_MESES_ABREV = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]


def _mes_do_rotulo(rotulo):
    """'Fev 2027', 'Mar2026', 'jul/2026' -> 2 (mês do ano) ou None."""
    m = re.match(r"\s*([a-zç]{3})", normalizar(rotulo or ""))
    if not m:
        return None
    nomes = [normalizar(x) for x in _MESES_ABREV]
    return nomes.index(m.group(1)) + 1 if m.group(1) in nomes else None


def _periodo_cronograma(versao):
    """12 meses da vigência do programa, começando no mês da emissão (ou validade - 12 meses)."""
    inicio = None
    for chave, recuo in (("emissao", 0), ("validade", 12)):
        v = (versao or {}).get(chave)
        if v:
            try:
                d = datetime.strptime(v[:10], "%Y-%m-%d").date()
            except ValueError:
                continue
            total = d.year * 12 + d.month - 1 - recuo
            inicio = (total // 12, total % 12 + 1)
            break
    if not inicio:
        hoje = date.today()
        inicio = (hoje.year, hoje.month)
    ano, mes = inicio
    out = []
    for _ in range(12):
        out.append((ano, mes))
        mes += 1
        if mes > 12:
            ano, mes = ano + 1, 1
    return out


def _cronograma(doc, acoes, versao=None):
    """Cronograma com os 12 meses da vigência. As marcas do original são levadas pelo mês do ano
    (ex.: 'Fev 2027' do documento antigo cai em Fevereiro da nova vigência)."""
    if not acoes:
        return
    periodo = _periodo_cronograma(versao)
    cab = [f"{_MESES_ABREV[m - 1]}\n{a}" for a, m in periodo]
    linhas = []
    for a in acoes:
        marcados = {_mes_do_rotulo(r) for r in a.get("meses", [])}
        linhas.append([a["acao"]] + ["●" if m in marcados else "" for _, m in periodo])
    larg = [6.2] + [0.95] * len(periodo)
    t = _tabela(doc, ["Ação"] + cab, linhas, larg, centralizar_cols=tuple(range(1, len(periodo) + 1)),
                tamanho=7.5)
    # colunas de mês estreitas: margem lateral menor para o ano caber sem quebrar
    for row in t.rows:
        for c in row.cells[1:]:
            tcPr = c._tc.get_or_add_tcPr()
            for el in tcPr.findall(qn("w:tcMar")):
                tcPr.remove(el)
            _margens_celula(c, left=20, right=20)


def _fotos_grade(doc, fotos, titulo_base):
    fotos = [f for f in fotos if os.path.exists(f)]
    if not fotos:
        return
    cols = 3
    larg = _largura_util(doc)
    t = doc.add_table(rows=(len(fotos) + cols - 1) // cols * 2, cols=cols)
    _sem_bordas(t)
    _largura_tabela(t, [larg / cols] * cols)
    for i, f in enumerate(fotos):
        r, c = (i // cols) * 2, i % cols
        cel = t.rows[r].cells[c]
        cel.text = ""
        p = cel.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        try:
            p.add_run().add_picture(f, width=Cm(larg / cols - 0.5))
        except Exception:
            continue
        leg = t.rows[r + 1].cells[c]
        _cel_texto(leg, f"Foto {i + 1:02d} – {titulo_base}", 8, CINZA_SUAVE, False, WD_ALIGN_PARAGRAPH.CENTER,
                   True)
        _nao_quebrar_linha(t.rows[r])


# =============================================================================
# Corpo de cada programa
# =============================================================================
def _lista_laudos(doc, laudos):
    _par(doc, "Os documentos abaixo seguem anexados ao final deste programa, reproduzidos integralmente "
              "como emitidos:", 10.5)
    for a in laudos:
        p = _par(doc, depois=2)
        p.paragraph_format.left_indent = Cm(0.8)
        _run(p, "•  ", 10.5, AZUL, True)
        _run(p, a.get("titulo", ""), 10.5)


def _corpo_pgr(doc, store, versao):
    d = versao["dados"]
    n = 1
    _identificacao(doc, d, n)
    n += 1
    _titulo(doc, "Responsáveis", 1, n)
    rt = d.get("responsavel_tecnico", {})
    _tabela_chave_valor(doc, [
        ("Responsável técnico", rt.get("nome")), ("Titulação", rt.get("titulo")), ("Registro", rt.get("registro")),
        ("Responsável da empresa", d.get("empresa", {}).get("responsavel")),
    ])
    for chave in ("apresentacao", "objetivos", "consideracoes preliminares"):
        s = _secao(d, chave)
        if s:
            n += 1
            _titulo(doc, s["titulo"].capitalize(), 1, n)
            _blocos_texto(doc, s["blocos"])
    crit = [s for s in d.get("secoes", []) if normalizar(s["titulo"]).startswith(
        ("criterios", "niveis de risco", "matriz", "classificacoes de prioridade"))]
    if crit:
        n += 1
        _titulo(doc, "Critérios de avaliação dos riscos", 1, n)
        for s in crit:
            p = doc.add_heading(level=2)
            _run(p, s["titulo"], None, AZUL_MEDIO, True)
            _blocos_texto(doc, s["blocos"])
    for chave in ("instrumento", "metodologia"):
        s = _secao(d, chave)
        if s:
            n += 1
            _titulo(doc, s["titulo"].capitalize(), 1, n)
            _blocos_texto(doc, s["blocos"])

    riscos = d.get("riscos", [])
    n += 1
    _titulo(doc, "Antecipação e reconhecimento dos riscos", 1, n)
    _par(doc, "Cada quadro reúne o que o programa registra sobre o agente: onde ocorre, quem fica exposto, "
              "como foi avaliado e as medidas indicadas. A cor do título segue o mapa de riscos "
              "(físico verde, químico vermelho, biológico marrom, ergonômico amarelo, acidentes azul).",
         9.5, CINZA_SUAVE, italico=True)
    for r in riscos:
        _cartao_risco(doc, r)

    n += 1
    _titulo(doc, "Inventário de riscos", 1, n)
    _tabela(doc, ["Agente", "Tipo", "Probabilidade", "Efeito", "Nível de risco", "Classificação"],
            [[r["agente"], r.get("tipo", ""), r.get("probabilidade", ""), r.get("efeito", ""), r.get("nivel", ""),
              r.get("classificacao", "")] for r in riscos],
            [5.2, 2.2, 3, 2.6, 2.2, 2.4], cor_nivel_cols=(4, 5))
    med = d.get("medicoes", [])
    if med:
        p = doc.add_heading(level=2)
        _run(p, "Avaliações quantitativas", None, AZUL_MEDIO, True)
        _tabela(doc, ["Agente", "Fonte geradora", "Resultado", "Técnica", "Nível de ação", "Limite", "Exposição"],
                [[m["agente"], m["fonte"], m["intensidade"], m["tecnica"], m["nivel_acao"], m["limite"],
                  m["exposicao"]] for m in med], [4, 3.2, 2, 2.4, 2, 2, 2.4], tamanho=8)

    n += 1
    _titulo(doc, "Riscos, EPIs e EPCs por função", 1, n)
    epis = d.get("epis", {})
    epcs = d.get("epcs", {})
    for f in d.get("funcoes", []):
        p = doc.add_heading(level=2)
        _run(p, f["nome"], None, AZUL_MEDIO, True)
        riscos_f = [r for r in riscos if any(normalizar(c) == normalizar(f["nome"]) for c in r.get("cargos", []))]
        _tabela_chave_valor(doc, [
            ("Setor", f.get("setor")), ("Descrição das atividades", f.get("descricao")),
            ("Riscos", "\n".join(f"{r.get('tipo', '')}: {r['agente']}" for r in riscos_f)),
            ("EPIs recomendados", ", ".join(epis.get("recomendados", []))),
            ("EPIs utilizados", ", ".join(epis.get("utilizados", []))),
            ("CAs utilizados", ", ".join(epis.get("cas", []))),
            ("EPCs recomendados", ", ".join(epcs.get("recomendados", []))),
            ("EPCs utilizados", ", ".join(epcs.get("utilizados", []))),
        ])

    s = _secao(d, "metas e prioridades")
    n += 1
    _titulo(doc, s["titulo"].capitalize() if s else "Metas e prioridades de controle", 1, n)
    if s:
        textos = [b for b in s["blocos"] if b["tipo"] != "tabela"]
        imediatas = [b for b in textos if b["tipo"] == "texto"][:1]
        p = doc.add_heading(level=2)
        _run(p, "Ações imediatas", None, AZUL_MEDIO, True)
        _blocos_texto(doc, imediatas)
    acoes = d.get("plano_acao", [])
    if acoes:
        p = doc.add_heading(level=2)
        _run(p, "Cronograma de ações", None, AZUL_MEDIO, True)
        _cronograma(doc, acoes, versao)
        p = doc.add_heading(level=2)
        _run(p, "Responsabilidades e prioridades", None, AZUL_MEDIO, True)
        _tabela(doc, ["Tipo", "Ação", "Responsável", "Prioridade"],
                [[a.get("tipo", ""), a["acao"], a.get("responsavel", ""), a.get("prioridade", "")] for a in acoes],
                [2.2, 9, 4, 2], centralizar_cols=(3,))
    leg = _secao(d, "classificacoes de prioridade")
    if leg:
        _par(doc, "Legenda de prioridade: ver “Classificações de prioridade de risco” nos critérios de avaliação.",
             9, CINZA_SUAVE, italico=True)

    for chave in ("registro e divulgacao", "recomendacoes", "consideracoes finais"):
        s = _secao(d, chave)
        if s:
            n += 1
            _titulo(doc, s["titulo"].capitalize(), 1, n)
            _blocos_texto(doc, s["blocos"])
    s = _secao(d, "encerramento")
    n += 1
    _titulo(doc, "Encerramento", 1, n)
    if s:
        _blocos_texto(doc, s["blocos"], parar_em_assinatura=True)
    s2 = _secao(d, "responsaveis tecnicos")
    if s2:
        _blocos_texto(doc, s2["blocos"], parar_em_assinatura=True)
    cidade = (d.get("empresa", {}).get("cidade") or "Goiânia").title().replace("Goiania", "Goiânia")
    _assinaturas(doc, [
        (rt.get("nome", "").title() if rt.get("nome") else "Responsável técnico",
         f"{rt.get('titulo', 'Responsável técnico')}" + (f" – Registro {rt['registro']}" if rt.get("registro") else "")),
        (d.get("empresa", {}).get("responsavel", ""), "Responsável da empresa"),
    ], f"{cidade}, {data_extenso(versao.get('emissao'))}.")

    fotos = versao.get("fotos") or []
    laudos = store.get("_laudos") or []
    if fotos or laudos:
        doc.add_page_break()
        n += 1
        _titulo(doc, "Anexos", 1, n)
    if fotos:
        p = doc.add_heading(level=2)
        _run(p, "Anexo I – Relatório fotográfico das avaliações", None, AZUL_MEDIO, True)
        _fotos_grade(doc, fotos, "Avaliação quantitativa / qualitativa")
    if laudos:
        p = doc.add_heading(level=2)
        _run(p, f"Anexo {'II' if fotos else 'I'} – Laudos e documentos complementares", None, AZUL_MEDIO, True)
        _lista_laudos(doc, laudos)


def _corpo_pcmso(doc, store, versao):
    d = versao["dados"]
    n = 1
    _identificacao(doc, d, n)
    n += 1
    _titulo(doc, "Médicos responsáveis", 1, n)
    mc = d.get("medico_coordenador", {})
    nome_mc = mc.get("nome_assinatura") or mc.get("nome", "")
    nome_mc = nome_mc.title() if nome_mc.isupper() else nome_mc
    linhas = [[nome_mc, mc.get("crm", ""), "Médico coordenador do PCMSO"]] if nome_mc else []
    linhas += [[m["nome"], m.get("crm", ""), "Médico examinador"] for m in d.get("medicos_examinadores", [])]
    if linhas:
        _tabela(doc, ["Nome", "CRM", "Função no programa"], linhas, [7, 3.5, 6.5])
    for chave in ("introducao",):
        s = _secao(d, chave)
        if s:
            n += 1
            _titulo(doc, s["titulo"].capitalize(), 1, n)
            _blocos_texto(doc, s["blocos"])
    riscos = d.get("riscos", [])
    if riscos:
        n += 1
        _titulo(doc, "Riscos ocupacionais considerados (base: PGR)", 1, n)
        _tabela(doc, ["Agente", "Tipo", "Cargos expostos", "Possíveis danos à saúde", "Classificação"],
                [[r["agente"], r.get("tipo", ""), ", ".join(r.get("cargos", [])), r.get("danos", ""),
                  r.get("classificacao", "")] for r in riscos], [4, 2, 3.4, 5.6, 2.4], cor_nivel_cols=(4,),
                tamanho=8.5)
    for chave in ("desenvolvimento do pcmso", "atividades primarias", "programa medico preventivo"):
        s = _secao(d, chave)
        if s:
            n += 1
            _titulo(doc, s["titulo"].capitalize(), 1, n)
            _blocos_texto(doc, s["blocos"])

    exames = d.get("exames", [])
    if exames:
        n += 1
        _titulo(doc, "Quadro de exames por função", 1, n)
        grupos = {}
        for e in exames:
            grupos.setdefault(e["funcao"], []).append(e)
        por_assinatura = {}
        for f, lista in grupos.items():
            chave = tuple((normalizar(e["exame"]), e["periodicidade"], e["admissional"], e["mudanca"], e["retorno"],
                           e["demissional"]) for e in lista)
            por_assinatura.setdefault(chave, ([], lista))[0].append(f)
        for funcs, lista in por_assinatura.values():
            p = doc.add_heading(level=2)
            _run(p, ", ".join(funcs) if funcs[0] else "Todas as funções", None, AZUL_MEDIO, True)
            ok = "✓"
            _tabela(doc, ["Exame", "Admissional", "Periódico", "Mudança de risco", "Retorno", "Demissional"],
                    [[(f"({e['codigo']}) " if e.get("codigo") else "") + e["exame"], ok if e["admissional"] else "",
                      e["periodicidade"], ok if e["mudanca"] else "", ok if e["retorno"] else "",
                      ok if e["demissional"] else ""] for e in lista],
                    [6, 2.2, 2.4, 2.6, 2, 2.4], centralizar_cols=(1, 2, 3, 4, 5))
    acoes = d.get("plano_acao", [])
    if acoes:
        n += 1
        _titulo(doc, "Plano de ação", 1, n)
        s = _secao(d, "plano de acao")
        if s:
            imediatas = [b for b in s["blocos"] if b["tipo"] == "texto"][:1]
            p = doc.add_heading(level=2)
            _run(p, "Ações imediatas", None, AZUL_MEDIO, True)
            _blocos_texto(doc, imediatas)
        p = doc.add_heading(level=2)
        _run(p, "Cronograma de ações", None, AZUL_MEDIO, True)
        _cronograma(doc, acoes, versao)
        _tabela(doc, ["Tipo", "Ação", "Responsável", "Prioridade"],
                [[a.get("tipo", ""), a["acao"], a.get("responsavel", ""), a.get("prioridade", "")] for a in acoes],
                [2.2, 9, 4, 2], centralizar_cols=(3,))
    s = _secao(d, "planejamento anual")
    if exames:
        n += 1
        _titulo(doc, "Planejamento anual", 1, n)
        if s and s["blocos"]:
            _blocos_texto(doc, s["blocos"])
        resumo = {}
        for e in exames:
            k = ((f"({e['codigo']}) " if e.get("codigo") else "") + e["exame"], e["periodicidade"])
            resumo.setdefault(k, []).append(e["funcao"])
        _par(doc, "Exames periódicos previstos no quadro de exames, por periodicidade:", 10.5)
        _tabela(doc, ["Exame", "Periodicidade", "Funções"],
                [[k[0], k[1], ", ".join(dict.fromkeys(v))] for k, v in resumo.items()], [6, 3, 8],
                centralizar_cols=(1,))
    for chave in ("periodicidade", "recomendacoes", "consideracoes finais"):
        s = _secao(d, chave)
        if s:
            n += 1
            _titulo(doc, s["titulo"].capitalize(), 1, n)
            _blocos_texto(doc, s["blocos"], parar_em_assinatura=True)
    cidade = (d.get("empresa", {}).get("cidade") or "Goiânia").title().replace("Goiania", "Goiânia")
    _assinaturas(doc, [
        (nome_mc or "Médico coordenador", f"Médico coordenador – CRM {mc.get('crm', '')}".strip(" –CRM")),
        (d.get("empresa", {}).get("responsavel", ""), "Responsável da empresa"),
    ], f"{cidade}, {data_extenso(versao.get('emissao'))}.")
    laudos = store.get("_laudos") or []
    if laudos:
        doc.add_page_break()
        n += 1
        _titulo(doc, "Anexos", 1, n)
        _lista_laudos(doc, laudos)



# =============================================================================
# Montagem e conversão
# =============================================================================
def _novo_documento():
    doc = Document()
    _configurar_estilos(doc)
    return doc


def _foto_capa_padrao(versao, store_geral=None):
    fotos = [f for f in (versao.get("fotos") or []) if os.path.exists(f)]
    return fotos[len(fotos) // 2] if fotos else None


def montar_documento(dados_store, tipo, capa="A", foto_capa=None, so_capa=False, laudos=None):
    store = dict(dados_store[tipo], _laudos=[a for a in (laudos or []) if os.path.exists(a.get("arquivo", ""))])
    versao = versao_atual(dados_store, tipo)
    if not versao:
        raise ValueError(f"Nenhum {tipo} importado ainda.")
    if not foto_capa:
        foto_capa = dados_store.get("config", {}).get("foto_capa", {}).get(tipo)
    if not foto_capa or not os.path.exists(foto_capa):
        foto_capa = _foto_capa_padrao(versao)
        if not foto_capa and tipo == "PCMSO":
            pgr = versao_atual(dados_store, "PGR")
            foto_capa = _foto_capa_padrao(pgr) if pgr else None
    doc = _novo_documento()
    _capa_secao(doc)
    CAPAS_FUNCOES.get(capa, _capa_A)(doc, tipo, versao, versao["dados"], foto_capa)
    if so_capa:
        return doc
    nova = doc.add_section(WD_SECTION.NEW_PAGE)
    nova.page_width, nova.page_height = Cm(21), Cm(29.7)
    nova.top_margin, nova.bottom_margin = Cm(2.6), Cm(2.2)
    nova.left_margin, nova.right_margin = Cm(2), Cm(2)
    nova.header_distance, nova.footer_distance = Cm(1), Cm(0.9)
    # capa sem cabeçalho/rodapé
    doc.sections[0].header.is_linked_to_previous = True
    _cabecalho_rodape(nova, tipo, versao, versao["dados"].get("empresa", {}))
    _controle_revisoes(doc, tipo, store, versao)
    _sumario(doc)
    (_corpo_pgr if tipo == "PGR" else _corpo_pcmso)(doc, store, versao)
    return doc


def _converter_pdf(caminho_docx, caminho_pdf):
    """Word (atualiza sumário e nº de páginas) ou LibreOffice, o que existir."""
    try:
        import comtypes.client
        word = comtypes.client.CreateObject("Word.Application")
        word.Visible = False
        try:
            word.DisplayAlerts = 0
        except Exception:
            pass
        doc = None
        try:
            doc = word.Documents.Open(os.path.abspath(caminho_docx))
            try:
                for i in range(1, doc.TablesOfContents.Count + 1):
                    doc.TablesOfContents(i).Update()
            except Exception:
                pass
            try:
                doc.Fields.Update()
            except Exception:
                pass
            doc.Save()
            doc.SaveAs2(os.path.abspath(caminho_pdf), FileFormat=17)
            return os.path.exists(caminho_pdf)
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            try:
                word.Quit()
            except Exception:
                pass
    except Exception:
        pass
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if not soffice and os.path.exists(cand):
            soffice = cand
    if not soffice:
        return False
    pasta = os.path.dirname(os.path.abspath(caminho_pdf))
    try:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", pasta,
                        os.path.abspath(caminho_docx)], check=False, timeout=240,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        return False
    gerado = os.path.join(pasta, os.path.splitext(os.path.basename(caminho_docx))[0] + ".pdf")
    if os.path.exists(gerado) and os.path.abspath(gerado) != os.path.abspath(caminho_pdf):
        os.replace(gerado, caminho_pdf)
    return os.path.exists(caminho_pdf)


def _juntar_anexos(pdf_principal, anexos):
    pdfs = [a["arquivo"] for a in anexos if a.get("arquivo", "").lower().endswith(".pdf") and os.path.exists(a["arquivo"])]
    if not pdfs:
        return False
    try:
        from pypdf import PdfWriter
    except Exception:
        return False
    w = PdfWriter()
    for p in [pdf_principal] + pdfs:
        w.append(p)
    tmp = pdf_principal + ".tmp"
    with open(tmp, "wb") as f:
        w.write(f)
    w.close()
    os.replace(tmp, pdf_principal)
    return True


def gerar(dados_store, tipo, pasta_saida, capa="A", foto_capa=None, pdf=True, progresso=None, laudos=None):
    """Gera o .docx (e o .pdf, se possível). Devolve (docx, pdf_ou_None, avisos).
    laudos: [{"arquivo", "titulo"}] escolhidos na hora de gerar; os PDFs vão para o final do mesmo PDF."""
    avisos = []
    if progresso:
        progresso(1, 3, "Montando o documento…")
    versao = versao_atual(dados_store, tipo)
    doc = montar_documento(dados_store, tipo, capa, foto_capa, laudos=laudos)
    os.makedirs(pasta_saida, exist_ok=True)
    validade = (versao.get("validade") or "")[:7]
    base = f"{tipo} - {empresas.nome_para_arquivo(empresas.nome_ativa())} - versao {versao.get('numero', 1):02d}"
    if validade:
        base += f" - validade {validade}"
    caminho = os.path.join(pasta_saida, base + ".docx")
    doc.save(caminho)
    caminho_pdf = None
    if pdf:
        if progresso:
            progresso(2, 3, "Convertendo para PDF…")
        alvo = os.path.join(pasta_saida, base + ".pdf")
        if _converter_pdf(caminho, alvo):
            caminho_pdf = alvo
            if laudos and _juntar_anexos(alvo, laudos):
                avisos.append(f"{len(laudos)} laudo(s) juntado(s) ao final do PDF.")
        else:
            if laudos:
                avisos.append("Sem PDF, os laudos não puderam ser juntados.")
            avisos.append("PDF não gerado (Word ou LibreOffice não encontrado). O Word foi salvo normalmente.")
    if progresso:
        progresso(3, 3, "Pronto")
    return caminho, caminho_pdf, avisos


def gerar_previas_capas(dados_store, tipo, pasta_saida, foto_capa=None):
    """Gera um PDF (ou .docx) com as três capas, uma por página, para escolher."""
    os.makedirs(pasta_saida, exist_ok=True)
    arquivos = []
    for letra in CAPAS:
        doc = montar_documento(dados_store, tipo, letra, foto_capa, so_capa=True)
        cam = os.path.join(pasta_saida, f"Capa {letra} - {CAPAS[letra]} - {tipo}.docx")
        doc.save(cam)
        pdf = cam[:-5] + ".pdf"
        arquivos.append(pdf if _converter_pdf(cam, pdf) else cam)
    pdfs = [a for a in arquivos if a.endswith(".pdf")]
    if len(pdfs) == len(arquivos):
        try:
            from pypdf import PdfWriter
            w = PdfWriter()
            for p in pdfs:
                w.append(p)
            junto = os.path.join(pasta_saida, f"Opcoes de capa - {tipo}.pdf")
            with open(junto, "wb") as f:
                w.write(f)
            w.close()
            for p in pdfs:
                try:
                    os.remove(p)
                    os.remove(p[:-4] + ".docx")
                except OSError:
                    pass
            return [junto]
        except Exception:
            pass
    return arquivos
