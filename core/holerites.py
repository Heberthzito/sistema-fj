"""Leitura de holerites em PDF (antigo app Streamlit "Leitor e Extrator de Holerites").

- Lê o texto de cada página com pdfplumber.
- OCR (Tesseract + Poppler) é OPCIONAL: só é usado se estiver instalado
  e a página vier sem texto (PDF escaneado).
- Gera registros no mesmo formato da planilha usada pelo Depto Pessoal.
"""
import io
import logging
import os
import re
from typing import Callable, List, Dict, Optional

import pdfplumber

try:
    from pypdf import PdfReader, PdfWriter
except ImportError:  # pragma: no cover
    from PyPDF2 import PdfReader, PdfWriter

COLUNAS = ["Página", "Nome", "Cargo", "CPF", "Empresa", "Admissão", "Faltas", "FaltasSegSex"]

TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
POPPLER_BASE = r"C:\poppler"

_RE_EMPRESA = re.compile(r"^(.*?)\s+CNPJ:", re.MULTILINE)
_RE_FUNC = re.compile(
    r"(?:Filial\s+)?\d*\s*([A-ZÁÉÍÓÚÂÊÔÃÕÇ\s]{5,})\s+(\d{3,8}(?:\s+\d+)+)\s+"
    r"([A-ZÁÉÍÓÚÂÊÔÃÕÇ\s]{3,})\s+Admissã?o:\s*(\d{2}/\d{2}/\d{4})",
    re.IGNORECASE,
)
_RE_ADM = re.compile(r"Admissã?o:\s*(\d{2}/\d{2}/\d{4})", re.IGNORECASE)
_RE_LIMPA_LINHA = re.compile(r"Código|Nome do Funcionário|CBO|Departamento|Filial|Admissã?o:.*", re.IGNORECASE)
_RE_NOME_INICIO = re.compile(r"^([A-ZÁÉÍÓÚÂÊÔÃÕÇ\s]{5,})")
_RE_CPF = re.compile(r"CPF:?\s*(\d{3}\.\d{3}\.\d{3}-\d{2}|\d{11})", re.IGNORECASE)
_RE_CPF_SOLTO = re.compile(r"\b(\d{3}\.\d{3}\.\d{3}-\d{2})\b")
_RE_DSR = re.compile(
    r"(?:FALTAS\s+DSR|DESC\.?\s*DSR|DESCONTO\s+DSR|DSR\s+(?:SOBRE\s+)?FALTAS|FALTAS\s+SEG/?SEX|"
    r"D\.?S\.?R\.?\s*FALTAS|PERDA\s+(?:DE\s+)?DSR).*?\b(\d+[\.,]?\d*)\b",
    re.IGNORECASE,
)
_RE_FALTA = re.compile(r"FALTA[S]?.*?\b(\d+[\.,]?\d*)\b", re.IGNORECASE)
_NOMES_INVALIDOS = {"PINTOR", "SERVENTE", "NOME", "CARGO"}


# ---------------------------------------------------------------------------
# OCR opcional
# ---------------------------------------------------------------------------
def _ocr_disponivel() -> bool:
    try:
        import pytesseract  # noqa: F401
        import pdf2image  # noqa: F401
    except ImportError:
        return False
    return True


def _poppler_path() -> Optional[str]:
    for sub in (os.path.join("Library", "bin"), "bin", ""):
        p = os.path.join(POPPLER_BASE, sub)
        if os.path.isdir(p):
            return p
    return None


def _ocr_pagina(pdf_bytes: bytes, num_pagina: int) -> str:
    """Converte só a página pedida em imagem e roda o Tesseract."""
    import pytesseract
    from pdf2image import convert_from_bytes

    if os.path.exists(TESSERACT_PATH):
        pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH
    imgs = convert_from_bytes(
        pdf_bytes, dpi=200, first_page=num_pagina, last_page=num_pagina,
        poppler_path=_poppler_path(),
    )
    if not imgs:
        return ""
    try:
        return pytesseract.image_to_string(imgs[0], lang="por")
    except Exception:
        return pytesseract.image_to_string(imgs[0])


# ---------------------------------------------------------------------------
# Extração
# ---------------------------------------------------------------------------
def _formatar_numero(val: str) -> str:
    if not val:
        return ""
    try:
        num = float(str(val).replace(",", "."))
    except ValueError:
        return str(val)
    if num.is_integer():
        return str(int(num))
    return f"{num:.2f}".replace(".", ",")


def extrair_dados_texto(texto: str, num_pagina: int) -> Optional[Dict[str, str]]:
    """Extrai os campos de um holerite a partir do texto de uma página."""
    if not texto:
        return None

    m = _RE_EMPRESA.search(texto)
    empresa = m.group(1).strip() if m else texto.split("\n")[0].split("CNPJ")[0].strip()

    nome = cargo = admissao = ""
    m = _RE_FUNC.search(texto)
    if m:
        nome, cargo, admissao = m.group(1).strip(), m.group(3).strip(), m.group(4).strip()
    else:
        m_adm = _RE_ADM.search(texto)
        if m_adm:
            admissao = m_adm.group(1)
        for linha in texto.split("\n"):
            if "Admissão" in linha or "Admissao" in linha:
                clean = _RE_LIMPA_LINHA.sub("", linha).strip()
                clean = re.sub(r"^\d+\s+", "", clean).strip()
                m_nome = _RE_NOME_INICIO.search(clean)
                if m_nome:
                    nome = m_nome.group(1).strip()

    if not nome or nome.upper() in _NOMES_INVALIDOS:
        return None

    m = _RE_CPF.search(texto) or _RE_CPF_SOLTO.search(texto)
    cpf = m.group(1) if m else ""

    m = _RE_DSR.search(texto)
    faltas_seg_sex = m.group(1) if m else ""

    faltas = ""
    for linha in texto.split("\n"):
        up = linha.upper()
        if "FALTA" in up and not any(k in up for k in ("DSR", "SEG/SEX", "SEG-SEX", "SEGUNDA")):
            m_f = _RE_FALTA.search(linha)
            if m_f:
                faltas = m_f.group(1)
                break

    return {
        "Página": num_pagina,
        "Nome": nome,
        "Cargo": cargo,
        "CPF": cpf,
        "Empresa": empresa,
        "Admissão": admissao,
        "Faltas": _formatar_numero(faltas),
        "FaltasSegSex": _formatar_numero(faltas_seg_sex),
    }


def ler_holerites(
    pdf_bytes: bytes,
    progresso: Optional[Callable[[int, int], None]] = None,
) -> Dict[str, object]:
    """Lê o PDF inteiro. Retorna {"registros": [...], "paginas_sem_texto": [...], "ocr_usado": bool}."""
    registros: List[Dict[str, str]] = []
    sem_texto: List[int] = []
    ocr_ok = None  # descobre só se precisar
    ocr_usado = False

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        total = len(pdf.pages)
        for i, pagina in enumerate(pdf.pages):
            num = i + 1
            texto = pagina.extract_text() or ""
            if not texto.strip():
                if ocr_ok is None:
                    ocr_ok = _ocr_disponivel()
                if ocr_ok:
                    try:
                        texto = _ocr_pagina(pdf_bytes, num)
                        ocr_usado = True
                    except Exception:
                        texto = ""
                if not texto.strip():
                    sem_texto.append(num)
            reg = extrair_dados_texto(texto, num)
            if reg:
                registros.append(reg)
            pagina.flush_cache()  # libera memória em PDFs grandes
            if progresso:
                progresso(num, total)

    return {"registros": registros, "paginas_sem_texto": sem_texto, "ocr_usado": ocr_usado}


# ---------------------------------------------------------------------------
# Exportações
# ---------------------------------------------------------------------------
def extrair_paginas_pdf(pdf_bytes: bytes, paginas: List[int]) -> bytes:
    """Cria um novo PDF só com as páginas informadas (1-based)."""
    reader = PdfReader(io.BytesIO(pdf_bytes))
    writer = PdfWriter()
    for p in paginas:
        if 1 <= p <= len(reader.pages):
            writer.add_page(reader.pages[p - 1])
    buf = io.BytesIO()
    writer.write(buf)
    return buf.getvalue()


def salvar_holerites_word(pdf_bytes: bytes, paginas: List[int], destino_docx: str, dpi: int = 200) -> str:
    """Separa só as páginas escolhidas e salva em Word com o visual idêntico ao PDF.

    Converter PDF em texto editável (Word/pdf2docx) bagunça o holerite, então
    cada página vira uma imagem nítida do tamanho exato da folha, sem margens.
    Usa o pypdfium2, que já vem instalado junto com o pdfplumber.
    """
    import pypdfium2 as pdfium
    from docx import Document
    from docx.shared import Emu, Pt
    from docx.enum.text import WD_LINE_SPACING

    pdf = pdfium.PdfDocument(pdf_bytes)
    try:
        validas = [p for p in paginas if 1 <= int(p) <= len(pdf)]
        if not validas:
            raise ValueError("Nenhuma página válida para salvar.")
        doc = Document()
        for p in list(doc.paragraphs):  # o modelo padrão pode trazer parágrafo vazio
            p._p.getparent().remove(p._p)

        for n, num in enumerate(validas):
            pagina = pdf[int(num) - 1]
            larg_pt, alt_pt = pagina.get_size()
            imagem = pagina.render(scale=dpi / 72).to_pil()
            buf = io.BytesIO()
            imagem.save(buf, format="PNG")
            buf.seek(0)

            secao = doc.sections[0] if n == 0 else doc.add_section()
            secao.page_width, secao.page_height = Emu(int(larg_pt * 12700)), Emu(int(alt_pt * 12700))
            secao.top_margin = secao.bottom_margin = secao.left_margin = secao.right_margin = Emu(0)
            secao.header_distance = secao.footer_distance = Emu(0)

            par = doc.add_paragraph()
            fmt = par.paragraph_format
            fmt.space_before = fmt.space_after = Pt(0)
            fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
            # Um pouco menor que a folha para o Word não empurrar uma página em branco.
            par.add_run().add_picture(buf, width=Emu(int(larg_pt * 12700 * 0.995)),
                                      height=Emu(int(alt_pt * 12700 * 0.985)))
        doc.save(destino_docx)
        return destino_docx
    finally:
        pdf.close()


def salvar_excel(registros: List[Dict[str, str]], destino: str) -> None:
    import pandas as pd

    df = pd.DataFrame(registros, columns=COLUNAS)
    with pd.ExcelWriter(destino, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Holerites")


def _to_int(val) -> int:
    try:
        return int(float(str(val).replace(",", ".")))
    except (TypeError, ValueError):
        return 0


def para_funcionarios_dp(registros: List[Dict[str, str]]) -> List[Dict[str, object]]:
    """Converte os registros no mesmo formato de ManipuladorExcel.ler_funcionarios_dp."""
    return [
        {
            "nome": r["Nome"],
            "empresa": r.get("Empresa", ""),
            "cargo": r.get("Cargo", ""),
            "cpf": r.get("CPF", ""),
            "cbo": "",
            "alocacao": "",
            "faltas_totais": _to_int(r.get("Faltas")),
            "faltas_seg_sex": _to_int(r.get("FaltasSegSex")) > 0,
        }
        for r in registros
    ]
