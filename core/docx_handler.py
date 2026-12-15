import os
import calendar
import logging
import traceback
import copy
import random
import string
import re
from datetime import datetime
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, Cm
from docx.text.paragraph import Paragraph
from docx.table import Table
from .modelos_vigencia import modelo_vigente

logging.basicConfig(
    filename="erros.log",
    level=logging.ERROR,
    format="%(asctime)s - [%(levelname)s] - %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    encoding="utf-8"
)

class ManipuladorDocx:
    MESES_PT = {1: "JANEIRO", 2: "FEVEREIRO", 3: "MARÇO", 4: "ABRIL", 5: "MAIO", 6: "JUNHO", 7: "JULHO", 8: "AGOSTO", 9: "SETEMBRO", 10: "OUTUBRO", 11: "NOVEMBRO", 12: "DEZEMBRO"}
    MESES_MINUSCULOS = {1: "janeiro", 2: "fevereiro", 3: "março", 4: "abril", 5: "maio", 6: "junho", 7: "julho", 8: "agosto", 9: "setembro", 10: "outubro", 11: "novembro", 12: "dezembro"}
    TAGS_FORMATADAS = ["{NOME}", "{CPF}", "{BANCO}", "{CHAVE_PIX}", "{VALOR}", "{EMPRESA}"]

    @staticmethod
    def _aplicar_estilo_especial(run):
        run.font.name = "Arial"; run.font.size = Pt(8); run.font.bold = True

    @staticmethod
    def _mascarar_cpf(cpf: str) -> str:
        digitos = "".join(filter(str.isdigit, str(cpf)))
        return f"***.{digitos[3:6]}.{digitos[6:9]}-**" if len(digitos) == 11 else "***.000.000-**"

    @staticmethod
    def _gerar_codigo_autenticacao() -> str:
        return f"{random.choice(string.ascii_uppercase)}{''.join(random.choices(string.digits, k=9))}2026{''.join(random.choices(string.digits, k=4))}C{''.join(random.choices(string.ascii_uppercase + string.digits, k=5))}A{''.join(random.choices(string.ascii_uppercase + string.digits, k=9))}"

    @staticmethod
    def _substituir_texto_paragrafo_preservando_estilo(paragrafo, novo_texto: str) -> None:
        if paragrafo.runs:
            paragrafo.runs[0].text = novo_texto
            for r in paragrafo.runs[1:]:
                r.text = ""
        else:
            paragrafo.text = novo_texto

    @staticmethod
    def _converter_docx_para_pdf(caminho_docx: str, caminho_pdf: str) -> bool:
        docx_abs = os.path.abspath(caminho_docx)
        pdf_abs = os.path.abspath(caminho_pdf)

        # Tentativa 1: Automação nativa via Microsoft Word (comtypes)
        word = None
        wb = None
        try:
            try:
                import pythoncom
                pythoncom.CoInitialize()
            except Exception:
                pass

            import comtypes.client
            word = comtypes.client.CreateObject("Word.Application")
            word.Visible = False
            wb = word.Documents.Open(docx_abs)
            wb.SaveAs2(pdf_abs, FileFormat=17)
            return os.path.exists(pdf_abs)
        except Exception as e:
            logging.error(f"Falha na conversão comtypes para PDF: {e}")
        finally:
            try:
                if wb is not None:
                    wb.Close(False)
            except Exception:
                pass
            try:
                if word is not None:
                    word.Quit()
            except Exception:
                pass

        # Tentativa 2: Fallback via docx2pdf
        try:
            from docx2pdf import convert
            convert(docx_abs, pdf_abs)
            return os.path.exists(pdf_abs)
        except Exception as e:
            logging.error(f"Falha no fallback docx2pdf: {e}")
            return False

    @staticmethod
    def _substituir_tags(doc: Document, substituicoes: dict) -> None:
        try:
            def substituir_em_elementos(elementos):
                for elem in elementos:
                    for key, val in substituicoes.items():
                        if key in elem.text:
                            if key in ManipuladorDocx.TAGS_FORMATADAS:
                                for run in elem.runs:
                                    if key in run.text:
                                        run.text = run.text.replace(key, str(val))
                                        ManipuladorDocx._aplicar_estilo_especial(run)
                                if key in elem.text: elem.text = elem.text.replace(key, str(val))
                            else: elem.text = elem.text.replace(key, str(val))
            
            substituir_em_elementos(doc.paragraphs)
            
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells: 
                        substituir_em_elementos(cell.paragraphs)
            
            for section in doc.sections:
                substituir_em_elementos(section.header.paragraphs)
                substituir_em_elementos(section.footer.paragraphs)

            body_xml = doc.element.body
            caixas_texto = body_xml.xpath('.//*[local-name()="txbxContent"]') if hasattr(body_xml, 'xpath') else []
            for txbx in caixas_texto:
                paragrafos_xml = txbx.xpath('.//*[local-name()="p"]')
                for p_elem in paragrafos_xml:
                    t_nodes = p_elem.xpath('.//*[local-name()="t"]')
                    if not t_nodes: continue
                    texto_completo = "".join(t.text for t in t_nodes if t.text)
                    for key, val in substituicoes.items():
                        if key in texto_completo:
                            texto_completo = texto_completo.replace(key, str(val))
                            t_nodes[0].text = texto_completo
                            for t in t_nodes[1:]: t.text = ""
        except Exception as e:
            raise Exception(f"Erro ao substituir tags: {str(e)}")

    @staticmethod
    def _definir_texto_celula(cell, texto: str, centralizar: bool = True):
        p = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
        p.text = texto
        if p.runs: p.runs[0].font.name = "Calibri"; p.runs[0].font.size = Pt(11)
        if centralizar: p.alignment = 1

    @staticmethod
    def preencher_folha_docx(modelo_path, destino_path, funcionario, ano, mes, registros_mes):
        doc = Document(modelo_vigente(modelo_path, (ano, mes)))  # modelo conforme o mês da folha
        for section in doc.sections:
            section.top_margin = Cm(0.8); section.bottom_margin = Cm(0.8); section.left_margin = Cm(1.0); section.right_margin = Cm(1.0)
        
        substituicoes = {
            "{NOME}": str(funcionario.get("nome", "")),
            "{CARGO}": str(funcionario.get("cargo", "")),
            "{CPF}": str(funcionario.get("cpf", "")),
            "{EMPRESA}": str(funcionario.get("empresa", "")),
            "{MES}": ManipuladorDocx.MESES_PT.get(mes, ""),
            "{ANO}": str(ano)
        }
        ManipuladorDocx._substituir_tags(doc, substituicoes)
        
        tabela = next((t for t in doc.tables if len(t.columns) >= 7), None)
        if tabela:
            num_dias = calendar.monthrange(ano, mes)[1]
            for dia in range(1, num_dias + 1):
                row = tabela.rows[dia + 2]
                reg = registros_mes.get(dia, {})
                ManipuladorDocx._definir_texto_celula(row.cells[0], str(dia))
                
                status = reg.get("status", "")
                if status == "FALTA":
                    for i in range(1, 7): ManipuladorDocx._definir_texto_celula(row.cells[i], "FALTA")
                elif status == "FERIADO":
                    for i in range(1, 7): ManipuladorDocx._definir_texto_celula(row.cells[i], "-")
                elif status in ("SABADO", "DOMINGO"):
                    ManipuladorDocx._definir_texto_celula(row.cells[1].merge(row.cells[6]), status)
                elif reg.get("tipo") == "TRABALHO":
                    ManipuladorDocx._definir_texto_celula(row.cells[1], reg.get("entrada", ""))
                    ManipuladorDocx._definir_texto_celula(row.cells[2], reg.get("saida_almoco", ""))
                    ManipuladorDocx._definir_texto_celula(row.cells[3], reg.get("retorno_almoco", ""))
                    ManipuladorDocx._definir_texto_celula(row.cells[4], reg.get("saida", ""))
        doc.save(destino_path)

    @staticmethod
    def unir_folhas_em_arquivo_unico(lista_arquivos_docx: list, destino_final: str) -> None:
        if not lista_arquivos_docx: return
        try:
            master_doc = Document(lista_arquivos_docx[0])
            for caminho in lista_arquivos_docx[1:]:
                doc_temp = Document(caminho)
                primeiro_elemento = True
                for child in doc_temp.element.body:
                    if child.tag.endswith('sectPr'): 
                        continue
                    master_doc.element.body.append(child)
                    if primeiro_elemento and child.tag.endswith('p'):
                        try:
                            master_doc.paragraphs[-1].paragraph_format.page_break_before = True
                        except:
                            pass
                        primeiro_elemento = False
            master_doc.save(destino_final)
        except Exception as e:
            raise Exception(f"Erro ao unir folhas: {str(e)}")

    @staticmethod
    def gerar_vrvt_docx(modelo_path: str, destino_path: str, funcionarios_selecionados: list, ano: int, mes: int) -> None:
        try:
            doc = Document(modelo_vigente(modelo_path, (ano, mes)))  # modelo conforme o mês de referência
            num_dias = calendar.monthrange(ano, mes)[1]
            periodo_str = f"01/{mes:02d}/{ano} a {num_dias:02d}/{mes:02d}/{ano}"

            substituicoes_globais = {
                "{PERIODO}": periodo_str,
                "{ANO}": str(ano),
                "{MES}": f"{mes:02d}"
            }
            for p in doc.paragraphs:
                for k, v in substituicoes_globais.items():
                    if k in p.text:
                        p.text = p.text.replace(k, v)

            tabelas_e_paragrafos_abaixo = []
            body_children = list(doc.element.body)
            
            i = 0
            while i < len(body_children):
                child = body_children[i]
                if child.tag.endswith('tbl'):
                    t_obj = Table(child, doc)
                    tem_modelo = False
                    for row in t_obj.rows:
                        for cell in row.cells:
                            if "{NOME}" in cell.text or "{NU}" in cell.text or "{NUMERO}" in cell.text:
                                tem_modelo = True
                                break
                        if tem_modelo:
                            break
                    
                    if tem_modelo:
                        paras_abaixo = []
                        j = i + 1
                        while j < len(body_children):
                            next_child = body_children[j]
                            if next_child.tag.endswith('p'):
                                paras_abaixo.append(Paragraph(next_child, doc))
                            elif next_child.tag.endswith('tbl'):
                                break
                            j += 1
                        tabelas_e_paragrafos_abaixo.append((t_obj, paras_abaixo))
                i += 1

            if tabelas_e_paragrafos_abaixo:
                for tabela_alvo, paras_abaixo in tabelas_e_paragrafos_abaixo:
                    linha_modelo = None
                    for row in tabela_alvo.rows:
                        for cell in row.cells:
                            if "{NOME}" in cell.text or "{NU}" in cell.text or "{NUMERO}" in cell.text:
                                linha_modelo = row
                                break
                        if linha_modelo:
                            break

                    if linha_modelo:
                        tr_modelo = linha_modelo._tr
                        pai = tr_modelo.getparent()
                        pai.remove(tr_modelo)

                        # Cada funcionário novo "consome" um parágrafo vazio de espaçamento abaixo da
                        # tabela, para a assinatura não ser empurrada. Só remove parágrafos vazios de
                        # verdade (sem imagem/quebra), nunca títulos, textos ou a assinatura.
                        def _eh_espacador(p):
                            if p.text.strip():
                                return False
                            return not p._p.xpath('.//*[local-name()="drawing" or local-name()="pict" or local-name()="br" or local-name()="sectPr"]')
                        fila_remocao = [p for p in paras_abaixo if _eh_espacador(p)]

                        for idx, func in enumerate(funcionarios_selecionados, 1):
                            nome_func = str(func.get("nome", "")).strip()
                            num_sequencial = f"{idx:02d}"

                            nova_tr = copy.deepcopy(tr_modelo)
                            pai.append(nova_tr)
                            
                            for cell in nova_tr.xpath('.//*[local-name()="tc"]'):
                                for t_node in cell.xpath('.//*[local-name()="t"]'):
                                    texto_cel = t_node.text
                                    if texto_cel:
                                        if "{NOME}" in texto_cel:
                                            texto_cel = texto_cel.replace("{NOME}", nome_func)
                                        if "{NU}" in texto_cel:
                                            texto_cel = texto_cel.replace("{NU}", num_sequencial)
                                        if "{NUMERO}" in texto_cel:
                                            texto_cel = texto_cel.replace("{NUMERO}", num_sequencial)
                                        if "{PERIODO}" in texto_cel:
                                            texto_cel = texto_cel.replace("{PERIODO}", periodo_str)
                                        t_node.text = texto_cel

                            if fila_remocao:
                                p_alvo = fila_remocao.pop(0)
                                try:
                                    p_alvo._p.getparent().remove(p_alvo._p)
                                except Exception:
                                    pass

            doc.save(destino_path)

        except Exception as e:
            detalhe_erro = f"Erro ao gerar documento de VR/VT: {str(e)}"
            logging.error(f"{detalhe_erro}\n{traceback.format_exc()}")
            raise Exception(detalhe_erro) from e

    @staticmethod
    def gerar_relacao_alocados_docx(modelo_path: str, destino_path: str, funcionarios_selecionados: list, data_str: str, empresa_alocada: str = "") -> str:
        try:
            doc = Document(modelo_vigente(modelo_path, data_str))  # modelo conforme a data da relação
            dt_obj = datetime.strptime(data_str.strip(), "%d/%m/%Y")
            mes_extenso = ManipuladorDocx.MESES_MINUSCULOS.get(dt_obj.month, "")
            data_extenso = f"{dt_obj.day:02d} de {mes_extenso} de {dt_obj.year}"

            # 1. Atualiza Empresa/Obra Alocada e Data no documento preservando a formatação original
            achou_titulo_relacao = False
            empresa_atualizada = False

            for p in doc.paragraphs:
                texto_p = p.text

                if "{EMPRESA}" in texto_p or "{CONTRATANTE}" in texto_p or "{OBRA}" in texto_p:
                    novo_t = texto_p
                    if empresa_alocada:
                        novo_t = novo_t.replace("{EMPRESA}", empresa_alocada).replace("{CONTRATANTE}", empresa_alocada).replace("{OBRA}", empresa_alocada)
                    ManipuladorDocx._substituir_texto_paragrafo_preservando_estilo(p, novo_t)
                    empresa_atualizada = True

                if "{DATA_EXTENSO}" in texto_p or "{DATA}" in texto_p:
                    novo_t = texto_p.replace("{DATA_EXTENSO}", data_extenso).replace("{DATA}", data_str)
                    ManipuladorDocx._substituir_texto_paragrafo_preservando_estilo(p, novo_t)

                if any(t in texto_p.upper() for t in ("RELAÇÃO DE FUNCIONARIOS", "RELACAO DE FUNCIONARIOS", "RELAÇÃO DE FUNCIONÁRIOS", "RELACAO DE FUNCIONÁRIOS")):
                    achou_titulo_relacao = True
                    continue

                if achou_titulo_relacao and not empresa_atualizada and texto_p.strip():
                    if empresa_alocada:
                        ManipuladorDocx._substituir_texto_paragrafo_preservando_estilo(p, empresa_alocada)
                    achou_titulo_relacao = False
                    empresa_atualizada = True

                if re.search(r"Goiânia\s*[–-]\s*GO", texto_p, flags=re.IGNORECASE):
                    novo_t = re.sub(
                        r"(Goiânia\s*[–-]\s*GO,?\s*).*",
                        rf"\g<1>{data_extenso}.",
                        texto_p,
                        flags=re.IGNORECASE
                    )
                    ManipuladorDocx._substituir_texto_paragrafo_preservando_estilo(p, novo_t)

            # 2. Preenche a tabela dinâmica e remove qualquer linha sobrando sem quebrar a página
            if doc.tables:
                tabela = next(
                    (t for t in doc.tables if any("colaborador" in c.text.lower() or "nome" in c.text.lower() for c in t.rows[0].cells)),
                    doc.tables[0]
                )

                if len(tabela.rows) >= 2:
                    template_tr = copy.deepcopy(tabela.rows[1]._tr)

                    for row in list(tabela.rows)[1:]:
                        tabela._tbl.remove(row._tr)

                    for idx, func in enumerate(funcionarios_selecionados, 1):
                        nome_func = str(func.get("nome", "")).strip().upper()
                        novo_tr = copy.deepcopy(template_tr)
                        tabela._tbl.append(novo_tr)

                        linha_criada = tabela.rows[-1]
                        if len(linha_criada.cells) >= 2:
                            cel_num = linha_criada.cells[0]
                            cel_nome = linha_criada.cells[1]

                            p_num = cel_num.paragraphs[0]
                            ManipuladorDocx._substituir_texto_paragrafo_preservando_estilo(p_num, str(idx))
                            for p_extra in cel_num.paragraphs[1:]:
                                p_extra._p.getparent().remove(p_extra._p)

                            p_nome = cel_nome.paragraphs[0]
                            ManipuladorDocx._substituir_texto_paragrafo_preservando_estilo(p_nome, nome_func)
                            for p_extra in cel_nome.paragraphs[1:]:
                                p_extra._p.getparent().remove(p_extra._p)

            # 3. Salva diretamente como PDF (ou .docx caso escolhido no seletor)
            if destino_path.lower().endswith(".pdf"):
                base_sem_ext = os.path.splitext(destino_path)[0]
                caminho_docx_temp = f"{base_sem_ext}_temp.docx"
                doc.save(caminho_docx_temp)

                converteu = ManipuladorDocx._converter_docx_para_pdf(caminho_docx_temp, destino_path)
                if converteu:
                    if os.path.exists(caminho_docx_temp):
                        try:
                            os.remove(caminho_docx_temp)
                        except Exception:
                            pass
                    return destino_path
                else:
                    fallback_docx = f"{base_sem_ext}.docx"
                    if os.path.exists(caminho_docx_temp):
                        os.replace(caminho_docx_temp, fallback_docx)
                    raise Exception(f"Não foi possível converter para PDF automaticamente (verifique se o Microsoft Word está instalado). O arquivo foi salvo em Word em:\n{fallback_docx}")
            else:
                doc.save(destino_path)
                return destino_path

        except Exception as e:
            detalhe_erro = f"Erro ao gerar Relação de Funcionários Alocados: {str(e)}"
            logging.error(f"{detalhe_erro}\n{traceback.format_exc()}")
            raise Exception(detalhe_erro) from e

    @staticmethod
    def gerar_comprovante_docx(modelo_path: str, destino_path: str, dados: dict) -> None:
        try:
            doc = Document(modelo_path)
            substituicoes = {
                "{DATA}": dados.get("data", ""), "{HORA}": dados.get("hora", ""),
                "{NOME}": dados.get("nome", ""), "{CPF}": ManipuladorDocx._mascarar_cpf(dados.get("cpf", "")),
                "{VALOR}": dados.get("valor", ""), "{BANCO}": dados.get("banco", ""),
                "{CHAVE_PIX}": dados.get("chave_pix", ""), "{AUTENTICACAO}": ManipuladorDocx._gerar_codigo_autenticacao(),
                "{CODIGO}": ManipuladorDocx._gerar_codigo_autenticacao()
            }
            ManipuladorDocx._substituir_tags(doc, substituicoes)
            doc.save(destino_path)
        except Exception as e:
            raise Exception(f"Erro ao gerar Comprovante: {str(e)}")

    @staticmethod
    def gerar_recibo_docx(modelo_path: str, destino_path: str, dados: dict) -> None:
        try:
            doc = Document(modelo_path)
            raw_data = dados.get("data", "")
            periodo_formatado = raw_data
            try:
                partes = raw_data.split('/')
                if len(partes) == 3:
                    mes_idx = int(partes[1])
                    ano = partes[2]
                    mes_nome = ManipuladorDocx.MESES_MINUSCULOS.get(mes_idx, "").capitalize()
                    periodo_formatado = f"{mes_nome} de {ano}"
            except: pass

            substituicoes = {
                "{NOME}": dados.get("nome", ""), "{FUNCAO}": dados.get("funcao", ""),
                "{CARGO}": dados.get("funcao", ""), "{CBO}": dados.get("cbo", ""),
                "{ADMISSAO}": dados.get("admissao", ""), "{DATA}": raw_data,
                "{MES_ANO}": periodo_formatado
            }
            ManipuladorDocx._substituir_tags(doc, substituicoes)
            doc.save(destino_path)
        except Exception as e:
            raise Exception(f"Erro ao gerar Recibo: {str(e)}")
