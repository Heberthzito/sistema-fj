import os
from docx import Document
from docx2pdf import convert

class GeradorEPI:
    @staticmethod
    def substituir_texto(doc, marcador, novo_texto):
        for p in doc.paragraphs:
            if marcador in p.text:
                for run in p.runs:
                    run.text = run.text.replace(marcador, novo_texto)
        for tabela in doc.tables:
            for linha in tabela.rows:
                for celula in linha.cells:
                    for p in celula.paragraphs:
                        if marcador in p.text:
                            for run in p.runs:
                                run.text = run.text.replace(marcador, novo_texto)

    @staticmethod
    def processar_ficha(nome_funcionario, caminho_modelo, mes_ref, data_entrega, pasta_saidas, callback_status=None):
        doc = Document(caminho_modelo)
        GeradorEPI.substituir_texto(doc, '[MES]', mes_ref)
        GeradorEPI.substituir_texto(doc, '[DATA]', data_entrega)
        
        nome_base = f"Ficha_EPI_{nome_funcionario}_{mes_ref.replace(' ', '_')}"
        caminho_saida_docx = os.path.join(pasta_saidas, f"{nome_base}.docx")
        caminho_saida_pdf = os.path.join(pasta_saidas, f"{nome_base}.pdf")
        
        doc.save(caminho_saida_docx)
        
        if callback_status:
            callback_status(f"Convertendo {nome_funcionario} para PDF...")
            
        convert(caminho_saida_docx, caminho_saida_pdf)
        os.remove(caminho_saida_docx) # Limpa o arquivo docx temporário