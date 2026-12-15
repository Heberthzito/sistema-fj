"""Conversão DOCX -> PDF reaproveitando UMA instância do Word.

Abrir o Word custa alguns segundos; antes ele era aberto e fechado a cada
ficha. Com `SessaoWord` ele abre uma vez só para o lote inteiro.
"""
import os
import logging


class SessaoWord:
    def __init__(self):
        self.word = None
        self.disponivel = True

    def __enter__(self):
        return self

    def _abrir(self):
        if self.word is not None or not self.disponivel:
            return
        try:
            import comtypes.client
            self.word = comtypes.client.CreateObject("Word.Application")
            self.word.Visible = False
            try:
                self.word.DisplayAlerts = 0
            except Exception:
                pass
        except Exception as e:
            logging.error(f"Word indisponível para converter em PDF: {e}")
            self.disponivel = False

    def converter(self, caminho_docx: str, caminho_pdf: str) -> bool:
        """Converte e devolve True se o PDF foi criado."""
        self._abrir()
        if not self.word:
            return False
        doc = None
        try:
            doc = self.word.Documents.Open(os.path.abspath(caminho_docx), ReadOnly=True)
            doc.SaveAs2(os.path.abspath(caminho_pdf), FileFormat=17)
            return os.path.exists(caminho_pdf)
        except Exception as e:
            logging.error(f"Falha ao converter {caminho_docx}: {e}")
            return False
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass

    def __exit__(self, *exc):
        if self.word is not None:
            try:
                self.word.Quit()
            except Exception:
                pass
            self.word = None
        return False
