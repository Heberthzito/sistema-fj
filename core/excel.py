import pandas as pd
import re
import math

class ManipuladorExcel:
    @staticmethod
    def normalizar_colunas(colunas):
        norm_cols = []
        for c in colunas:
            c = str(c).lower().strip()
            c = c.replace(" ", "_").replace("-", "_")
            norm_cols.append(c)
        return norm_cols

    @staticmethod
    def _limpar_valor(valor):
        if pd.isna(valor): return ""
        if isinstance(valor, float) and math.isnan(valor): return ""
        return str(valor).strip()

    @staticmethod
    def ler_funcionarios_sst(caminho_arquivo):
        df = pd.read_excel(caminho_arquivo)
        df.columns = ManipuladorExcel.normalizar_colunas(df.columns)
        if 'nome' not in df.columns:
            raise ValueError("A planilha precisa ter uma coluna 'nome' ou 'Nome'.")
        df['nome'] = df['nome'].astype(str).apply(lambda x: re.sub(r'\s+', ' ', x).strip())
        return df

    @staticmethod
    def ler_funcionarios_dp(caminho_arquivo):
        funcionarios = []
        df = pd.read_excel(caminho_arquivo, dtype=str)
        df.columns = [str(col).strip().lower() for col in df.columns]
        
        for index, row in df.iterrows():
            nome = ManipuladorExcel._limpar_valor(row.get('nome') or row.get('nome do funcionário') or row.get('funcionario'))
            if not nome or nome.lower() == 'nan': continue
            
            def to_int(val):
                try: return int(float(val))
                except: return 0

            funcionario = {
                "nome": nome,
                "empresa": ManipuladorExcel._limpar_valor(row.get('empresa') or row.get('nome da empresa')),
                "cargo": ManipuladorExcel._limpar_valor(row.get('cargo') or row.get('funcao')),
                "cpf": ManipuladorExcel._limpar_valor(row.get('cpf')),
                "cbo": ManipuladorExcel._limpar_valor(row.get('cbo')),
                "alocacao": ManipuladorExcel._limpar_valor(row.get('alocacao') or row.get('local')),
                "faltas_totais": to_int(row.get('faltas', 0)),
                "faltas_seg_sex": True if to_int(row.get('faltassegsex', 0)) > 0 else False
            }
            funcionarios.append(funcionario)
        return funcionarios