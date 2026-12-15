import calendar
import datetime
import os
import tempfile
from typing import Dict, Any, Callable

from .feriados import GerenciadorFeriados
from .faltas import DistribuidorFaltas
from .horarios import GeradorHorarios
from .docx_handler import ManipuladorDocx

class GeradorFolhaPonto:
    """Orquestra a geração e unificação das folhas de ponto em um único documento."""

    def __init__(self, ano: int, mes: int, empresa_filtro: str, modelo_path: str, pasta_saida: str):
        self.ano = ano
        self.mes = mes
        self.empresa_filtro = empresa_filtro
        self.modelo_path = modelo_path
        self.pasta_saida = pasta_saida

        self.feriados_mgr = GerenciadorFeriados()
        self.faltas_mgr = DistribuidorFaltas(self.feriados_mgr)
        self.horarios_mgr = GeradorHorarios()

    def processar_funcionario(self, func: Dict[str, Any], temp_dir: str) -> str:
        dias_falta = self.faltas_mgr.sortear_faltas(
            self.ano, self.mes, func.get("faltas_totais", 0), func.get("faltas_seg_sex", True)
        )

        num_dias = calendar.monthrange(self.ano, self.mes)[1]
        registros_mes = {}

        for dia in range(1, num_dias + 1):
            data = datetime.date(self.ano, self.mes, dia)
            weekday = data.weekday()

            if weekday == 5:
                registros_mes[dia] = {"tipo": "ESPECIAL", "status": "SABADO"}
            elif weekday == 6:
                registros_mes[dia] = {"tipo": "ESPECIAL", "status": "DOMINGO"}
            elif self.feriados_mgr.eh_feriado(data):
                registros_mes[dia] = {"tipo": "ESPECIAL", "status": "FERIADO"}
            elif data in dias_falta:
                registros_mes[dia] = {"tipo": "ESPECIAL", "status": "FALTA"}
            else:
                jornada = self.horarios_mgr.gerar_jornada_diaria(data)
                jornada["tipo"] = "TRABALHO"
                registros_mes[dia] = jornada

        nome_sanitizado = "".join(c for c in func['nome'] if c.isalnum() or c in (' ', '_')).rstrip()
        filename_docx = os.path.join(temp_dir, f"temp_{nome_sanitizado}.docx")

        ManipuladorDocx.preencher_folha_docx(
            self.modelo_path, filename_docx, func, self.ano, self.mes, registros_mes
        )

        return filename_docx

    def executar(self, funcionarios: list, callback_progresso: Callable[[int, int], None] = None,
                 nome_arquivo: str = None) -> str:
        filtrados = [
            f for f in funcionarios 
            if not self.empresa_filtro or f["empresa"].strip().lower() == self.empresa_filtro.strip().lower()
        ]
        
        if not filtrados:
            filtrados = funcionarios

        total = len(filtrados)
        arquivos_temp_gerados = []

        with tempfile.TemporaryDirectory() as temp_dir:
            for idx, func in enumerate(filtrados, 1):
                caminho_temp = self.processar_funcionario(func, temp_dir)
                arquivos_temp_gerados.append(caminho_temp)
                
                if callback_progresso:
                    callback_progresso(idx, total)

            nome_arquivo_unico = nome_arquivo or f"Folhas_de_Ponto_Unificadas_{self.mes:02d}_{self.ano}.docx"
            caminho_final = os.path.join(self.pasta_saida, nome_arquivo_unico)

            ManipuladorDocx.unir_folhas_em_arquivo_unico(arquivos_temp_gerados, caminho_final)

        return caminho_final
