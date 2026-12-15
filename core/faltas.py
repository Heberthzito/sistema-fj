import calendar
import datetime
import random
from typing import Set

class DistribuidorFaltas:
    """Gerencia e sorteia os dias de falta no mês."""

    def __init__(self, feriados_mgr):
        self.feriados_mgr = feriados_mgr

    def obter_dias_uteis(self, ano: int, mes: int) -> list:
        num_dias = calendar.monthrange(ano, mes)[1]
        dias_uteis = []

        for dia in range(1, num_dias + 1):
            data = datetime.date(ano, mes, dia)
            if data.weekday() < 5 and not self.feriados_mgr.eh_feriado(data):
                dias_uteis.append(data)

        return dias_uteis

    def sortear_faltas(self, ano: int, mes: int, faltas_totais: int, faltas_seg_sex: bool = True) -> Set[datetime.date]:
        try:
            total_faltas = int(faltas_totais)
        except (ValueError, TypeError):
            total_faltas = 0

        if total_faltas <= 0:
            return set()

        dias_uteis = self.obter_dias_uteis(ano, mes)
        qtd_dias_uteis = len(dias_uteis)

        if total_faltas >= qtd_dias_uteis:
            return set(dias_uteis)

        dias_sorteados = random.sample(dias_uteis, total_faltas)
        return set(dias_sorteados)