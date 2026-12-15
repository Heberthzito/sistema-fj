import datetime
import random
from typing import Optional

class GeradorHorarios:
    """Gera horários para jornada com variações aleatórias."""

    DATA_INICIO_ESCALA_5X2 = datetime.date(2026, 12, 16)

    def __init__(self, entrada="07:00", almoco_saida="12:00", almoco_volta="13:00", saida="17:00"):
        self.entrada_base = entrada
        self.almoco_saida_base = almoco_saida
        self.almoco_volta_base = almoco_volta
        self.saida_base = saida

    @staticmethod
    def _str_para_minutos(hora_str: str) -> int:
        h, m = map(int, hora_str.split(":"))
        return h * 60 + m

    @staticmethod
    def _minutos_para_str(minutos: int) -> str:
        h = (minutos // 60) % 24
        m = minutos % 60
        return f"{h:02d}:{m:02d}"

    def gerar_jornada_diaria(self, data: Optional[datetime.date] = None) -> dict:
        m_entrada = self._str_para_minutos("07:00") + random.randint(0, 12)
        m_saida_almoco = self._str_para_minutos(self.almoco_saida_base) + random.randint(-7, 5)

        if data is not None and data >= self.DATA_INICIO_ESCALA_5X2:
            # Nova escala 5x2 a partir de 16/12/2026: intervalo base de 12:00 às 13:31 (91 min)
            m_retorno_almoco = m_saida_almoco + 91 + random.randint(0, 5)
            hora_saida_base = "16:00" if data.weekday() == 4 else "17:00"
            m_saida = self._str_para_minutos(hora_saida_base) - random.randint(0, 12)
        else:
            # Escala anterior até 15/12/2026: intervalo base de 12:00 às 13:00 (60 min)
            m_retorno_almoco = m_saida_almoco + 60 + random.randint(0, 5)
            m_saida = self._str_para_minutos("17:00") - random.randint(0, 12)

        return {
            "entrada": self._minutos_para_str(m_entrada),
            "saida_almoco": self._minutos_para_str(m_saida_almoco),
            "retorno_almoco": self._minutos_para_str(m_retorno_almoco),
            "saida": self._minutos_para_str(m_saida)
        }
