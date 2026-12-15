import datetime
from typing import Set, List, Optional
import holidays

class GerenciadorFeriados:
    """Gerencia a verificação de feriados nacionais e estaduais."""
    
    def __init__(self, estado: str = "GO", municipio: Optional[str] = None, feriados_customizados: Optional[List[str]] = None):
        self.estado = estado
        self.municipio = municipio
        self.feriados_base = holidays.BR(state=estado)
        self.feriados_custom: Set[datetime.date] = set()

        if feriados_customizados:
            for f in feriados_customizados:
                self.adicionar_feriado_customizado(f)

    def adicionar_feriado_customizado(self, data_str: str) -> None:
        try:
            data = datetime.datetime.strptime(data_str, "%Y-%m-%d").date()
            self.feriados_custom.add(data)
        except ValueError:
            raise ValueError(f"Formato de data inválido para feriado: {data_str}. Use AAAA-MM-DD.")

    def eh_feriado(self, data: datetime.date) -> bool:
        return data in self.feriados_base or data in self.feriados_custom