import re
from datetime import datetime, timedelta

MESES_EXTENSO = {
    1: "janeiro", 2: "fevereiro", 3: "março", 4: "abril",
    5: "maio", 6: "junho", 7: "julho", 8: "agosto",
    9: "setembro", 10: "outubro", 11: "novembro", 12: "dezembro",
}

class CalculosSST:
    @staticmethod
    def ajustar_para_dia_util(data):
        while data.weekday() >= 5:
            data += timedelta(days=1)
        return data

    @staticmethod
    def adicionar_dias_uteis(data_inicio, dias_uteis):
        data_atual = data_inicio
        dias_adicionados = 0
        while dias_adicionados < dias_uteis:
            data_atual += timedelta(days=1)
            if data_atual.weekday() < 5:
                dias_adicionados += 1
        return data_atual

    @staticmethod
    def formatar_dois_dias(d1, d2):
        if d1.month == d2.month and d1.year == d2.year:
            return f"{d1.day} e {d2.day} de {MESES_EXTENSO[d1.month]} de {d1.year}"
        elif d1.year == d2.year:
            return f"{d1.day} de {MESES_EXTENSO[d1.month]} e {d2.day} de {MESES_EXTENSO[d2.month]} de {d1.year}"
        return f"{d1.day} de {MESES_EXTENSO[d1.month]} de {d1.year} e {d2.day} de {MESES_EXTENSO[d2.month]} de {d2.year}"

    @staticmethod
    def extrair_objeto_data(texto_data):
        if not texto_data: return None
        texto_limpo = str(texto_data).strip()
        try: return datetime.strptime(texto_limpo, "%d/%m/%Y")
        except ValueError: pass
        
        digitos = re.sub(r"\D", "", texto_limpo)
        if len(digitos) == 6: digitos = digitos[:4] + "20" + digitos[4:]
        if len(digitos) != 8: return None
        
        try: return datetime(int(digitos[4:]), int(digitos[2:4]), int(digitos[:2]))
        except ValueError: return None

    @staticmethod
    def calcular_cronograma_nrs(data_raw, is_balancim=False):
        dt_base = CalculosSST.extrair_objeto_data(data_raw)
        if not dt_base: return None

        dt_base = CalculosSST.ajustar_para_dia_util(dt_base)

        nr6 = dt_base
        nr18 = dt_base
        nr7 = CalculosSST.adicionar_dias_uteis(dt_base, 1)
        nr23 = CalculosSST.adicionar_dias_uteis(dt_base, 1)
        nr12 = CalculosSST.adicionar_dias_uteis(dt_base, 2)
        nr35 = CalculosSST.adicionar_dias_uteis(dt_base, 3)

        resultado = {
            "NR6": nr6.strftime("%d/%m/%Y"),
            "NR18": nr18.strftime("%d/%m/%Y"),
            "NR7": nr7.strftime("%d/%m/%Y"),
            "NR23": nr23.strftime("%d/%m/%Y"),
            "NR12": nr12.strftime("%d/%m/%Y"),
            "NR35": nr35.strftime("%d/%m/%Y"),
        }

        if is_balancim:
            balancim_nr18_d1 = CalculosSST.adicionar_dias_uteis(nr35, 1)
            balancim_nr18_d2 = CalculosSST.adicionar_dias_uteis(balancim_nr18_d1, 1)
            balancim_nr12_d1 = CalculosSST.adicionar_dias_uteis(balancim_nr18_d2, 1)

            resultado["NR18_Balancim"] = CalculosSST.formatar_dois_dias(balancim_nr18_d1, balancim_nr18_d2)
            resultado["NR18_Balancim_Unico"] = balancim_nr18_d2.strftime("%d/%m/%Y")
            resultado["NR18_Balancim_Unico_Extenso"] = f"{balancim_nr18_d2.day} de {MESES_EXTENSO[balancim_nr18_d2.month]} de {balancim_nr18_d2.year}"
            resultado["NR12_Balancim"] = f"{balancim_nr12_d1.day} de {MESES_EXTENSO[balancim_nr12_d1.month]} de {balancim_nr12_d1.year}"
        
        return resultado

    @staticmethod
    def calcular_idade(data_nasc_str):
        if not data_nasc_str or len(data_nasc_str) < 10: return data_nasc_str
        try:
            data_nasc = datetime.strptime(data_nasc_str, "%d/%m/%Y")
            hoje = datetime.now()
            idade = hoje.year - data_nasc.year - ((hoje.month, hoje.day) < (data_nasc.month, data_nasc.day))
            return f"{data_nasc_str} - {idade} anos"
        except Exception:
            return data_nasc_str