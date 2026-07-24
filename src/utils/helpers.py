import os
import sys
from datetime import datetime

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

def resource_path(relative_path):
    """Retorna o caminho absoluto para o recurso (útil para quando empacotado em .exe pelo PyInstaller)."""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    return os.path.join(base_path, relative_path)

def obter_aba_mes_atual():
    """Retorna a string no formato 'Mês-Ano' correspondente ao momento atual."""
    agora = datetime.now()
    return f"{MESES[agora.month - 1]}-{agora.year}"
