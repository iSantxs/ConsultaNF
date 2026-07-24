import os
import sys

# --- PALETA DE CORES ---
C_BG = "#f4f7f6"
C_SURFACE = "#ffffff"
C_PRIMARY = "#008a4f"
C_PRIMARY_HOVER = "#006237"
C_TEXT = "#333333"
C_TEXT_MUTED = "#777777"
C_WATERMARK = "#c8d1cc" 

# --- CONFIGURAÇÕES DE ARQUIVOS GLOBAIS ---
# O BASE_DIR agora será o diretório pai da pasta 'src'
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NOME_ARQUIVO = os.path.join(BASE_DIR, 'Recebimento_Diario.xlsx')
PASTA_PDFS = os.path.join(BASE_DIR, 'PDFs_Recebimento')
ARQUIVO_CONFIG = os.path.join(BASE_DIR, "config_sistema.json")

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
