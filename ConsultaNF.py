import customtkinter as ctk
from tkinter import messagebox, filedialog
import threading
import requests
import base64
import xml.etree.ElementTree as ET
import openpyxl
from datetime import datetime
import os
from PIL import Image
from tkcalendar import DateEntry
import json
import matplotlib.pyplot as plt
import sys
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import ctypes
import re
from openpyxl.drawing.image import Image as XLImage

try:
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ConsultaNF.App")
except:
    pass

# --- PALETA DE CORES ---
C_BG = "#f4f7f6"
C_SURFACE = "#ffffff"
C_PRIMARY = "#008a4f"
C_PRIMARY_HOVER = "#006237"
C_TEXT = "#333333"
C_TEXT_MUTED = "#777777"
C_WATERMARK = "#c8d1cc" 

# --- CONFIGURAÇÕES DE ARQUIVOS GLOBAIS ---
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
NOME_ARQUIVO = os.path.join(BASE_DIR, 'Recebimento_Diario.xlsx')
PASTA_PDFS = os.path.join(BASE_DIR, 'PDFs_Recebimento')
ARQUIVO_CONFIG = os.path.join(BASE_DIR, "config_sistema.json")

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

def obter_aba_mes_atual():
    agora = datetime.now()
    return f"{MESES[agora.month - 1]}-{agora.year}"

def ajustar_colunas_excel(caminho, aba_especifica=None):
    try:
        wb = openpyxl.load_workbook(caminho)
        abas = [aba_especifica] if aba_especifica and aba_especifica in wb.sheetnames else wb.sheetnames
        for sheet in abas:
            ws = wb[sheet]
            for col in ws.columns:
                max_length = 0
                column = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                ws.column_dimensions[column].width = (max_length + 3)
        wb.save(caminho)
        wb.close()
    except PermissionError:
        pass
    except Exception:
        pass

# =========================================================================
# TELA 1: LOGIN DO COLABORADOR
# =========================================================================
class LoginColaborador(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Acesso ao Sistema")
        self.geometry("450x330")
        self.resizable(False, False) 
        self.configure(fg_color=C_BG)
        ctk.set_appearance_mode("light")
        self.eval('tk::PlaceWindow . center')
        
        try:
            self.after(200, lambda: self.iconbitmap(resource_path("logo.ico")))
        except:
            pass
        
        self.nome_colaborador = ""
        self.usuarios_padrao = ["Ithalo Dias", "Nathan Barbosa", "Alex Junior"]
        self.carregar_usuarios()

        # Botão de engrenagem para gerenciar usuários (discreto no canto inferior esquerdo)
        self.btn_config = ctk.CTkButton(self, text="⚙️", width=30, height=30, fg_color="transparent", text_color=C_TEXT_MUTED, hover_color="#e0e0e0", font=("Arial", 14), command=self.abrir_gerenciar_usuarios)
        self.btn_config.place(relx=0.03, rely=0.97, anchor="sw")

        container = ctk.CTkFrame(self, fg_color="transparent")
        container.pack(expand=True) 

        ctk.CTkLabel(container, text="SISTEMA DE RECEBIMENTO", font=ctk.CTkFont(size=18, weight="bold"), text_color=C_PRIMARY).pack(pady=(0, 10))
        ctk.CTkLabel(container, text="Selecione ou Digite sua Identificação:", text_color=C_TEXT).pack(pady=(10, 5))
        
        self.entrada_nome = ctk.CTkComboBox(container, width=280, values=self.usuarios_padrao)
        self.entrada_nome.pack(pady=(5, 15))
        
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                    ultimo_usuario = dados.get("ultimo_usuario", "")
                    if ultimo_usuario in self.usuarios_padrao:
                        self.entrada_nome.set(ultimo_usuario)
                    elif self.usuarios_padrao:
                        self.entrada_nome.set(self.usuarios_padrao[0])
            except:
                pass

        self.entrada_nome.focus()
        self.entrada_nome.bind("<Return>", lambda event: self.confirmar_login())
        
        self.btn_entrar = ctk.CTkButton(container, text="Entrar", command=self.confirmar_login, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER)
        self.btn_entrar.pack(pady=(5, 0))

    def carregar_usuarios(self):
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                    salvos = dados.get("usuarios", [])
                    if salvos:
                        self.usuarios_padrao = salvos
            except:
                pass

    def salvar_usuarios(self):
        dados = {}
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
            except:
                pass
        dados["usuarios"] = self.usuarios_padrao
        with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=4)

    def remover_usuario(self, nome_alvo):
        if nome_alvo in self.usuarios_padrao:
            self.usuarios_padrao.remove(nome_alvo)
            self.entrada_nome.configure(values=self.usuarios_padrao)
            if self.usuarios_padrao:
                self.entrada_nome.set(self.usuarios_padrao[0])
            else:
                self.entrada_nome.set("")
            self.salvar_usuarios()

    def abrir_gerenciar_usuarios(self):
        pop = ctk.CTkToplevel(self)
        pop.title("Gerenciar Usuários")
        pop.geometry("350x450")
        pop.resizable(False, False)
        pop.grab_set()
        pop.update_idletasks()
        
        x = self.winfo_x() + (self.winfo_width() // 2) - (350 // 2)
        y = self.winfo_y() + (self.winfo_height() // 2) - (450 // 2)
        pop.geometry(f"+{x}+{y}")
        
        ctk.CTkLabel(pop, text="Usuários Salvos", font=("Arial", 16, "bold"), text_color=C_PRIMARY).pack(pady=(15, 10))
        
        frame_lista = ctk.CTkScrollableFrame(pop, width=300, height=250, fg_color="transparent")
        frame_lista.pack(padx=20, pady=5)
        
        def atualizar_lista():
            for widget in frame_lista.winfo_children():
                widget.destroy()
            
            for usr in self.usuarios_padrao:
                linha = ctk.CTkFrame(frame_lista, fg_color=C_SURFACE, corner_radius=5)
                linha.pack(fill="x", pady=2)
                ctk.CTkLabel(linha, text=usr).pack(side="left", padx=10, pady=5)
                
                btn_del = ctk.CTkButton(linha, text="X", width=30, height=24, fg_color="#d9534f", hover_color="#c9302c",
                                        command=lambda u=usr: [self.remover_usuario(u), atualizar_lista()])
                btn_del.pack(side="right", padx=5, pady=5)

        atualizar_lista()
        
        add_frame = ctk.CTkFrame(pop, fg_color="transparent")
        add_frame.pack(fill="x", padx=20, pady=10)
        
        entry_novo = ctk.CTkEntry(add_frame, placeholder_text="Novo Colaborador", width=200)
        entry_novo.pack(side="left", padx=(0, 5))
        
        def adicionar():
            n = entry_novo.get().strip().title()
            if n and n not in self.usuarios_padrao:
                self.usuarios_padrao.append(n)
                self.entrada_nome.configure(values=self.usuarios_padrao)
                self.salvar_usuarios()
                entry_novo.delete(0, 'end')
                atualizar_lista()
                
        ctk.CTkButton(add_frame, text="Adicionar", width=80, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, command=adicionar).pack(side="left")

    def confirmar_login(self):
        nome = self.entrada_nome.get().strip().title()
        if len(nome) < 3:
            messagebox.showwarning("Aviso", "Por favor, insira um nome válido para continuar.")
            return
            
        if nome not in self.usuarios_padrao:
            self.usuarios_padrao.append(nome)
            self.salvar_usuarios()
        
        dados = {}
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
            except:
                pass
        
        dados["ultimo_usuario"] = nome
        
        try:
            with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
                json.dump(dados, f, ensure_ascii=False, indent=4)
        except:
            pass

        self.nome_colaborador = nome
        self.destroy()

# =========================================================================
# TELA 2: SISTEMA PRINCIPAL
# =========================================================================
class SistemaRecebimentoApp(ctk.CTk):
    def __init__(self, nome_colaborador):
        super().__init__()

        self.nome_colaborador = nome_colaborador
        self.title("Sistema de Recebimento de Materiais")
        self.geometry("900x650")
        self.resizable(False, False) 
        self.configure(fg_color=C_BG)
        ctk.set_appearance_mode("light")
        self.eval('tk::PlaceWindow . center')
        
        try:
            self.after(200, lambda: self.iconbitmap(resource_path("logo.ico")))
        except:
            pass
        
        self.nf_atual = None
        self.fornecedor_atual = None
        self.data_emissao_atual = ""
        self.valor_atual = ""
        self.lista_ocs_atual = []
        self.chave_atual = None
        self.pdf_b64_atual = None 
        self.texto_problema = "" 
        
        self.is_processing = False
        self.config_sistema = {}
        self.chaves_registradas = set()

        self.verificar_banco_dados() 
        self.carregar_config_e_chaves()
        self.preparar_ambiente()
        self.criar_interface()

    def carregar_config_e_chaves(self):
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    self.config_sistema = json.load(f)
            except: pass
            
        if os.path.exists(NOME_ARQUIVO):
            try:
                wb = openpyxl.load_workbook(NOME_ARQUIVO, data_only=True, read_only=True)
                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if len(row) > 5 and row[5]:
                            self.chaves_registradas.add(str(row[5]).strip())
                wb.close()
            except: pass

    def verificar_banco_dados(self):
        global NOME_ARQUIVO
        
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                    caminho_salvo = dados.get("excel_path", "")
                    if os.path.exists(caminho_salvo):
                        NOME_ARQUIVO = caminho_salvo
                        return
            except:
                pass  # Config corrompido — pede reconfiguração normalmente

        resposta = messagebox.askyesnocancel(
            "Configuração Inicial", 
            "Nenhum banco de dados encontrado ou o arquivo foi movido.\n\n"
            "SIM: Selecionar uma planilha existente.\n"
            "NÃO: Criar uma planilha nova agora.\n"
            "CANCELAR: Fechar o sistema."
        )

        if resposta is None: 
            self.destroy(); sys.exit(0)
        elif resposta is True: 
            caminho_escolhido = filedialog.askopenfilename(title="Selecione a Planilha", filetypes=[("Excel files", "*.xlsx")])
            if not caminho_escolhido: self.destroy(); sys.exit(0)
            NOME_ARQUIVO = caminho_escolhido
        else: 
            caminho_salvar = filedialog.asksaveasfilename(title="Onde deseja salvar a nova planilha?", defaultextension=".xlsx", initialfile="Recebimento_Diario.xlsx", filetypes=[("Excel files", "*.xlsx")])
            if not caminho_salvar: self.destroy(); sys.exit(0)
            NOME_ARQUIVO = caminho_salvar

        dados = {}
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
            except:
                pass
        
        dados["excel_path"] = NOME_ARQUIVO

        with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=4)

    def preparar_ambiente(self):
        global PASTA_PDFS
        self.especies_padrao = [
            "1 - Medicamento", "2 - Material Hospitalar", "3 - Ortese e Protese",
            "5 - Copa e Cozinha", "6 - Generos Alimenticios", "7 - Material de Informatica",
            "8 - Material de Obra", "9 - Material de Segurança", "10 - Material de Limpeza",
            "12 - Material de Expediente", "14 - Laboratório", "23 - Chaves/ Carimbos",
            "41 - Material Grafico", "42 - Moveis e Utensilios", "43 - Equipamento de Informatica",
            "44 - Equipamento de Comunicação", "45 - Programa de Informatica", 
            "48 - Benfeitoria de Moveis de Terceiros", "51 - Instrumentais", "55 - Material Eletrico",
            "56 - Material Hidraulico", "57 - Material Acabamento", "58 - Material Infra Estrutura",
            "59 - Material de Pintura", "60 - Material Refrigeração", "61 - Material Civil",
            "62 - Material Vidraçaria", "63 - Material Serralheria", "64 - Material Carpintaria",
            "65 - Material Marcenaria"
        ]
        self.usuarios_padrao = ["Ithalo Dias", "Nathan Barbosa", "Alex Junior"]
        
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                    PASTA_PDFS = dados.get("pasta_pdfs", "PDFs_Recebimento")
                    if "especies" in dados:
                        self.especies_padrao = dados["especies"]
                    if "usuarios" in dados:
                        self.usuarios_padrao = dados["usuarios"]
            except:
                pass

        if not os.path.exists(PASTA_PDFS):
            try: os.makedirs(PASTA_PDFS)
            except: pass

        aba_atual = obter_aba_mes_atual()
        cabecalhos = [
            "DATA REC.", "COLABORADOR", "FORNECEDOR", "NOTA FISCAL", "DATA EMISSÃO", 
            "CHAVE DE ACESSO", "ESPECIE", "QTD VOL.", "VALOR TOTAL", "HORÁRIO REC.", "NF PROBLEMA", "LINK PDF",
            "ORDEM DE COMPRA", "ENTREGA NO PRAZO", "TEMPERATURA"
        ]

        if not os.path.exists(NOME_ARQUIVO):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = aba_atual
            ws.append(cabecalhos)
            try:
                wb.save(NOME_ARQUIVO)
                wb.close()
                ajustar_colunas_excel(NOME_ARQUIVO)
            except PermissionError:
                messagebox.showerror("Erro Fatal", f"Feche a planilha '{NOME_ARQUIVO}' antes de abrir o sistema!")
                self.destroy(); sys.exit(0)
        else:
            try:
                wb = openpyxl.load_workbook(NOME_ARQUIVO)
                
                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    if ws.max_row >= 1:
                        header_row = [str(cell.value) if cell.value else "" for cell in ws[1]]
                        if "VALOR TOTAL" not in header_row and "QTD VOL." in header_row:
                            idx_qtd = header_row.index("QTD VOL.") + 1
                            ws.insert_cols(idx_qtd + 1)
                            ws.cell(row=1, column=idx_qtd + 1, value="VALOR TOTAL")
                            header_row.insert(idx_qtd, "VALOR TOTAL")
                            
                        # Add new columns if missing
                        novas_colunas = ["ORDEM DE COMPRA", "ENTREGA NO PRAZO", "TEMPERATURA"]
                        for col in novas_colunas:
                            if col not in header_row:
                                header_row.append(col)
                                ws.cell(row=1, column=len(header_row), value=col)
                            
                if aba_atual not in wb.sheetnames:
                    ws = wb.create_sheet(title=aba_atual)
                    ws.append(cabecalhos)
                
                wb.save(NOME_ARQUIVO)
                wb.close()
                ajustar_colunas_excel(NOME_ARQUIVO)
            except Exception as e:
                try: 
                    if 'wb' in locals(): wb.close()
                except: pass

    def verificar_duplicidade(self, chave_bipada):
        return str(chave_bipada).strip() in self.chaves_registradas

    def criar_interface(self):
        self.sidebar_frame = ctk.CTkFrame(self, width=220, corner_radius=0, fg_color=C_SURFACE)
        self.sidebar_frame.pack(side="left", fill="y")
        
        try:
            caminho_logo = resource_path("logo.png")
            if os.path.exists(caminho_logo):
                raw_img = Image.open(caminho_logo)
            else:
                url_logo = "https://www.unimedvr.com.br/litoral/img/logo-nova.png" 
                resposta = requests.get(url_logo, timeout=2)
                resposta.raise_for_status() 
                import io
                raw_img = Image.open(io.BytesIO(resposta.content))
            nova_largura = 160
            proporcao = (nova_largura / float(raw_img.size[0]))
            nova_altura = int((float(raw_img.size[1]) * float(proporcao)))
            
            img_logo = ctk.CTkImage(light_image=raw_img, size=(nova_largura, nova_altura))
            
            self.logo_label = ctk.CTkLabel(
                self.sidebar_frame, text="\nAlmoxarifado Litoral\n", 
                image=img_logo, compound="top", font=ctk.CTkFont(size=14, weight="bold"), text_color=C_PRIMARY
            )
        except Exception:
            self.logo_label = ctk.CTkLabel(
                self.sidebar_frame, text="[ SISTEMA OFFLINE ]\n\nAlmoxarifado Litoral\n", 
                font=ctk.CTkFont(size=12, weight="bold"), text_color=C_PRIMARY
            )
            
        self.logo_label.pack(pady=(40, 20), padx=20)
        
        self.instrucoes_label = ctk.CTkLabel(
            self.sidebar_frame, text=f"Colaborador Logado:\n{self.nome_colaborador}", 
            font=ctk.CTkFont(size=12, weight="bold"), text_color=C_TEXT_MUTED
        )
        self.instrucoes_label.pack(pady=20, padx=20)
        
        self.credito_label = ctk.CTkLabel(self.sidebar_frame, text="Nathan Santos ®", font=ctk.CTkFont(size=10), text_color=C_WATERMARK)
        self.credito_label.pack(side="bottom", pady=(0, 10))

        self.btn_reload = ctk.CTkButton(self.sidebar_frame, text="🔄 Atualizar Sistema", fg_color="transparent", text_color=C_TEXT_MUTED, hover_color="#e0e0e0", command=self.reload_sistema)
        self.btn_reload.pack(side="bottom", pady=(0, 10))

        self.btn_ajustes = ctk.CTkButton(self.sidebar_frame, text="⚙️ Ajustes", fg_color="transparent", text_color=C_TEXT_MUTED, hover_color="#e0e0e0", command=self.abrir_janela_ajustes)
        self.btn_ajustes.pack(side="bottom", pady=(0, 10))

        self.btn_abrir_excel = ctk.CTkButton(
            self.sidebar_frame, text="📊 Abrir Planilha", 
            fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, 
            command=self.abrir_planilha_direto
        )
        self.btn_abrir_excel.pack(side="bottom", pady=(0, 20), padx=20)
        
        self.main_frame = ctk.CTkFrame(self, fg_color=C_BG)
        self.main_frame.pack(side="right", fill="both", expand=True, padx=20, pady=20)

        self.tabview = ctk.CTkTabview(self.main_frame, fg_color=C_SURFACE, segmented_button_selected_color=C_PRIMARY)
        self.tabview.pack(fill="both", expand=True)
        
        self.tab_cadastro = self.tabview.add("Cadastro de Notas")
        self.tab_consulta = self.tabview.add("Consulta de Entradas")
        self.tab_relatorio = self.tabview.add("Relatórios")
        
        self.construir_aba_cadastro()
        self.construir_aba_consulta()
        self.construir_aba_relatorio()

    def abrir_janela_ajustes(self):
        pop = ctk.CTkToplevel(self)
        pop.title("Ajustes do Sistema")
        pop.geometry("500x550")
        pop.resizable(False, False)
        pop.transient(self)
        
        # Centralizar
        pop.update_idletasks()
        w = pop.winfo_width()
        h = pop.winfo_height()
        x = (pop.winfo_screenwidth() // 2) - (w // 2)
        y = (pop.winfo_screenheight() // 2) - (h // 2)
        pop.geometry(f"+{x}+{y}")
        
        ctk.CTkLabel(pop, text="Configurações e Ajustes", font=("Arial", 18, "bold"), text_color=C_PRIMARY).pack(pady=(20, 20))
        
        # Secao 1: Diretorio Excel
        frame_excel = ctk.CTkFrame(pop, fg_color=C_SURFACE, corner_radius=10, border_width=1, border_color="#e0e0e0")
        frame_excel.pack(fill="x", padx=20, pady=(0, 20))
        
        ctk.CTkLabel(frame_excel, text="Diretório da Planilha (Excel):", font=("Arial", 14, "bold"), text_color=C_TEXT).pack(anchor="w", padx=15, pady=(15, 5))
        
        self.lbl_excel_path = ctk.CTkLabel(frame_excel, text=NOME_ARQUIVO, text_color=C_TEXT_MUTED, wraplength=400, justify="left")
        self.lbl_excel_path.pack(anchor="w", padx=15, pady=(0, 10))
        
        def alterar_excel():
            global NOME_ARQUIVO
            novo_caminho = filedialog.askopenfilename(title="Mudar Planilha Alvo", filetypes=[("Excel files", "*.xlsx")])
            if novo_caminho:
                NOME_ARQUIVO = novo_caminho
                self.lbl_excel_path.configure(text=NOME_ARQUIVO)
                dados = {}
                if os.path.exists(ARQUIVO_CONFIG):
                    try:
                        with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                            dados = json.load(f)
                    except: pass
                dados["excel_path"] = NOME_ARQUIVO
                with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
                    json.dump(dados, f, ensure_ascii=False, indent=4)
                messagebox.showinfo("Sucesso", f"O sistema agora está lendo e salvando em:\n{NOME_ARQUIVO}", parent=pop)

        ctk.CTkButton(frame_excel, text="Alterar Planilha", command=alterar_excel, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, width=120).pack(anchor="e", padx=15, pady=(0, 15))
        
        # Secao 2: Especies
        frame_esp = ctk.CTkFrame(pop, fg_color=C_SURFACE, corner_radius=10, border_width=1, border_color="#e0e0e0")
        frame_esp.pack(fill="both", expand=True, padx=20, pady=(0, 20))
        
        ctk.CTkLabel(frame_esp, text="Gerenciar Espécies (Ex: 1 - Medicamento):", font=("Arial", 14, "bold"), text_color=C_TEXT).pack(anchor="w", padx=15, pady=(15, 5))
        
        self.scroll_esp = ctk.CTkScrollableFrame(frame_esp, fg_color="transparent", height=150)
        self.scroll_esp.pack(fill="both", expand=True, padx=10, pady=5)
        
        def salvar_especies_json():
            dados = {}
            if os.path.exists(ARQUIVO_CONFIG):
                try:
                    with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                        dados = json.load(f)
                except: pass
            dados["especies"] = self.especies_padrao
            with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
                json.dump(dados, f, ensure_ascii=False, indent=4)
                
            # Update main UI combos if they exist
            if hasattr(self, 'entrada_especie'):
                self.entrada_especie.configure(values=self.especies_padrao)

        def atualizar_lista_especies():
            for widget in self.scroll_esp.winfo_children():
                widget.destroy()
            for esp in self.especies_padrao:
                row = ctk.CTkFrame(self.scroll_esp, fg_color="transparent")
                row.pack(fill="x", pady=2)
                ctk.CTkLabel(row, text=esp, text_color=C_TEXT).pack(side="left", padx=5)
                btn_del = ctk.CTkButton(row, text="X", width=30, fg_color="#d9534f", hover_color="#c9302c",
                                        command=lambda e=esp: (self.especies_padrao.remove(e), salvar_especies_json(), atualizar_lista_especies()))
                btn_del.pack(side="right", padx=5)
                
        atualizar_lista_especies()
        
        add_frame_esp = ctk.CTkFrame(frame_esp, fg_color="transparent")
        add_frame_esp.pack(fill="x", padx=15, pady=(10, 15))
        
        entry_nova_esp = ctk.CTkEntry(add_frame_esp, placeholder_text="Ex: 3 - Insumos", width=200)
        entry_nova_esp.pack(side="left", padx=(0, 10), expand=True, fill="x")
        
        def adicionar_especie():
            val = entry_nova_esp.get().strip()
            if val and val not in self.especies_padrao:
                self.especies_padrao.append(val)
                salvar_especies_json()
                atualizar_lista_especies()
                entry_nova_esp.delete(0, 'end')
                
        ctk.CTkButton(add_frame_esp, text="Adicionar", width=80, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, command=adicionar_especie).pack(side="right")
        
    def abrir_configuracoes_pdf(self):
        global PASTA_PDFS
        novo_caminho = filedialog.askdirectory(title="Mudar Diretório Base de PDFs")
        if novo_caminho:
            PASTA_PDFS = novo_caminho
            dados = {}
            if os.path.exists(ARQUIVO_CONFIG):
                try:
                    with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                        dados = json.load(f)
                except: pass
            dados["pasta_pdfs"] = PASTA_PDFS
            with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
                json.dump(dados, f, ensure_ascii=False, indent=4)
            messagebox.showinfo("Sucesso", f"Os novos PDFs serão salvos em:\n{PASTA_PDFS}")

    def reload_sistema(self):
        self.preparar_ambiente()
        try:
            self.limpar_consulta()
        except:
            pass
        messagebox.showinfo("Atualização", "Sistema recarregado com as últimas atualizações da planilha!")
            
    def abrir_planilha_direto(self):
        global NOME_ARQUIVO
        if os.path.exists(NOME_ARQUIVO):
            try: os.startfile(NOME_ARQUIVO)
            except Exception as e: messagebox.showerror("Erro", f"Não foi possível abrir o arquivo.\nDetalhe: {e}")
        else:
            messagebox.showwarning("Aviso", "O arquivo Excel ainda não foi criado ou não foi encontrado.")

    def validate_temp(self, new_value):
        if new_value == "" or new_value == "-":
            return True
        if re.fullmatch(r'-?\d*[\.,]?\d*', new_value):
            return True
        return False

    def validate_oc(self, new_value):
        if new_value == "":
            return True
        return new_value.isdigit()

    # =========================================================================
    # ABA 1: CADASTRO E BOTÕES DE IMPORTAÇÃO
    # =========================================================================
    def construir_aba_cadastro(self):
        container_flex = ctk.CTkFrame(self.tab_cadastro, fg_color="transparent")
        container_flex.pack(expand=True, fill="both", padx=20, pady=10)

        form_frame = ctk.CTkFrame(container_flex, fg_color="transparent")
        form_frame.pack(expand=True) 
        
        # 1. Bipagem de Chave (Fluxo Principal Automático)
        ctk.CTkLabel(form_frame, text="Chave de Acesso Automática (44 dígitos):", text_color=C_TEXT, font=("Arial", 12, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 5))
        self.entrada_chave = ctk.CTkEntry(form_frame, width=500, placeholder_text="Bipe a nota aqui para consultar online...")
        self.entrada_chave.grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 5))
        self.entrada_chave.bind("<Return>", lambda event: self.iniciar_consulta_api())

        # 2. Inserção via Arquivos Locais (Fluxo Alternativo)
        btn_manuais_frame = ctk.CTkFrame(form_frame, fg_color="transparent")
        btn_manuais_frame.grid(row=2, column=0, columnspan=2, sticky="w", pady=(5, 20))

        ctk.CTkButton(btn_manuais_frame, text="📂 Lançar via XML", command=self.lancar_via_xml, fg_color="#e67e22", hover_color="#d35400", width=140).pack(side="left", padx=(0, 10))
        ctk.CTkButton(btn_manuais_frame, text="📄 Lançar via PDF", command=self.lancar_via_pdf, fg_color="#e67e22", hover_color="#d35400", width=140).pack(side="left")

        # 3. Finalização (Após API ou Inserção)
        ctk.CTkLabel(form_frame, text="Espécie:", text_color=C_TEXT).grid(row=3, column=0, sticky="w", pady=(0, 5))
        self.frame_especie = ctk.CTkFrame(form_frame, border_width=2, border_color="#979DA2", fg_color="transparent", corner_radius=6)
        self.frame_especie.grid(row=4, column=0, sticky="w", pady=(0, 15))
        self.entrada_especie = ctk.CTkOptionMenu(
            self.frame_especie, width=196, values=self.especies_padrao, 
            fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5",
            dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", dropdown_hover_color="#e0e0e0", corner_radius=4
        )
        self.entrada_especie.set("")
        self.entrada_especie.pack(padx=2, pady=2)
        # binding is not straightforward with OptionMenu, so we omit return binding here

        ctk.CTkLabel(form_frame, text="Qtd. Volumes:", text_color=C_TEXT).grid(row=3, column=1, sticky="w", pady=(0, 5), padx=20)
        self.entrada_volumes = ctk.CTkEntry(form_frame, width=200)
        self.entrada_volumes.grid(row=4, column=1, sticky="w", pady=(0, 15), padx=20)

        # 4. Novos Campos (OC, Prazo, Temperatura)
        ctk.CTkLabel(form_frame, text="Ordem(s) de Compra:", text_color=C_TEXT).grid(row=5, column=0, sticky="w", pady=(0, 5))
        
        self.frame_oc = ctk.CTkFrame(form_frame, fg_color="transparent")
        self.frame_oc.grid(row=6, column=0, sticky="w", pady=(0, 15))
        
        vcmd_oc = (self.register(self.validate_oc), '%P')
        self.entrada_oc = ctk.CTkEntry(self.frame_oc, width=120, placeholder_text="Opcional", validate="key", validatecommand=vcmd_oc)
        self.entrada_oc.pack(side="left")
        
        def adicionar_oc_auto():
            nova = self.entrada_oc.get().strip()
            if nova:
                if not hasattr(self, 'lista_ocs_atual'): self.lista_ocs_atual = []
                self.lista_ocs_atual.append(nova)
                self.entrada_oc.delete(0, 'end')
                self.lbl_ocs_auto.configure(text=f"OCs: {', '.join(self.lista_ocs_atual)}")
        self.entrada_oc.bind("<Return>", lambda e: adicionar_oc_auto())
        
        ctk.CTkButton(self.frame_oc, text="+", width=30, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, command=adicionar_oc_auto).pack(side="left", padx=(5, 0))
        
        def limpar_oc_auto():
            if hasattr(self, 'lista_ocs_atual'): self.lista_ocs_atual.clear()
            self.lbl_ocs_auto.configure(text="OCs: Nenhuma")
        ctk.CTkButton(self.frame_oc, text="🗑", width=30, fg_color="#d9534f", hover_color="#c9302c", command=limpar_oc_auto).pack(side="left", padx=(5, 0))
        
        self.lbl_ocs_auto = ctk.CTkLabel(form_frame, text="OCs: Nenhuma", text_color=C_TEXT_MUTED, font=("Arial", 11))
        self.lbl_ocs_auto.grid(row=7, column=0, sticky="w", pady=(0, 5))

        ctk.CTkLabel(form_frame, text="Entrega no prazo?:", text_color=C_TEXT).grid(row=5, column=1, sticky="w", pady=(0, 5), padx=20)
        self.entrada_prazo = ctk.CTkOptionMenu(
            form_frame, width=200, values=["Antecipado", "Sim", "Não"], 
            fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5",
            dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", dropdown_hover_color="#e0e0e0", corner_radius=4
        )
        self.entrada_prazo.grid(row=6, column=1, sticky="w", pady=(0, 15), padx=20)

        temp_frame = ctk.CTkFrame(form_frame, fg_color="transparent")
        temp_frame.grid(row=8, column=0, columnspan=2, sticky="w", pady=(0, 15))

        ctk.CTkLabel(temp_frame, text="Temperatura adequada?:", text_color=C_TEXT).pack(side="left", padx=(0, 10))
        
        vcmd_temp = (self.register(self.validate_temp), '%P')
        self.entrada_temp_valor = ctk.CTkEntry(temp_frame, width=100, placeholder_text="Ex: -12", validate="key", validatecommand=vcmd_temp)
        
        def on_temp_change(choice):
            if choice == "Sim":
                self.entrada_temp_valor.pack(side="left", padx=(10, 0))
            else:
                self.entrada_temp_valor.pack_forget()
                self.entrada_temp_valor.delete(0, 'end')

        self.entrada_temp = ctk.CTkOptionMenu(
            temp_frame, width=150, values=["Não se aplica", "Sim", "Não"], command=on_temp_change, 
            fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5",
            dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", dropdown_hover_color="#e0e0e0", corner_radius=4
        )
        self.entrada_temp.pack(side="left")

        def toggle_problema():
            if self.check_problema.get() == 1:
                dialog = ctk.CTkInputDialog(text="Qual é o problema desta nota?", title="Relatar Problema")
                resposta = dialog.get_input()
                if resposta:
                    self.texto_problema = resposta.upper()
                else:
                    self.check_problema.deselect()
                    self.texto_problema = ""
            else:
                self.texto_problema = ""

        self.check_problema = ctk.CTkCheckBox(
            form_frame, text="Sinalizar Nota com Problema", 
            text_color=C_TEXT, fg_color="#d9534f", hover_color="#c9302c", command=toggle_problema
        )
        self.check_problema.grid(row=9, column=0, columnspan=2, pady=(10, 0))

        self.btn_registrar = ctk.CTkButton(
            form_frame, text="✅ Registrar Entrada", command=self.salvar_registro_excel,
            fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, font=("Arial", 16, "bold"), 
            state="disabled", width=500, height=45, corner_radius=8
        )
        self.btn_registrar.grid(row=10, column=0, columnspan=2, pady=(20, 30))

        self.log_box = ctk.CTkTextbox(container_flex, height=100, fg_color=C_BG, text_color=C_TEXT)
        self.log_box.pack(fill="x", side="bottom")
        self.log_box.insert("0.0", "Sistema pronto. Aguardando bipe da nota...\n")
        self.log_box.configure(state="disabled")

    def adicionar_log(self, mensagem):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"{datetime.now().strftime('%H:%M:%S')} - {mensagem}\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    # --- FLUXO DE BOTÕES MANUAIS NA TELA PRINCIPAL ---
    def lancar_via_xml(self):
        caminho_xml = filedialog.askopenfilename(title="Selecione o arquivo XML", filetypes=[("Arquivos XML", "*.xml")])
        if not caminho_xml: return
        
        try:
            tree = ET.parse(caminho_xml)
            root = tree.getroot()
            chave_xml, nf_xml, fornecedor_xml, qvol_xml, data_emi_xml, valor_xml = "", "", "", "", "", ""
            
            for elem in root.iter():
                tag_limpa = elem.tag.split('}')[-1]
                if tag_limpa == 'chNFe' and chave_xml == "": chave_xml = elem.text
                if tag_limpa == 'nNF' and nf_xml == "": nf_xml = elem.text
                if tag_limpa == 'dhEmi' and data_emi_xml == "":
                    try: data_emi_xml = datetime.strptime(elem.text.split('T')[0], "%Y-%m-%d").strftime("%d/%m/%y")
                    except: data_emi_xml = str(elem.text)[:10]
                if tag_limpa == 'emit' and fornecedor_xml == "":
                    for filho in elem:
                        if filho.tag.split('}')[-1] == 'xNome':
                            fornecedor_xml = filho.text
                            break
                if tag_limpa == 'qVol' and qvol_xml == "": qvol_xml = elem.text
                if tag_limpa == 'vNF' and valor_xml == "": valor_xml = elem.text

            if chave_xml and self.verificar_duplicidade(chave_xml):
                messagebox.showerror("Nota Duplicada", f"A chave extraída deste XML já consta na planilha de Recebimento!")
                return

            self.pdf_b64_atual = None
            def converter_xml_em_pdf():
                try:
                    with open(caminho_xml, 'rb') as f:
                        resp = requests.post('https://consultadanfe.com/api/v1/danfe', files={'xml': f}, timeout=15)
                    if resp.status_code == 200:
                        self.pdf_b64_atual = resp.json().get('pdf_base64')
                except: pass
                finally: self.is_processing = False
            threading.Thread(target=converter_xml_em_pdf).start()
            
            self.adicionar_log("XML lido com sucesso. Confirme os dados.")
            self.abrir_popup_manual(chave=chave_xml, nf=nf_xml, fornecedor=fornecedor_xml, data_emissao=data_emi_xml, qvol=qvol_xml, valor=valor_xml)
        except Exception as e:
            messagebox.showerror("Erro de Leitura", f"Arquivo XML inválido ou corrompido.\n{e}")

    def lancar_via_pdf(self):
        caminho_pdf = filedialog.askopenfilename(title="Selecione o arquivo PDF", filetypes=[("Arquivos PDF", "*.pdf")])
        if not caminho_pdf: return
        
        self.adicionar_log("📄 PDF selecionado. Processando em segundo plano...")
        self.btn_registrar.configure(state="disabled")
        self.is_processing = True

        def processar_pdf_em_thread():
            try:
                import PyPDF2

                with open(caminho_pdf, "rb") as f:
                    self.pdf_b64_atual = base64.b64encode(f.read()).decode('utf-8')
                
                texto_pdf = ""
                try:
                    with open(caminho_pdf, "rb") as f:
                        leitor = PyPDF2.PdfReader(f)
                        for pagina in leitor.pages:
                            texto_extraido = pagina.extract_text()
                            if texto_extraido:
                                texto_pdf += texto_extraido + "\n"
                except: pass
                
                chave = ""
                nf = ""
                fornecedor = ""
                data_emi = ""
                valor = ""
                
                chave_match = re.search(r'\b(?:\d[\s\.\-]*){44}\b', texto_pdf)
                if chave_match:
                    chave = re.sub(r'[\s\.\-]', '', chave_match.group())
                    try: nf = str(int(chave[25:34]))
                    except: pass
                    
                if not nf:
                    nf_match = re.search(r'N[\s]*[º°\.]?[\s]*([0-9\.]+)', texto_pdf, re.IGNORECASE)
                    if nf_match:
                        try: nf = str(int(nf_match.group(1).replace('.', '')))
                        except: pass
                    
                data_match = re.search(r'DATA DA EMISSÃO\s*\n\s*(\d{2}/\d{2}/\d{4})', texto_pdf)
                if data_match:
                    data_emi_str = data_match.group(1)[:10]
                    data_emi = datetime.strptime(data_emi_str, "%d/%m/%Y").strftime("%d/%m/%y")
                elif re.search(r'(\d{2}/\d{2}/\d{4})', texto_pdf):
                    data_emi_str = re.search(r'(\d{2}/\d{2}/\d{4})', texto_pdf).group(1)[:10]
                    data_emi = datetime.strptime(data_emi_str, "%d/%m/%Y").strftime("%d/%m/%y")
                    
                valor_match = re.search(r'VALOR TOTAL(?: DA NOTA)?[\s\S]{0,80}?R?\$?[\s]*([0-9\.]+,\d{2})', texto_pdf, re.IGNORECASE)
                if valor_match:
                    valor = valor_match.group(1).strip()
                if not valor:
                    valor_match = re.search(r'V\.? TOTAL[\s\S]{0,80}?R?\$?[\s]*([0-9\.]+,\d{2})', texto_pdf, re.IGNORECASE)
                    if valor_match: valor = valor_match.group(1).strip()

                forn_match = re.search(r'(?:NOME\s*/\s*RAZÃO\s*SOCIAL|IDENTIFICAÇÃO\s*DO\s*EMITENTE|EMITENTE)\s*\n\s*([A-Z0-9\-\.\s&]{5,60})\b', texto_pdf, re.IGNORECASE)
                if forn_match:
                    fornecedor = forn_match.group(1).strip()
                
                if not fornecedor:
                    linhas = [L.strip() for L in texto_pdf.split('\n') if L.strip()]
                    for L in linhas[:6]:
                        if L.isupper() and len(L) > 5 and "DANFE" not in L and "DOCUMENTO" not in L and "NOTA FISCAL" not in L:
                            fornecedor = L
                            break
                
                self.after(0, lambda: self.abrir_popup_manual(chave=chave, nf=nf, fornecedor=fornecedor, data_emissao=data_emi, valor=valor))
            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Erro", f"Falha ao processar o arquivo PDF: {e}"))
            finally:
                self.is_processing = False

        threading.Thread(target=processar_pdf_em_thread, daemon=True).start()

    # --- FLUXO DE API NORMAL ---
    def iniciar_consulta_api(self):
        if self.is_processing: return
        chave = self.entrada_chave.get().replace(" ", "").strip()
        if len(chave) != 44 or not chave.isdigit():
            messagebox.showwarning("Chave Inválida", "A chave deve conter exatamente 44 números.")
            self.entrada_chave.delete(0, 'end')
            return
        if self.verificar_duplicidade(chave):
            messagebox.showerror("Nota Duplicada", "ATENÇÃO! Esta Nota Fiscal já foi recebida anteriormente.")
            self.entrada_chave.delete(0, 'end')
            return

        self.is_processing = True
        self.entrada_chave.configure(state="disabled")
        self.adicionar_log("Buscando dados da NF na Sefaz...")
        threading.Thread(target=self.thread_consultar_api, args=(chave,), daemon=True).start()

    def thread_consultar_api(self, chave):
        try:
            resp = requests.post('https://consultadanfe.com/api/v1/consulta', json={'chave': chave}, timeout=12)
            if resp.status_code == 200:
                data = resp.json()
                xml_b64 = data.get('xml_base64')
                pdf_b64 = data.get('pdf_base64') 
                
                if not xml_b64:
                    self.after(0, self.perguntar_preenchimento_manual, chave, "A SEFAZ não retornou o XML desta nota.")
                    return
                    
                xml_string = base64.b64decode(xml_b64).decode('utf-8')
                root = ET.fromstring(xml_string)
                
                nf, fornecedor, qvol, data_emissao, valor = "S/N", "Desconhecido", "", "", ""
                for elem in root.iter():
                    tag_limpa = elem.tag.split('}')[-1]
                    if tag_limpa == 'nNF' and nf == "S/N": nf = elem.text
                    if tag_limpa == 'dhEmi' and data_emissao == "":
                        try: data_emissao = datetime.strptime(elem.text.split('T')[0], "%Y-%m-%d").strftime("%d/%m/%y")
                        except: data_emissao = str(elem.text)[:10]
                    if tag_limpa == 'emit' and fornecedor == "Desconhecido":
                        for filho in elem:
                            if filho.tag.split('}')[-1] == 'xNome':
                                fornecedor = filho.text
                                break
                    if tag_limpa == 'qVol' and qvol == "": qvol = elem.text
                    if tag_limpa == 'vNF' and valor == "": valor = elem.text
                
                self.after(0, self.preparar_salvamento, chave, nf, fornecedor, qvol, valor, data_emissao, pdf_b64)
            else:
                erro_msg = f"A API retornou erro. Status: {resp.status_code}"
                try:
                    erro_json = resp.json()
                    for key in ["error", "message", "msg", "detalhes"]:
                        if key in erro_json and erro_json[key]:
                            erro_msg = f"API ({resp.status_code}): {erro_json[key]}"
                            break
                except:
                    pass
                self.after(0, self.perguntar_preenchimento_manual, chave, erro_msg)
        except Exception:
            self.after(0, self.perguntar_preenchimento_manual, chave, f"Falha de Conexão com a Internet ou API.")
        finally:
            self.is_processing = False

    def perguntar_preenchimento_manual(self, chave, motivo):
        self.adicionar_log(f"Falha na API: {motivo}")
        resposta = messagebox.askyesno("Consulta Falhou", f"{motivo}\n\nDeseja cadastrar os dados desta nota manualmente agora?")
        if resposta: self.abrir_popup_manual(chave=chave)
        else:
            self.adicionar_log("Cadastro manual cancelado pelo usuário.")
            self.entrada_chave.configure(state="normal")
            self.entrada_chave.delete(0, 'end')
            self.entrada_chave.focus()

    # --- SUPREMA JANELA DE CADASTRO MANUAL ---
    def abrir_popup_manual(self, chave="", nf="", fornecedor="", data_emissao="", qvol="", valor=""):
        janela_popup = ctk.CTkToplevel(self)
        janela_popup.title("Cadastro Completo da Nota")
        janela_popup.geometry("480x700")
        janela_popup.resizable(False, False)
        janela_popup.grab_set() 
        
        janela_popup.update_idletasks()
        x = self.winfo_x() + (self.winfo_width() // 2) - (480 // 2)
        y = self.winfo_y() + (self.winfo_height() // 2) - (700 // 2)
        janela_popup.geometry(f"+{x}+{y}")
        
        popup = ctk.CTkScrollableFrame(janela_popup, fg_color="transparent")
        popup.pack(fill="both", expand=True)

        ctk.CTkLabel(popup, text="Preenchimento Manual de Nota", font=("Arial", 16, "bold"), text_color=C_PRIMARY).pack(pady=(20, 15))

        ctk.CTkLabel(popup, text="Chave de Acesso (44 dígitos):").pack(anchor="w", padx=50)
        entry_chave_popup = ctk.CTkEntry(popup, width=350)
        entry_chave_popup.pack(padx=50, pady=(0, 5))
        if chave: entry_chave_popup.insert(0, chave)

        ctk.CTkLabel(popup, text="Fornecedor:").pack(anchor="w", padx=50)
        entry_fornecedor = ctk.CTkEntry(popup, width=350)
        entry_fornecedor.pack(padx=50, pady=(0, 5))
        if fornecedor: entry_fornecedor.insert(0, fornecedor)

        ctk.CTkLabel(popup, text="Nota Fiscal:").pack(anchor="w", padx=50)
        entry_nf = ctk.CTkEntry(popup, width=350)
        entry_nf.pack(padx=50, pady=(0, 5))
        if nf: entry_nf.insert(0, nf)

        ctk.CTkLabel(popup, text="Data Emissão (DD/MM/AA):").pack(anchor="w", padx=50)
        entry_emissao = ctk.CTkEntry(popup, width=350)
        entry_emissao.pack(padx=50, pady=(0, 5))
        if data_emissao: entry_emissao.insert(0, data_emissao)

        ctk.CTkLabel(popup, text="Espécie:").pack(anchor="w", padx=50)
        frame_especie_popup = ctk.CTkFrame(popup, border_width=2, border_color="#979DA2", fg_color="transparent", corner_radius=6)
        frame_especie_popup.pack(padx=50, pady=(0, 5))
        entry_especie = ctk.CTkOptionMenu(
            frame_especie_popup, width=346, values=self.especies_padrao, 
            fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5",
            dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", dropdown_hover_color="#e0e0e0", corner_radius=4
        )
        entry_especie.set("")
        entry_especie.pack(padx=2, pady=2)

        ctk.CTkLabel(popup, text="Qtd. Volumes:").pack(anchor="w", padx=50)
        entry_volumes = ctk.CTkEntry(popup, width=350)
        entry_volumes.pack(padx=50, pady=(0, 5))
        if qvol: entry_volumes.insert(0, qvol)

        ctk.CTkLabel(popup, text="Valor Total (R$):").pack(anchor="w", padx=50)
        entry_valor = ctk.CTkEntry(popup, width=350)
        entry_valor.pack(padx=50, pady=(0, 15))
        if valor: entry_valor.insert(0, valor)

        ctk.CTkLabel(popup, text="Ordem(s) de Compra:").pack(anchor="w", padx=50)
        frame_oc_popup = ctk.CTkFrame(popup, fg_color="transparent")
        frame_oc_popup.pack(padx=50, pady=(0, 5), anchor="w")
        
        vcmd_oc_popup = (janela_popup.register(self.validate_oc), '%P')
        entry_oc = ctk.CTkEntry(frame_oc_popup, width=270, placeholder_text="Opcional", validate="key", validatecommand=vcmd_oc_popup)
        entry_oc.pack(side="left")
        
        lista_ocs_popup = []
        
        def adicionar_oc_popup():
            nova = entry_oc.get().strip()
            if nova:
                lista_ocs_popup.append(nova)
                entry_oc.delete(0, 'end')
                lbl_ocs_popup.configure(text=f"OCs: {', '.join(lista_ocs_popup)}")
        entry_oc.bind("<Return>", lambda e: adicionar_oc_popup())
        
        ctk.CTkButton(frame_oc_popup, text="+", width=30, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, command=adicionar_oc_popup).pack(side="left", padx=(5, 0))
        
        def limpar_oc_popup():
            lista_ocs_popup.clear()
            lbl_ocs_popup.configure(text="OCs: Nenhuma")
        ctk.CTkButton(frame_oc_popup, text="🗑", width=30, fg_color="#d9534f", hover_color="#c9302c", command=limpar_oc_popup).pack(side="left", padx=(5, 0))
        
        lbl_ocs_popup = ctk.CTkLabel(popup, text="OCs: Nenhuma", text_color=C_TEXT_MUTED, font=("Arial", 11))
        lbl_ocs_popup.pack(padx=50, pady=(0, 5), anchor="w")

        ctk.CTkLabel(popup, text="Entrega no prazo?:").pack(anchor="w", padx=50)
        entry_prazo = ctk.CTkOptionMenu(
            popup, width=350, values=["Antecipado", "Sim", "Não"], 
            fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5",
            dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", dropdown_hover_color="#e0e0e0", corner_radius=4
        )
        entry_prazo.pack(padx=50, pady=(0, 5))

        temp_frame_popup = ctk.CTkFrame(popup, fg_color="transparent")
        temp_frame_popup.pack(padx=50, pady=(0, 5), anchor="w")
        ctk.CTkLabel(temp_frame_popup, text="Temperatura adequada?:").pack(side="left", padx=(0, 10))
        
        vcmd_temp_popup = (janela_popup.register(self.validate_temp), '%P')
        entry_temp_valor = ctk.CTkEntry(temp_frame_popup, width=100, placeholder_text="Ex: -12", validate="key", validatecommand=vcmd_temp_popup)
        def on_temp_change_popup(choice):
            if choice == "Sim": entry_temp_valor.pack(side="left", padx=(10, 0))
            else: entry_temp_valor.pack_forget(); entry_temp_valor.delete(0, 'end')
            
        entry_temp = ctk.CTkOptionMenu(
            temp_frame_popup, width=150, values=["Não se aplica", "Sim", "Não"], command=on_temp_change_popup, 
            fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5",
            dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", dropdown_hover_color="#e0e0e0", corner_radius=4
        )
        entry_temp.pack(side="left")

        def toggle_problema_popup():
            if check_problema_popup.get() == 1:
                dialog = ctk.CTkInputDialog(text="Qual é o problema desta nota?", title="Relatar Problema")
                resposta = dialog.get_input()
                if resposta: self.texto_problema = resposta.upper()
                else: check_problema_popup.deselect(); self.texto_problema = ""
            else: self.texto_problema = ""

        check_problema_popup = ctk.CTkCheckBox(
            popup, text="Sinalizar Nota com Problema", 
            text_color=C_TEXT, fg_color="#d9534f", hover_color="#c9302c", command=toggle_problema_popup
        )
        check_problema_popup.pack(pady=(0, 15))

        def confirmar_manual(event=None):
            c_text = entry_chave_popup.get().replace(" ", "").strip()
            f_text = entry_fornecedor.get().strip().title()
            n_text = entry_nf.get().strip()
            emi_text = entry_emissao.get().strip()
            e_text = entry_especie.get().strip()
            v_text = entry_volumes.get().strip()
            oc_text = ", ".join(lista_ocs_popup) if lista_ocs_popup else entry_oc.get().strip()
            prazo_text = entry_prazo.get().strip()
            temp_text = entry_temp.get().strip()
            temp_valor_text = entry_temp_valor.get().strip()
            
            val_raw = entry_valor.get().replace("R$", "").strip()
            if "," in val_raw and "." in val_raw:
                val_text = val_raw.replace(".", "").replace(",", ".")
            elif "," in val_raw:
                val_text = val_raw.replace(",", ".")
            else:
                val_text = val_raw
            
            if len(c_text) != 44 or not c_text.isdigit():
                messagebox.showwarning("Aviso", "A chave de acesso deve conter 44 números.")
                return
            if not f_text or not n_text or not emi_text or not v_text or not val_text:
                messagebox.showwarning("Aviso", "Preencha todos os campos obrigatórios (Fornecedor, NF, Emissão, Volumes, Valor).")
                return
            if not e_text or e_text == "Selecione..." or e_text == "":
                messagebox.showwarning("Aviso", "Selecione uma Espécie válida.")
                return
            if not v_text.isdigit() or int(v_text) <= 0:
                messagebox.showwarning("Dados Inválidos", "O campo 'Qtd. Volumes' deve conter um número maior que zero.", parent=popup)
                return
            try:
                float(val_text)
            except ValueError:
                messagebox.showwarning("Dados Inválidos", "O campo 'Valor Total' deve ser um número válido.", parent=popup)
                return
                
            if self.verificar_duplicidade(c_text):
                messagebox.showerror("Duplicidade", "ATENÇÃO! Esta chave já foi registrada no sistema.", parent=popup)
                return
                
            self.adicionar_log("Dados confirmados.")
            self.chave_atual = c_text
            self.nf_atual = n_text
            self.fornecedor_atual = f_text
            self.data_emissao_atual = emi_text
            self.valor_atual = val_text
            
            self.entrada_especie.set(e_text)
            self.entrada_volumes.delete(0, 'end'); self.entrada_volumes.insert(0, v_text)
            
            if hasattr(self, 'lista_ocs_atual'):
                self.lista_ocs_atual.clear()
            self.entrada_oc.delete(0, 'end'); self.entrada_oc.insert(0, oc_text)
            self.entrada_prazo.set(prazo_text if prazo_text else "Antecipado")
            
            # Forçar disparo do evento da UI principal para exibir o temp_valor se necessário
            self.entrada_temp.set(temp_text if temp_text else "Não se aplica")
            if temp_text == "Sim":
                self.entrada_temp_valor.pack(side="left", padx=(10, 0))
                self.entrada_temp_valor.delete(0, 'end'); self.entrada_temp_valor.insert(0, temp_valor_text)
            else:
                self.entrada_temp_valor.pack_forget()
                self.entrada_temp_valor.delete(0, 'end')
            
            if check_problema_popup.get() == 1: self.check_problema.select()
            else: self.check_problema.deselect()
                
            self.salvar_registro_excel()
            janela_popup.destroy()

        entry_chave_popup.bind("<Return>", lambda e: entry_fornecedor.focus())
        entry_fornecedor.bind("<Return>", lambda e: entry_nf.focus())
        entry_nf.bind("<Return>", lambda e: entry_emissao.focus())
        entry_emissao.bind("<Return>", lambda e: entry_volumes.focus())
        entry_volumes.bind("<Return>", lambda e: entry_valor.focus())
        entry_valor.bind("<Return>", confirmar_manual)

        def ao_fechar_popup():
            """Garante que fechar o popup pelo X reseta o estado do formulário corretamente."""
            self.chave_atual = None
            self.nf_atual = None
            self.fornecedor_atual = None
            self.data_emissao_atual = ""
            self.valor_atual = ""
            self.pdf_b64_atual = None
            self.btn_registrar.configure(state="disabled")
            self.entrada_chave.configure(state="normal")
            self.entrada_chave.delete(0, 'end')
            self.entrada_chave.focus()
            janela_popup.destroy()

        janela_popup.protocol("WM_DELETE_WINDOW", ao_fechar_popup)

        ctk.CTkButton(
            popup, text="✅ Salvar e Registrar", command=confirmar_manual, 
            fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, width=250, height=45, 
            font=("Arial", 15, "bold"), corner_radius=8
        ).pack(pady=(10, 20))
        if not chave: entry_chave_popup.focus()
        else: entry_volumes.focus()

    def preparar_salvamento(self, chave, nf, fornecedor, qvol, valor, data_emissao, pdf_b64):
        self.chave_atual = chave
        self.nf_atual = nf
        self.fornecedor_atual = fornecedor
        self.data_emissao_atual = data_emissao
        self.pdf_b64_atual = pdf_b64
        self.valor_atual = valor
        
        self.entrada_volumes.delete(0, 'end')
        if qvol:
            self.entrada_volumes.insert(0, qvol)
            self.adicionar_log(f"NF {nf} pronta! Volumes automáticos detectados.")
        else:
            self.adicionar_log(f"NF {nf} pronta! Por favor, confirme a Espécie e Volumes.")

        self.btn_registrar.configure(state="normal")

    def salvar_registro_excel(self):
        if not self.chave_atual: return
        especie = self.entrada_especie.get().strip()
        volumes = self.entrada_volumes.get().strip()
        
        if hasattr(self, 'lista_ocs_atual') and self.lista_ocs_atual:
            oc = ", ".join(self.lista_ocs_atual)
        else:
            oc = self.entrada_oc.get().strip()
            
        prazo = self.entrada_prazo.get().strip()
        
        temp_val = self.entrada_temp.get().strip()
        if temp_val == "Sim":
            v = self.entrada_temp_valor.get().strip()
            temp = f"{temp_val} ({v})" if v else temp_val
        else:
            temp = temp_val

        if not especie or especie == "Selecione..." or especie == "" or not volumes:
            messagebox.showwarning("Aviso", "Preencha a Espécie e Volumes corretamente antes de salvar.")
            return

        agora = datetime.now()
        data_atual = agora.strftime("%d/%m/%y")
        hora_atual = agora.strftime("%H:%M")
        aba_atual = obter_aba_mes_atual()
        
        caminho_hiperlink = ""
        if self.pdf_b64_atual:
            try:
                b64_limpo = self.pdf_b64_atual
                if "base64," in b64_limpo: b64_limpo = b64_limpo.split("base64,")[1]
                nome_pdf = f"NF_{self.nf_atual}_{self.chave_atual[:10]}.pdf"
                
                mes_nome = MESES[agora.month - 1]
                pasta_mes = os.path.join(PASTA_PDFS, mes_nome)
                if not os.path.exists(pasta_mes):
                    os.makedirs(pasta_mes)
                caminho_absoluto = os.path.abspath(os.path.join(pasta_mes, nome_pdf))
                
                with open(caminho_absoluto, "wb") as f:
                    f.write(base64.b64decode(b64_limpo))
                caminho_relativo = f'.\\{os.path.basename(PASTA_PDFS)}\\{mes_nome}\\{nome_pdf}'
                caminho_hiperlink = f'=HYPERLINK("{caminho_relativo}", "Abrir PDF")'
            except Exception as e:
                self.adicionar_log(f"Aviso: Não foi possível gerar o PDF: {e}")

        try:
            wb = openpyxl.load_workbook(NOME_ARQUIVO)
            if aba_atual not in wb.sheetnames:
                ws = wb.create_sheet(title=aba_atual)
                ws.append(["DATA REC.", "COLABORADOR", "FORNECEDOR", "NOTA FISCAL", "DATA EMISSÃO", "CHAVE DE ACESSO", "ESPECIE", "QTD VOL.", "VALOR TOTAL", "HORÁRIO REC.", "NF PROBLEMA", "LINK PDF", "ORDEM DE COMPRA", "ENTREGA NO PRAZO", "TEMPERATURA"])
            else:
                ws = wb[aba_atual]
            
            status_problema = self.texto_problema if self.check_problema.get() == 1 or self.texto_problema else ""
            nova_linha = [data_atual, self.nome_colaborador, self.fornecedor_atual, self.nf_atual, self.data_emissao_atual, self.chave_atual, especie, volumes, self.valor_atual, hora_atual, status_problema, caminho_hiperlink, oc, prazo, temp]
            ws.append(nova_linha)
            
            salvo = False
            while not salvo:
                try: 
                    wb.save(NOME_ARQUIVO)
                    salvo = True
                except PermissionError:
                    resp = messagebox.askretrycancel("Erro de Permissão", f"A planilha '{NOME_ARQUIVO}' está aberta em outro programa.\n\nFeche a planilha e clique em 'Repetir'.\nSe clicar em 'Cancelar', esta nota NÃO será salva!", parent=self)
                    if not resp:
                        wb.close()
                        return
            
            wb.close()
            ajustar_colunas_excel(NOME_ARQUIVO, aba_especifica=aba_atual)
            
            if self.chave_atual not in self.chaves_registradas:
                self.chaves_registradas.add(self.chave_atual)
            
            self.adicionar_log(f"✅ Sucesso! NF {self.nf_atual} armazenada na aba '{aba_atual}'.")
            messagebox.showinfo("Sucesso", f"A Nota Fiscal {self.nf_atual} foi registrada com sucesso!")
            
            self.chave_atual = None; self.nf_atual = None; self.fornecedor_atual = None; self.pdf_b64_atual = None; self.data_emissao_atual = ""; self.texto_problema = ""; self.valor_atual = ""
            self.entrada_chave.configure(state="normal")
            self.entrada_chave.delete(0, 'end'); self.entrada_volumes.delete(0, 'end'); self.entrada_especie.set("")
            self.entrada_oc.delete(0, 'end'); self.entrada_prazo.set("Antecipado"); self.entrada_temp.set("Não se aplica")
            self.entrada_temp_valor.delete(0, 'end'); self.entrada_temp_valor.pack_forget()
            if hasattr(self, 'lista_ocs_atual'): self.lista_ocs_atual.clear()
            if hasattr(self, 'lbl_ocs_auto'): self.lbl_ocs_auto.configure(text="OCs: Nenhuma")
            self.check_problema.deselect() 
            self.btn_registrar.configure(state="disabled")
            self.entrada_chave.focus()
            
        except Exception as e:
            messagebox.showerror("Erro Crítico", f"Falha ao salvar no Excel: {e}")

    # =========================================================================
    # ABA 2: CONSULTA (CARDS VISUAIS MODERNOS)
    # =========================================================================
    def construir_aba_consulta(self):
        container_flex = ctk.CTkFrame(self.tab_consulta, fg_color="transparent")
        container_flex.pack(expand=True, fill="both", padx=20, pady=10)

        search_frame = ctk.CTkFrame(container_flex, fg_color="transparent")
        search_frame.pack(fill="x", pady=(10, 20))
        search_frame.columnconfigure(1, weight=1)

        ctk.CTkLabel(search_frame, text="Pesquisar por:", text_color=C_TEXT).grid(row=0, column=0, sticky="w", padx=(0, 10))
        self.modo_pesquisa = ctk.CTkOptionMenu(
            search_frame, values=["Chave de Acesso", "Fornecedor", "Colaborador", "Data Recebimento", "Data Emissão", "Ordem de Compra"],
            fg_color=C_PRIMARY, button_color=C_PRIMARY_HOVER, button_hover_color="#004d2c", width=145, command=self.trocar_campo_busca
        )
        self.modo_pesquisa.grid(row=1, column=0, pady=(5, 0), padx=(0, 10))

        self.entrada_pesquisa = ctk.CTkEntry(search_frame)
        self.entrada_pesquisa.grid(row=1, column=1, sticky="ew", pady=(5, 0), padx=(0, 10))
        self.entrada_pesquisa.bind("<Return>", lambda event: self.realizar_consulta())

        self.entrada_data = DateEntry(search_frame, width=15, background=C_PRIMARY, foreground='white', borderwidth=2, date_pattern='dd/mm/yy')
        self.entrada_data.grid_remove()
        
        self.frame_colaborador = ctk.CTkFrame(search_frame, border_width=2, border_color="#979DA2", fg_color="transparent", corner_radius=6)
        self.entrada_colaborador = ctk.CTkOptionMenu(self.frame_colaborador, values=self.usuarios_padrao, fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5", dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", corner_radius=4)
        self.entrada_colaborador.pack(padx=2, pady=2, fill="both", expand=True)
        self.frame_colaborador.grid_remove()

        action_frame = ctk.CTkFrame(search_frame, fg_color="transparent")
        action_frame.grid(row=1, column=2, sticky="e", pady=(5, 0))

        ctk.CTkButton(action_frame, text="Buscar", width=90, command=self.realizar_consulta, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER).pack(side="left", padx=5)
        ctk.CTkButton(action_frame, text="Limpar", width=90, command=self.limpar_consulta, fg_color=C_TEXT_MUTED, hover_color="#555555").pack(side="left", padx=5)
        ctk.CTkButton(action_frame, text="⚙️ Dir. PDFs", width=90, fg_color="transparent", border_width=1, border_color="#ccc", text_color=C_TEXT_MUTED, hover_color="#e0e0e0", command=self.abrir_configuracoes_pdf).pack(side="left", padx=5)

        self.resultados_frame = ctk.CTkScrollableFrame(container_flex, fg_color=C_BG)
        self.resultados_frame.pack(fill="both", expand=True)
        self.lbl_placeholder = ctk.CTkLabel(self.resultados_frame, text="Escolha um modo de pesquisa, digite o termo e aperte Enter.", text_color=C_TEXT_MUTED, font=("Arial", 14))
        self.lbl_placeholder.pack(pady=20)

    def trocar_campo_busca(self, modo_selecionado):
        self.entrada_pesquisa.grid_remove()
        self.entrada_data.grid_remove()
        self.frame_colaborador.grid_remove()
        
        if modo_selecionado in ["Data Recebimento", "Data Emissão"]:
            self.entrada_data.grid(row=1, column=1, sticky="w", pady=(5, 0), padx=(0, 10)) 
        elif modo_selecionado == "Colaborador":
            self.frame_colaborador.grid(row=1, column=1, sticky="ew", pady=(5, 0), padx=(0, 10))
        else:
            self.entrada_pesquisa.grid(row=1, column=1, sticky="ew", pady=(5, 0), padx=(0, 10))

    def limpar_consulta(self):
        self.entrada_pesquisa.delete(0, 'end')
        for widget in self.resultados_frame.winfo_children(): widget.destroy()
        self.lbl_placeholder = ctk.CTkLabel(self.resultados_frame, text="Escolha um modo de pesquisa, digite o termo e aperte Enter.", text_color=C_TEXT_MUTED, font=("Arial", 14))
        self.lbl_placeholder.pack(pady=20)
        if self.modo_pesquisa.get() not in ["Data Recebimento", "Data Emissão", "Colaborador"]: self.entrada_pesquisa.focus()

    def realizar_consulta(self):
        modo = self.modo_pesquisa.get()
        if modo in ["Data Recebimento", "Data Emissão"]: termo = self.entrada_data.get().strip().lower()
        elif modo == "Colaborador": termo = self.entrada_colaborador.get().strip().lower()
        elif modo == "Chave de Acesso": termo = self.entrada_pesquisa.get().replace(" ", "").strip().lower()
        else: termo = self.entrada_pesquisa.get().strip().lower()
        
        if not termo: return
        for widget in self.resultados_frame.winfo_children(): widget.destroy()
        if not os.path.exists(NOME_ARQUIVO):
            ctk.CTkLabel(self.resultados_frame, text="A planilha ainda não foi criada.", text_color="#d9534f", font=("Arial", 14)).pack(pady=20)
            return

        self.resultados_busca = []
        self.indice_resultado = 0
        self.resultados_por_pagina = 15

        try:
            wb = openpyxl.load_workbook(NOME_ARQUIVO, data_only=True, read_only=True)
            for sheet_name in reversed(wb.sheetnames):
                ws = wb[sheet_name]
                todas_linhas = list(ws.iter_rows(min_row=2, values_only=True))
                for row in reversed(todas_linhas):
                    dado_alvo = ""
                    if modo == "Data Recebimento" and len(row) > 0 and row[0]: dado_alvo = str(row[0])
                    elif modo == "Colaborador" and len(row) > 1 and row[1]: dado_alvo = str(row[1])
                    elif modo == "Fornecedor" and len(row) > 2 and row[2]: dado_alvo = str(row[2])
                    elif modo == "Data Emissão" and len(row) > 4 and row[4]: dado_alvo = str(row[4])
                    elif modo == "Chave de Acesso" and len(row) > 5 and row[5]: dado_alvo = str(row[5])
                    elif modo == "Ordem de Compra" and len(row) > 12 and row[12]: dado_alvo = str(row[12])
                    
                    if termo in dado_alvo.lower():
                        self.resultados_busca.append((row, sheet_name))
                        
            wb.close()
            
            if not self.resultados_busca:
                ctk.CTkLabel(self.resultados_frame, text=f"Nenhum registro encontrado para: '{termo}'", text_color=C_TEXT_MUTED, font=("Arial", 14)).pack(pady=20)
            else:
                self.exibir_resultados_pagina()
                
        except Exception as e:
            ctk.CTkLabel(self.resultados_frame, text=f"Erro ao ler a planilha: {e}", text_color="#d9534f").pack(pady=20)

    def exibir_resultados_pagina(self):
        if hasattr(self, 'btn_carregar_mais') and self.btn_carregar_mais.winfo_exists():
            self.btn_carregar_mais.destroy()
            
        fim = self.indice_resultado + self.resultados_por_pagina
        fatia = self.resultados_busca[self.indice_resultado:fim]
        
        for row, sheet_name in fatia:
            self.criar_cartao_resultado(row, sheet_name)
            
        self.indice_resultado = fim
        
        if self.indice_resultado < len(self.resultados_busca):
            self.btn_carregar_mais = ctk.CTkButton(
                self.resultados_frame, text=f"Carregar Mais ({len(self.resultados_busca) - self.indice_resultado} restantes)", 
                command=self.exibir_resultados_pagina, 
                fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, width=200
            )
            self.btn_carregar_mais.pack(pady=20)

    def criar_cartao_resultado(self, row, sheet_name):
        data_rec = row[0] if len(row) > 0 else ""; colab = row[1] if len(row) > 1 else ""; forn = row[2] if len(row) > 2 else ""
        nf = row[3] if len(row) > 3 else ""; data_emi = row[4] if len(row) > 4 else ""; chave = row[5] if len(row) > 5 else ""
        esp = row[6] if len(row) > 6 else ""; vol = row[7] if len(row) > 7 else ""; valor = row[8] if len(row) > 8 else ""
        hora = row[9] if len(row) > 9 else ""; prob = row[10] if len(row) > 10 else ""; link = row[11] if len(row) > 11 else ""
        oc = row[12] if len(row) > 12 else ""; prazo = row[13] if len(row) > 13 else ""; temp = row[14] if len(row) > 14 else ""

        cartao = ctk.CTkFrame(self.resultados_frame, fg_color=C_SURFACE, corner_radius=10, border_width=1, border_color="#e0e0e0")
        cartao.pack(fill="x", padx=10, pady=10)
        
        header = ctk.CTkFrame(cartao, fg_color="transparent")
        header.pack(fill="x", padx=15, pady=(10, 5))
        ctk.CTkLabel(header, text=f"🏢 {forn}", font=("Arial", 15, "bold"), text_color=C_PRIMARY).pack(side="left")
        ctk.CTkLabel(header, text=f"Aba: {sheet_name}", font=("Arial", 11), text_color=C_TEXT_MUTED).pack(side="right")
        
        body = ctk.CTkFrame(cartao, fg_color="transparent")
        body.pack(fill="x", padx=15, pady=5)
        
        col_esq = ctk.CTkFrame(body, fg_color="transparent")
        col_esq.pack(side="left", fill="both", expand=True)
        ctk.CTkLabel(col_esq, text=f"📄 NF: {nf}   |   Emissão: {data_emi}", font=("Arial", 13, "bold"), text_color=C_TEXT).pack(anchor="w")
        ctk.CTkLabel(col_esq, text=f"🔑 Chave: {chave}", font=("Arial", 11), text_color=C_TEXT_MUTED).pack(anchor="w")
        ctk.CTkLabel(col_esq, text=f"📦 Volumes: {vol}   |   Espécie: {esp}", font=("Arial", 12), text_color=C_TEXT).pack(anchor="w", pady=(4,0))
        if valor:
            try:
                val_limpo = str(valor).replace("R$", "").strip()
                if "." in val_limpo and "," in val_limpo:
                    val_float = float(val_limpo.replace(".", "").replace(",", "."))
                elif "," in val_limpo:
                    val_float = float(val_limpo.replace(",", "."))
                else:
                    val_float = float(val_limpo)
                valor_fmt = f"R$ {val_float:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                ctk.CTkLabel(col_esq, text=f"💰 Valor: {valor_fmt}", font=("Arial", 12, "bold"), text_color="#27ae60").pack(anchor="w")
            except:
                ctk.CTkLabel(col_esq, text=f"💰 Valor: R$ {valor}", font=("Arial", 12, "bold"), text_color="#27ae60").pack(anchor="w")
        
        col_dir = ctk.CTkFrame(body, fg_color="transparent")
        col_dir.pack(side="right", fill="both", expand=True)
        ctk.CTkLabel(col_dir, text=f"👤 Recebido por: {colab}", font=("Arial", 12), text_color=C_TEXT).pack(anchor="e")
        ctk.CTkLabel(col_dir, text=f"📅 {data_rec} às {hora}", font=("Arial", 12), text_color=C_TEXT_MUTED).pack(anchor="e")
        
        if oc: ctk.CTkLabel(col_dir, text=f"OC: {oc}", font=("Arial", 11), text_color="#2980b9").pack(anchor="e", pady=(4,0))
        if prazo: ctk.CTkLabel(col_dir, text=f"No prazo: {prazo}", font=("Arial", 11), text_color=C_TEXT_MUTED).pack(anchor="e")
        if temp: ctk.CTkLabel(col_dir, text=f"Temp: {temp}", font=("Arial", 11), text_color=C_TEXT_MUTED).pack(anchor="e")
        
        if prob and str(prob).strip().upper() != "NENHUM" and str(prob).strip() != "":
            prob_frame = ctk.CTkFrame(cartao, fg_color="#fff3cd", corner_radius=5)
            prob_frame.pack(fill="x", padx=15, pady=(0, 10))
            ctk.CTkLabel(prob_frame, text=f"⚠️ Problema: {prob}", text_color="#856404", font=("Arial", 12, "bold")).pack(anchor="w", padx=10, pady=5)

        footer = ctk.CTkFrame(cartao, fg_color="transparent")
        footer.pack(fill="x", padx=15, pady=(5, 10))
        
        def deletar_este():
            if messagebox.askyesno("Confirmar Exclusão", f"Deseja excluir permanentemente o registro da NF {nf}?", parent=self):
                self.excluir_por_chave(chave)

        def abrir_este_pdf():
            if link and 'HYPERLINK("' in str(link):
                try:
                    caminho_pdf = str(link).split('HYPERLINK("')[1].split('",')[0]
                    if os.path.exists(caminho_pdf):
                        try: os.startfile(caminho_pdf)
                        except Exception as e: messagebox.showerror("Erro", f"Não foi possível abrir o PDF.\nDetalhe: {e}", parent=self)
                        return
                except: pass
            
            nome_pdf = f"NF_{nf}_{str(chave)[:10]}.pdf"
            caminho_pdf = os.path.abspath(os.path.join(PASTA_PDFS, nome_pdf))
            if os.path.exists(caminho_pdf): 
                try: os.startfile(caminho_pdf)
                except Exception as e: messagebox.showerror("Erro", f"Não foi possível abrir o PDF.\nDetalhe: {e}", parent=self)
                return
                
            for mes in MESES:
                caminho_pdf_mes = os.path.abspath(os.path.join(PASTA_PDFS, mes, nome_pdf))
                if os.path.exists(caminho_pdf_mes):
                    try: os.startfile(caminho_pdf_mes)
                    except Exception as e: messagebox.showerror("Erro", f"Não foi possível abrir o PDF.\nDetalhe: {e}", parent=self)
                    return
                    
            messagebox.showwarning("Aviso", "O PDF físico desta nota não foi gerado ou foi removido.", parent=self)

        def editar_este():
            self.editar_nota(row, sheet_name)

        ctk.CTkButton(footer, text="📄 Abrir PDF", command=abrir_este_pdf, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, width=120, height=28).pack(side="right")
        ctk.CTkButton(footer, text="🗑️ Excluir", command=deletar_este, fg_color="#d9534f", hover_color="#c9302c", width=100, height=28).pack(side="right", padx=(0, 10))
        ctk.CTkButton(footer, text="✏️ Editar", command=editar_este, fg_color="#f39c12", hover_color="#d68910", width=100, height=28).pack(side="right", padx=(0, 10))

    def excluir_por_chave(self, chave_alvo):
        if not os.path.exists(NOME_ARQUIVO): return
        try:
            wb = openpyxl.load_workbook(NOME_ARQUIVO)
            encontrou = False
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                for row_idx in range(ws.max_row, 1, -1):
                    chave_celula = ws.cell(row=row_idx, column=6).value
                    if chave_celula and str(chave_celula).strip() == str(chave_alvo).strip():
                        nf = ws.cell(row=row_idx, column=4).value
                        
                        nome_pdf = f"NF_{nf}_{str(chave_alvo)[:10]}.pdf"
                        for mes in MESES:
                            caminho_pdf_mes = os.path.abspath(os.path.join(PASTA_PDFS, mes, nome_pdf))
                            if os.path.exists(caminho_pdf_mes):
                                try: os.remove(caminho_pdf_mes)
                                except: pass
                        caminho_pdf_base = os.path.abspath(os.path.join(PASTA_PDFS, nome_pdf))
                        if os.path.exists(caminho_pdf_base):
                            try: os.remove(caminho_pdf_base)
                            except: pass
                            
                        ws.delete_rows(row_idx)
                        wb.save(NOME_ARQUIVO)
                        encontrou = True
                        break
                if encontrou: break
            wb.close()
            ajustar_colunas_excel(NOME_ARQUIVO)
            if encontrou:
                if chave_alvo in self.chaves_registradas:
                    self.chaves_registradas.remove(chave_alvo)
                messagebox.showinfo("Sucesso", "O registro foi excluído da planilha!")
                self.realizar_consulta()
            else: 
                messagebox.showwarning("Erro", "O registro não pôde ser localizado fisicamente no arquivo.")
        except PermissionError:
            messagebox.showerror("Erro", "A planilha está aberta no Excel. Feche-a antes de continuar.")

    def editar_nota(self, row, sheet_name):
        janela_popup = ctk.CTkToplevel(self)
        janela_popup.title("Editar Nota Fiscal")
        janela_popup.geometry("480x700")
        janela_popup.resizable(False, False)
        janela_popup.grab_set()
        
        janela_popup.update_idletasks()
        x = self.winfo_x() + (self.winfo_width() // 2) - (480 // 2)
        y = self.winfo_y() + (self.winfo_height() // 2) - (700 // 2)
        janela_popup.geometry(f"+{x}+{y}")
        
        popup = ctk.CTkScrollableFrame(janela_popup, fg_color="transparent")
        popup.pack(fill="both", expand=True)

        ctk.CTkLabel(popup, text="Edição de Nota", font=("Arial", 16, "bold"), text_color=C_PRIMARY).pack(pady=(20, 15))

        # Helper para extrair valores
        def get_val(idx): return str(row[idx]) if len(row) > idx and row[idx] is not None else ""

        ctk.CTkLabel(popup, text="Fornecedor:").pack(anchor="w", padx=50)
        entry_fornecedor = ctk.CTkEntry(popup, width=350); entry_fornecedor.pack(padx=50, pady=(0, 5))
        entry_fornecedor.insert(0, get_val(2))

        ctk.CTkLabel(popup, text="Nota Fiscal:").pack(anchor="w", padx=50)
        entry_nf = ctk.CTkEntry(popup, width=350); entry_nf.pack(padx=50, pady=(0, 5))
        entry_nf.insert(0, get_val(3))

        ctk.CTkLabel(popup, text="Data Emissão:").pack(anchor="w", padx=50)
        entry_emissao = ctk.CTkEntry(popup, width=350); entry_emissao.pack(padx=50, pady=(0, 5))
        entry_emissao.insert(0, get_val(4))

        ctk.CTkLabel(popup, text="Espécie:").pack(anchor="w", padx=50)
        entry_especie = ctk.CTkOptionMenu(
            popup, width=350, values=self.especies_padrao, 
            fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5",
            dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", dropdown_hover_color="#e0e0e0", corner_radius=4
        )
        entry_especie.pack(padx=50, pady=(0, 5))
        val_esp = get_val(6)
        if val_esp in self.especies_padrao: entry_especie.set(val_esp)

        ctk.CTkLabel(popup, text="Qtd. Volumes:").pack(anchor="w", padx=50)
        entry_volumes = ctk.CTkEntry(popup, width=350); entry_volumes.pack(padx=50, pady=(0, 5))
        entry_volumes.insert(0, get_val(7))

        ctk.CTkLabel(popup, text="Valor Total:").pack(anchor="w", padx=50)
        entry_valor = ctk.CTkEntry(popup, width=350); entry_valor.pack(padx=50, pady=(0, 15))
        entry_valor.insert(0, get_val(8))
        
        ctk.CTkLabel(popup, text="Ordem(s) de Compra:").pack(anchor="w", padx=50)
        frame_oc_popup = ctk.CTkFrame(popup, fg_color="transparent")
        frame_oc_popup.pack(padx=50, pady=(0, 5), anchor="w")
        
        vcmd_oc_edit = (janela_popup.register(self.validate_oc), '%P')
        entry_oc = ctk.CTkEntry(frame_oc_popup, width=270, validate="key", validatecommand=vcmd_oc_edit)
        entry_oc.pack(side="left")
        
        val_oc = get_val(12)
        lista_ocs_popup = [x.strip() for x in val_oc.split(",")] if val_oc and val_oc != "S/N" else []
        
        def adicionar_oc_popup():
            nova = entry_oc.get().strip()
            if nova:
                lista_ocs_popup.append(nova)
                entry_oc.delete(0, 'end')
                lbl_ocs_popup.configure(text=f"OCs: {', '.join(lista_ocs_popup)}")
        entry_oc.bind("<Return>", lambda e: adicionar_oc_popup())
        
        ctk.CTkButton(frame_oc_popup, text="+", width=30, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, command=adicionar_oc_popup).pack(side="left", padx=(5, 0))
        
        def limpar_oc_popup():
            lista_ocs_popup.clear()
            lbl_ocs_popup.configure(text="OCs: Nenhuma")
        ctk.CTkButton(frame_oc_popup, text="🗑", width=30, fg_color="#d9534f", hover_color="#c9302c", command=limpar_oc_popup).pack(side="left", padx=(5, 0))
        
        lbl_text = f"OCs: {', '.join(lista_ocs_popup)}" if lista_ocs_popup else "OCs: Nenhuma"
        lbl_ocs_popup = ctk.CTkLabel(popup, text=lbl_text, text_color=C_TEXT_MUTED, font=("Arial", 11))
        lbl_ocs_popup.pack(padx=50, pady=(0, 5), anchor="w")

        ctk.CTkLabel(popup, text="Entrega no prazo?:").pack(anchor="w", padx=50)
        entry_prazo = ctk.CTkOptionMenu(
            popup, width=350, values=["Antecipado", "Sim", "Não"], 
            fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5",
            dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", dropdown_hover_color="#e0e0e0", corner_radius=4
        )
        entry_prazo.pack(padx=50, pady=(0, 5))
        val_prazo = get_val(13)
        if val_prazo in ["Antecipado", "Sim", "Não"]: entry_prazo.set(val_prazo)
        
        temp_frame_popup = ctk.CTkFrame(popup, fg_color="transparent")
        temp_frame_popup.pack(padx=50, pady=(0, 15), anchor="w")
        ctk.CTkLabel(temp_frame_popup, text="Temperatura adequada?:").pack(side="left", padx=(0, 10))
        
        vcmd_temp_edit = (janela_popup.register(self.validate_temp), '%P')
        entry_temp_valor = ctk.CTkEntry(temp_frame_popup, width=100, validate="key", validatecommand=vcmd_temp_edit)
        def on_temp_change_popup(choice):
            if choice == "Sim": entry_temp_valor.pack(side="left", padx=(10, 0))
            else: entry_temp_valor.pack_forget()
            
        entry_temp = ctk.CTkOptionMenu(
            temp_frame_popup, width=150, values=["Não se aplica", "Sim", "Não"], command=on_temp_change_popup, 
            fg_color="#F9F9FA", text_color="#333333", button_color="#F9F9FA", button_hover_color="#E5E5E5",
            dropdown_fg_color="#FFFFFF", dropdown_text_color="#333333", dropdown_hover_color="#e0e0e0", corner_radius=4
        )
        entry_temp.pack(side="left")
        
        val_temp = get_val(14)
        if ("Sim" in val_temp) or ("Não" in val_temp and "se aplica" not in val_temp):
            if "Sim" in val_temp: 
                entry_temp.set("Sim")
                entry_temp_valor.pack(side="left", padx=(10, 0))
                m = re.search(r'\((.*?)\)', val_temp)
                if m: entry_temp_valor.insert(0, m.group(1))
            else: 
                entry_temp.set("Não")
        elif "Não se aplica" in val_temp:
            entry_temp.set("Não se aplica")

        def salvar_edicao():
            try:
                wb = openpyxl.load_workbook(NOME_ARQUIVO)
                ws = wb[sheet_name]
                chave_alvo = get_val(5)
                
                encontrou = False
                for row_idx in range(ws.max_row, 1, -1):
                    if str(ws.cell(row=row_idx, column=6).value).strip() == chave_alvo.strip():
                        ws.cell(row=row_idx, column=3).value = entry_fornecedor.get().strip().title()
                        ws.cell(row=row_idx, column=4).value = entry_nf.get().strip()
                        ws.cell(row=row_idx, column=5).value = entry_emissao.get().strip()
                        ws.cell(row=row_idx, column=7).value = entry_especie.get().strip()
                        ws.cell(row=row_idx, column=8).value = entry_volumes.get().strip()
                        ws.cell(row=row_idx, column=9).value = entry_valor.get().strip()
                        oc_val_final = ", ".join(lista_ocs_popup) if lista_ocs_popup else entry_oc.get().strip()
                        ws.cell(row=row_idx, column=13).value = oc_val_final
                        ws.cell(row=row_idx, column=14).value = entry_prazo.get().strip()
                        
                        t_val = entry_temp.get()
                        if t_val in ["Sim", "Não"]:
                            tv = entry_temp_valor.get().strip()
                            ws.cell(row=row_idx, column=15).value = f"{t_val} ({tv})" if tv else t_val
                        else:
                            ws.cell(row=row_idx, column=15).value = t_val
                            
                        encontrou = True
                        break
                
                if encontrou:
                    wb.save(NOME_ARQUIVO)
                    wb.close()
                    messagebox.showinfo("Sucesso", "Nota atualizada com sucesso!", parent=janela_popup)
                    janela_popup.destroy()
                    self.realizar_consulta()
                else:
                    wb.close()
                    messagebox.showwarning("Erro", "Não foi possível encontrar a linha desta nota na planilha.", parent=janela_popup)
            except PermissionError:
                messagebox.showerror("Erro de Permissão", f"A planilha está aberta no Excel.\nFeche a planilha e tente novamente.", parent=janela_popup)
            except Exception as e:
                messagebox.showerror("Erro", f"Falha ao salvar edição:\n{e}", parent=janela_popup)

        ctk.CTkButton(popup, text="💾 Salvar Alterações", command=salvar_edicao, fg_color="#27ae60", hover_color="#219653", width=200).pack(pady=(10, 0))

    # =========================================================================
    # ABA 3: RELATÓRIOS
    # =========================================================================
    def construir_aba_relatorio(self):
        # View 1: Filtros
        self.rel_filtro_view = ctk.CTkFrame(self.tab_relatorio, fg_color="transparent")
        self.rel_filtro_view.pack(expand=True, fill="both", padx=20, pady=20)
        
        titulo = ctk.CTkLabel(self.rel_filtro_view, text="Gerador de Relatórios de Recebimento", font=("Arial", 16, "bold"), text_color=C_PRIMARY)
        titulo.pack(pady=(0, 20))
        
        filtros_frame = ctk.CTkFrame(self.rel_filtro_view, fg_color="transparent")
        filtros_frame.pack(pady=10)
        
        ctk.CTkLabel(filtros_frame, text="Data Inicial:").grid(row=0, column=0, padx=10, pady=5, sticky="w")
        self.rel_data_ini = DateEntry(filtros_frame, width=15, background=C_PRIMARY, foreground='white', borderwidth=2, date_pattern='dd/mm/yy')
        self.rel_data_ini.grid(row=1, column=0, padx=10, pady=5, sticky="ew")
        
        ctk.CTkLabel(filtros_frame, text="Data Final:").grid(row=0, column=1, padx=10, pady=5, sticky="w")
        self.rel_data_fim = DateEntry(filtros_frame, width=15, background=C_PRIMARY, foreground='white', borderwidth=2, date_pattern='dd/mm/yy')
        self.rel_data_fim.grid(row=1, column=1, padx=10, pady=5, sticky="ew")
        
        ctk.CTkLabel(filtros_frame, text="Colaborador (Opcional):").grid(row=0, column=2, padx=10, pady=5, sticky="w")
        
        self.rel_colaboradores = ["Todos"]
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                    self.rel_colaboradores.extend(dados.get("usuarios", ["Ithalo Dias", "Nathan Barbosa", "Alex Junior"]))
            except: pass
        self.rel_cb_colab = ctk.CTkOptionMenu(filtros_frame, values=self.rel_colaboradores, fg_color=C_PRIMARY, button_color=C_PRIMARY_HOVER, button_hover_color="#004d2c")
        self.rel_cb_colab.grid(row=1, column=2, padx=10, pady=5, sticky="ew")
        
        ctk.CTkLabel(filtros_frame, text="Gerar com Gráfico?").grid(row=2, column=0, padx=10, pady=5, sticky="w")
        
        self.rel_gerar_grafico = ctk.CTkOptionMenu(
            filtros_frame, values=["Não", "Sim"], fg_color=C_PRIMARY, button_color=C_PRIMARY_HOVER, button_hover_color="#004d2c"
        )
        self.rel_gerar_grafico.grid(row=3, column=0, padx=10, pady=5, sticky="ew")

        self.lbl_tipo_grafico = ctk.CTkLabel(filtros_frame, text="Tipo de Relatório:")
        self.lbl_tipo_grafico.grid(row=2, column=1, padx=10, pady=5, sticky="w")
        
        self.rel_opcoes_grafico = ["- (Padrão)", "Fornecedores (Qtd Notas)", "Usuários (Qtd Notas)", "Valores por Mês (R$)", "Taxa de Atrasos (Ranking)"]
        self.rel_cb_grafico = ctk.CTkOptionMenu(filtros_frame, values=self.rel_opcoes_grafico, fg_color=C_PRIMARY, button_color=C_PRIMARY_HOVER, button_hover_color="#004d2c")
        self.rel_cb_grafico.grid(row=3, column=1, padx=10, pady=5, sticky="ew")
        
        ctk.CTkButton(filtros_frame, text="Gerar Relatório", command=self.gerar_relatorio, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER).grid(row=3, column=2, padx=10, pady=5, sticky="ew")
        
        self.rel_resultado_frame = ctk.CTkScrollableFrame(self.rel_filtro_view, fg_color=C_SURFACE, corner_radius=10, border_width=1, border_color="#e0e0e0")
        self.rel_resultado_frame.pack(fill="both", expand=True, pady=10)
        
        self.rel_lbl_resumo = ctk.CTkLabel(self.rel_resultado_frame, text="Selecione os filtros e clique em Gerar Relatório.", text_color=C_TEXT_MUTED, font=("Arial", 14), justify="left")
        self.rel_lbl_resumo.pack(pady=15, padx=10, anchor="w")
        
        self.btn_exportar_txt = ctk.CTkButton(self.rel_filtro_view, text="💾 Exportar para Excel", command=self.exportar_excel, fg_color="#27ae60", hover_color="#219653")
        self.btn_exportar_txt.pack(pady=10)
        self.btn_exportar_txt.pack_forget()
        
        self.canvas_grafico = None
        self.fig_grafico = None
        self.janela_relatorio_popup = None
        self.dados_brutos_relatorio = [] 
        self.resumo_texto_excel = ""
        self.resumo_dict_excel = {}

    def abrir_popup_relatorio(self, resumo_texto, fig):
        if hasattr(self, 'janela_relatorio_popup') and self.janela_relatorio_popup and self.janela_relatorio_popup.winfo_exists():
            self.janela_relatorio_popup.destroy()
            
        self.janela_relatorio_popup = ctk.CTkToplevel(self)
        self.janela_relatorio_popup.title("Relatório Gerado")
        self.janela_relatorio_popup.geometry("900x700")
        
        self.janela_relatorio_popup.update_idletasks()
        x = self.winfo_x() + (self.winfo_width() // 2) - (900 // 2)
        y = self.winfo_y() + (self.winfo_height() // 2) - (700 // 2)
        self.janela_relatorio_popup.geometry(f"+{x}+{y}")
        
        top_bar = ctk.CTkFrame(self.janela_relatorio_popup, fg_color="transparent")
        top_bar.pack(fill="x", pady=10, padx=15)
        
        ctk.CTkButton(top_bar, text="⬅ Sair", width=120, command=self.janela_relatorio_popup.destroy, fg_color=C_TEXT_MUTED, hover_color="#555555").pack(side="left")
        
        if self.dados_brutos_relatorio:
            ctk.CTkButton(top_bar, text="💾 Exportar para Excel", width=150, command=self.exportar_excel, fg_color="#27ae60", hover_color="#219653").pack(side="right")
        
        frame_resumo = ctk.CTkScrollableFrame(self.janela_relatorio_popup, fg_color=C_SURFACE, corner_radius=10, height=120)
        frame_resumo.pack(fill="x", padx=15, pady=(0, 10))
        
        ctk.CTkLabel(frame_resumo, text=resumo_texto, justify="left", font=("Courier New", 12), text_color=C_TEXT).pack(padx=10, pady=10, anchor="w")
        
        if fig:
            frame_grafico = ctk.CTkFrame(self.janela_relatorio_popup, fg_color="transparent")
            frame_grafico.pack(fill="both", expand=True, padx=15, pady=(0, 15))
            
            self.canvas_grafico = FigureCanvasTkAgg(fig, master=frame_grafico)
            self.canvas_grafico.draw()
            self.canvas_grafico.get_tk_widget().pack(fill="both", expand=True)

    def gerar_relatorio(self):
        try:
            dt_ini = datetime.strptime(self.rel_data_ini.get(), "%d/%m/%y").date()
            dt_fim = datetime.strptime(self.rel_data_fim.get(), "%d/%m/%y").date()
        except:
            messagebox.showwarning("Data Inválida", "Formato de data inválido.")
            return
            
        colab_alvo = self.rel_cb_colab.get()
        
        if not os.path.exists(NOME_ARQUIVO):
            self.rel_lbl_resumo.configure(text="A planilha de dados não existe.", text_color="#d9534f")
            return
            
        total_notas = 0
        valor_total = 0.0
        self.dados_brutos_relatorio = []
        
        dados_fornecedores = {}
        dados_usuarios = {}
        dados_meses = {}
        dados_atrasos = {}
        
        try:
            wb = openpyxl.load_workbook(NOME_ARQUIVO, data_only=True, read_only=True)
            try:
                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if len(row) < 9: continue
                        
                        data_str = str(row[0]) if row[0] else ""
                        colab = str(row[1]).strip().title() if row[1] else ""
                        
                        forn = "Desconhecido"
                        if row[2]:
                            palavras = str(row[2]).strip().title().split()
                            forn = " ".join(palavras[:3]) if palavras else "Desconhecido"
                            
                        valor_str = str(row[8]) if row[8] else "0"
                        oc = str(row[12]) if len(row) > 12 and row[12] else "S/N"
                        prazo = str(row[13]) if len(row) > 13 and row[13] else ""
                        
                        if not data_str: continue
                        
                        try:
                            dt_row = datetime.strptime(data_str, "%d/%m/%y").date()
                        except:
                            continue
                            
                        if dt_ini <= dt_row <= dt_fim:
                            if colab_alvo == "Todos" or colab_alvo.lower() in colab.lower():
                                total_notas += 1
                                try:
                                    val_limpo = valor_str.replace("R$", "").strip()
                                    if "," in val_limpo and "." in val_limpo:
                                        v = float(val_limpo.replace(".", "").replace(",", "."))
                                    elif "," in val_limpo:
                                        v = float(val_limpo.replace(",", "."))
                                    else:
                                        v = float(val_limpo)
                                    valor_total += v
                                except: v = 0.0
                                
                                dados_fornecedores[forn] = dados_fornecedores.get(forn, 0) + 1
                                dados_usuarios[colab] = dados_usuarios.get(colab, 0) + 1
                                mes_ano = f"{dt_row.month:02d}/{dt_row.year}"
                                dados_meses[mes_ano] = dados_meses.get(mes_ano, 0.0) + v
                                
                                if prazo == "Não":
                                    if forn not in dados_atrasos: dados_atrasos[forn] = []
                                    dados_atrasos[forn].append(oc)
                                
                                self.dados_brutos_relatorio.append(row)
            finally:
                wb.close()
            
            resumo_texto = f"Período: {dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')} | Colaborador: {colab_alvo}\n"
            resumo_texto += f"Total de Notas: {total_notas} | Valor Total: R$ {valor_total:,.2f}\n".replace(",", "X").replace(".", ",").replace("X", ".")
            
            tipo_selecionado = self.rel_cb_grafico.get()
            
            if tipo_selecionado == "Taxa de Atrasos (Ranking)":
                if dados_atrasos:
                    resumo_texto += "\n--- RANKING DE FORNECEDORES COM ATRASO ---\n"
                    forn_atrasos_ordenados = sorted(dados_atrasos.items(), key=lambda x: len(x[1]), reverse=True)
                    for f, ocs in forn_atrasos_ordenados:
                        resumo_texto += f"Fornecedor: {f} - {len(ocs)} atraso(s) (OCs: {', '.join(ocs)})\n"
                else:
                    resumo_texto += "\n--- RANKING DE FORNECEDORES COM ATRASO ---\nNenhum atraso registrado no período.\n"
            elif tipo_selecionado == "Fornecedores (Qtd Notas)":
                resumo_texto += "\n--- TOP 10 FORNECEDORES (QTD NOTAS) ---\n"
                top_fornecedores = dict(sorted(dados_fornecedores.items(), key=lambda item: item[1], reverse=True)[:10])
                for f, qtd in top_fornecedores.items():
                    resumo_texto += f"{f}: {qtd} nota(s)\n"
            elif tipo_selecionado == "Usuários (Qtd Notas)":
                resumo_texto += "\n--- NOTAS POR USUÁRIO ---\n"
                for u, qtd in sorted(dados_usuarios.items(), key=lambda item: item[1], reverse=True):
                    resumo_texto += f"{u}: {qtd} nota(s)\n"
            elif tipo_selecionado == "Valores por Mês (R$)":
                resumo_texto += "\n--- VALORES RECEBIDOS POR MÊS ---\n"
                meses_ordenados = sorted(dados_meses.keys(), key=lambda m: datetime.strptime(m, "%m/%Y"))
                for m in meses_ordenados:
                    fmt_val = f"{dados_meses[m]:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                    resumo_texto += f"{m}: R$ {fmt_val}\n"

            self.resumo_texto_excel = resumo_texto
            
            if self.canvas_grafico:
                self.canvas_grafico.get_tk_widget().destroy()
                self.canvas_grafico = None
            if self.fig_grafico:
                plt.close(self.fig_grafico)
                self.fig_grafico = None
                
            if self.rel_gerar_grafico.get() == "Não":
                tipo_graf = "Nenhum"
            else:
                tipo_graf = tipo_selecionado
            
            if total_notas == 0:
                self.rel_lbl_resumo.configure(text=resumo_texto, text_color=C_TEXT, font=("Courier New", 12))
                self.btn_exportar_txt.pack_forget()
                return

            if tipo_graf == "Nenhum" or tipo_graf == "Taxa de Atrasos (Ranking)" or tipo_graf == "- (Padrão)":
                self.rel_lbl_resumo.configure(text=resumo_texto, text_color=C_TEXT, font=("Courier New", 12))
                self.btn_exportar_txt.pack(pady=10)
            else:
                self.rel_lbl_resumo.configure(text="Relatório gerado em janela externa.", text_color=C_TEXT)
                self.btn_exportar_txt.pack_forget()
                fig, ax = plt.subplots(figsize=(10, 5))
                fig.patch.set_facecolor(C_BG)
                ax.set_facecolor(C_SURFACE)
                
                if tipo_graf == "Fornecedores (Qtd Notas)":
                    top_fornecedores = dict(sorted(dados_fornecedores.items(), key=lambda item: item[1], reverse=True)[:10])
                    ax.bar(top_fornecedores.keys(), top_fornecedores.values(), color=C_PRIMARY)
                    ax.set_title("Top 10 Fornecedores (Quantidade de Notas)")
                    ax.tick_params(axis='x', rotation=45, labelsize=8)
                elif tipo_graf == "Usuários (Qtd Notas)":
                    ax.bar(dados_usuarios.keys(), dados_usuarios.values(), color="#2980b9")
                    ax.set_title("Notas por Usuário")
                    ax.tick_params(axis='x', rotation=45, labelsize=9)
                elif tipo_graf == "Valores por Mês (R$)":
                    meses_ordenados = sorted(dados_meses.keys(), key=lambda m: datetime.strptime(m, "%m/%Y"))
                    valores = [dados_meses[m] for m in meses_ordenados]
                    ax.bar(meses_ordenados, valores, color="#e67e22")
                    ax.set_title("Valor Total Recebido por Mês")
                    ax.tick_params(axis='x', rotation=45, labelsize=9)
                    
                fig.subplots_adjust(bottom=0.3, left=0.15, right=0.95)
                self.fig_grafico = fig
                self.abrir_popup_relatorio(resumo_texto, fig)
            
        except Exception as e:
            self.rel_lbl_resumo.configure(text=f"Erro ao gerar relatório:\n{e}", text_color="#d9534f")

    def exportar_excel(self):
        if not self.dados_brutos_relatorio:
            messagebox.showwarning("Aviso", "Não há dados para exportar.")
            return
            
        caminho_salvar = filedialog.asksaveasfilename(
            title="Salvar Relatório Excel", 
            defaultextension=".xlsx", 
            initialfile=f"Relatorio_NF_{datetime.now().strftime('%d-%m-%Y')}.xlsx",
            filetypes=[("Planilha Excel", "*.xlsx")]
        )
        
        if not caminho_salvar:
            return
            
        try:
            wb = openpyxl.Workbook()
            ws_resumo = wb.active
            ws_resumo.title = "Resumo"
            
            linhas_resumo = self.resumo_texto_excel.split('\n')
            for linha in linhas_resumo:
                if linha.strip():
                    ws_resumo.append([linha])
            ws_resumo.append([])
            
            if self.fig_grafico:
                import io
                img_data = io.BytesIO()
                self.fig_grafico.savefig(img_data, format='png', facecolor='#ffffff', bbox_inches='tight')
                img_data.seek(0)
                
                img_excel = XLImage(img_data)
                # Deixando o tamanho original proporcional para não espremer a imagem
                ws_resumo.add_image(img_excel, "A5")
                
            ws_brutos = wb.create_sheet("Dados Filtrados")
            cabecalho = ["DATA REC.", "COLABORADOR", "FORNECEDOR", "NOTA FISCAL", "DATA EMISSÃO", "CHAVE DE ACESSO", "ESPECIE", "QTD VOL.", "VALOR TOTAL", "HORÁRIO REC.", "NF PROBLEMA", "LINK PDF", "ORDEM DE COMPRA", "ENTREGA NO PRAZO", "TEMPERATURA"]
            ws_brutos.append(cabecalho)
            for row in self.dados_brutos_relatorio:
                ws_brutos.append(row)
                
            wb.save(caminho_salvar)
            wb.close()
            
            resp = messagebox.askyesno("Sucesso", "Relatório gerado com sucesso!\nDeseja abrir o arquivo agora?")
            if resp:
                os.startfile(caminho_salvar)
            else:
                pass
                
        except PermissionError:
            messagebox.showerror("Erro de Permissão", f"O arquivo '{caminho_salvar}' está aberto no Excel.\nFeche-o e tente novamente.")
        except Exception as e:
            messagebox.showerror("Erro", f"Ocorreu um erro ao exportar:\n{e}")

if __name__ == "__main__":
    tela_login = LoginColaborador()
    tela_login.mainloop()
    
    if tela_login.nome_colaborador:
        app = SistemaRecebimentoApp(tela_login.nome_colaborador)
        app.mainloop()