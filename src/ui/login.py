import os
import json
import customtkinter as ctk
from tkinter import messagebox
from src.constants import C_BG, C_SURFACE, C_PRIMARY, C_PRIMARY_HOVER, C_TEXT, C_TEXT_MUTED, ARQUIVO_CONFIG
from src.utils.helpers import resource_path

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
