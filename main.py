import sys
import customtkinter as ctk

from src.ui.login import LoginColaborador
from src.ui.main_app import SistemaRecebimentoApp

def main():
    ctk.set_appearance_mode("light")
    
    login = LoginColaborador()
    login.mainloop()
    
    if hasattr(login, 'nome_colaborador') and login.nome_colaborador:
        app = SistemaRecebimentoApp(login.nome_colaborador)
        app.mainloop()
    else:
        sys.exit(0)

if __name__ == "__main__":
    main()
