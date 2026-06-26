@echo off
color 0A
title Compilador do ConsultaNF

echo ===================================================
echo   Preparando para compilar o ConsultaNF para .exe
echo ===================================================
echo.

echo [1/3] Verificando e instalando dependencias (PyInstaller, etc.)...
pip install pyinstaller customtkinter openpyxl requests tkcalendar pillow matplotlib pypdf2

echo.
echo [2/3] Compilando o aplicativo (Isso pode levar alguns minutos)...
:: --noconfirm: Sobrescreve pastas antigas de build/dist sem perguntar
:: --windowed: Oculta o console do Windows ao abrir o app
:: --onedir: Cria uma pasta com todos os arquivos dependentes (mais rapido de abrir que onefile)
:: --name: Nome do aplicativo final
:: --icon: Define o icone do executavel
:: --add-data: Anexa o arquivo de icone dentro da compilacao para ser lido em tempo de execucao
pyinstaller --noconfirm --windowed --onedir --icon="logo.ico" --add-data "logo.ico;." --add-data "logo.png;." --name "ConsultaNF" ConsultaNF.py

echo.
echo [3/3] Limpando arquivos temporarios...
if exist build (
    rmdir /s /q build
)
if exist ConsultaNF.spec (
    del ConsultaNF.spec
)

echo.
echo ===================================================
echo   COMPILACAO CONCLUIDA COM SUCESSO!
echo ===================================================
echo O seu executavel e as bibliotecas estao dentro da pasta "dist\ConsultaNF".
echo.
pause
