@echo off
color 0A
title Compilador do ConsultaNF (C# .NET 8 WPF)

echo ===================================================
echo   Compilando o Prototipo ConsultaNF em C# (.NET 8)
echo ===================================================
echo.

set "DOTNET_CMD=dotnet"
if exist "%ProgramFiles%\dotnet\dotnet.exe" (
    set "DOTNET_CMD=%ProgramFiles%\dotnet\dotnet.exe"
    set "DOTNET_ROOT=%ProgramFiles%\dotnet"
)

"%DOTNET_CMD%" --version >nul 2>nul
if %errorlevel% neq 0 (
    where dotnet >nul 2>nul
    if %errorlevel% neq 0 (
        echo [ERRO] .NET SDK nao encontrado.
        echo Instale o .NET 8 SDK em: https://dotnet.microsoft.com/download/dotnet/8.0
        pause
        exit /b 1
    )
)

echo [1/2] Restaurando pacotes NuGet e compilando em Release...
"%DOTNET_CMD%" publish ConsultaNF.csproj -c Release -r win-x64 --self-contained false -o publish
if %errorlevel% neq 0 (
    echo.
    echo [ERRO] Falha durante a compilacao. Verifique as mensagens acima.
    pause
    exit /b 1
)

echo.
echo [2/2] Concluido com sucesso!
echo O executavel foi gerado na pasta "publish\ConsultaNF.exe".
echo.
pause
