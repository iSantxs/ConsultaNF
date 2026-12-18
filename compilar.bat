@echo off
color 0A
title Compilador do ConsultaNF (C# .NET 8 WPF)

echo ===================================================
echo   Compilando o ConsultaNF em C# (.NET 8)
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

echo [1/3] Restaurando pacotes NuGet e compilando em Release (EXE Unico)...
if exist "publish" rmdir /s /q "publish"
"%DOTNET_CMD%" publish ConsultaNF.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:DebugType=None -p:DebugSymbols=false -o publish
if %errorlevel% neq 0 (
    echo.
    echo [ERRO] Falha durante a compilacao. Verifique as mensagens acima.
    pause
    exit /b 1
)

echo.
echo [2/3] Compactando arquivo para Release (ConsultaNF-Release.zip)...
if exist "ConsultaNF-Release.zip" del /q "ConsultaNF-Release.zip"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Compress-Archive -Path 'publish\*' -DestinationPath 'ConsultaNF-Release.zip' -Force"
if %errorlevel% neq 0 (
    echo.
    echo [ERRO] Falha ao criar o arquivo .zip da Release.
    pause
    exit /b 1
)

echo.
echo [3/3] Concluido com sucesso!
echo - Executavel: "publish\ConsultaNF.exe"
echo - Pacote Release: "ConsultaNF-Release.zip" (pronto para subir no GitHub Releases)
echo.
pause
