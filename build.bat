@echo off
cd /d "%~dp0"
REM ====================================================================
REM Script de Build Automatizado - Transbordo SAGGESTAO
REM ====================================================================
REM Este script automatiza o processo de criação do executável
REM usando PyInstaller com suporte ao Playwright
REM ====================================================================

echo.
echo ====================================================================
echo   INICIANDO BUILD DO EXECUTAVEL - TRANSBORDO SAGGESTAO
echo ====================================================================
echo.

REM Verifica se o Python está instalado
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERRO] Python nao encontrado! Por favor, instale o Python 3.9 ou superior.
    pause
    exit /b 1
)

echo [1/6] Verificando instalacao do Python...
python --version
echo.

REM Verifica se o pip está disponível
echo [2/6] Verificando pip...
python -m pip --version >nul 2>&1
if errorlevel 1 (
    echo [ERRO] pip nao encontrado!
    pause
    exit /b 1
)
echo pip OK
echo.

REM Instala as dependências
echo [3/6] Instalando dependencias do requirements.txt...
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo [ERRO] Falha ao instalar dependencias!
    pause
    exit /b 1
)
echo.

REM Instala os browsers do Playwright
echo [4/6] Instalando browsers do Playwright...
echo Isso pode levar alguns minutos...
python -m playwright install chromium
if errorlevel 1 (
    echo [AVISO] Falha ao instalar browsers do Playwright automaticamente.
    echo Você precisará instalá-los manualmente depois.
)
echo.

REM Verifica se a pasta ms-playwright existe
echo [5/6] Verificando pasta de browsers ms-playwright...
if not exist "ms-playwright" (
    echo [AVISO] Pasta ms-playwright nao encontrada!
    echo Copiando browsers do Playwright para a pasta local...

    REM Tenta copiar os browsers da instalação local do Playwright
    for /f "tokens=*" %%i in ('python -c "import os; from playwright.driver import compute_driver_executable; print(os.path.dirname(compute_driver_executable()))"') do set PLAYWRIGHT_PATH=%%i

    if exist "%PLAYWRIGHT_PATH%\..\browsers" (
        echo Copiando de: %PLAYWRIGHT_PATH%\..\browsers
        xcopy /E /I /Y "%PLAYWRIGHT_PATH%\..\browsers" "ms-playwright"
    ) else (
        echo [ERRO] Nao foi possivel localizar os browsers do Playwright!
        echo Por favor, copie manualmente a pasta de browsers para ms-playwright
        pause
    )
) else (
    echo Pasta ms-playwright encontrada!
)
echo.

REM Limpa builds anteriores
echo Limpando builds anteriores...
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"
echo.

REM Executa o PyInstaller
echo [6/6] Criando executavel com PyInstaller...
echo Isso pode levar varios minutos, por favor aguarde...
echo.
python -m PyInstaller transbordo_automation.spec --clean
if errorlevel 1 (
    echo.
    echo [ERRO] Falha ao criar o executavel!
    echo Verifique os erros acima e tente novamente.
    pause
    exit /b 1
)

echo.
echo ====================================================================
echo   BUILD CONCLUIDO COM SUCESSO!
echo ====================================================================
echo.
echo O executavel foi criado em: dist\Transbordo_SAGGESTAO.exe
echo.
echo PROXIMO PASSO:
echo 1. Copie o arquivo Transbordo_SAGGESTAO.exe da pasta dist
echo 2. Leia o arquivo GUIA_USUARIO.md para instruções de uso
echo.
echo ====================================================================
pause
