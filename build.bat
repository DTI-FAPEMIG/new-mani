@echo off
echo ===========================================
echo   Preparando para empacotar o projeto...
echo ===========================================

REM Ativando o ambiente virtual se existir
if exist .venv\Scripts\activate (
    call .venv\Scripts\activate
) else (
    echo [Aviso] Ambiente virtual .venv nao encontrado. Certifique-se de que as dependencias estao instaladas.
)

REM Instalando dependencias
pip install -r requirements.txt
pip install pyinstaller

echo.
echo ===========================================
echo   Iniciando PyInstaller...
echo ===========================================

REM Criando o executavel com --onefile (arquivo unico) e sem console
pyinstaller --noconfirm --onefile --windowed --name "MANI" ^
  --collect-all webdriver_manager ^
  --collect-all selenium ^
  main.py

echo.
echo ===========================================
echo   Concluido! O executavel esta na pasta 'dist'.
echo ===========================================
pause
