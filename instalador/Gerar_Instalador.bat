@echo off
chcp 65001 >nul
title Gerar instalador do Sistema FJ
cd /d "%~dp0.."

echo [1/3] Instalando bibliotecas do Python...
python -m pip install --upgrade -r requirements.txt pypdfium2 || goto erro

echo [2/3] Gerando o Sistema_Unificado_FJ.exe (demora alguns minutos)...
python -m PyInstaller --noconfirm --clean Sistema_Unificado_FJ.spec || goto erro

echo [3/3] Montando o instalador...
set "PF86=%ProgramFiles(x86)%"
call :acha_iscc
if not defined ISCC (
    echo Inno Setup nao encontrado. Instalando pelo winget...
    winget install -e --id JRSoftware.InnoSetup --accept-package-agreements --accept-source-agreements
    call :acha_iscc
)
if not defined ISCC goto erro
"%ISCC%" "instalador\Sistema_FJ.iss" || goto erro

echo.
echo PRONTO! Instalador criado em: %cd%\dist\Instalar_Sistema_FJ.exe
explorer "%cd%\dist"
pause
exit /b 0

:acha_iscc
set "ISCC="
if exist "%PF86%\Inno Setup 6\ISCC.exe" set "ISCC=%PF86%\Inno Setup 6\ISCC.exe"
if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
exit /b 0

:erro
echo.
echo Deu erro em algum passo acima. Tire um print desta janela e mande no chat.
pause
exit /b 1
