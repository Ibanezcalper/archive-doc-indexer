@echo off
chcp 65001 > nul
echo ===============================================================================
echo GENERADOR DEL INDICE DE DOCUMENTOS
echo ===============================================================================
echo.

python "%~dp0generar_indice.py" %*
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [ERROR] Ocurrio un error al generar el indice.
    pause
    exit /b %ERRORLEVEL%
)

echo.
python "%~dp0verificar_indice.py" %*
echo.
pause
