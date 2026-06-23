@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==========================================
echo    ENVIO DE MENSAGENS - VESTIBULAR
echo ==========================================
echo.
node enviar.js
echo.
echo ------------------------------------------
echo  Terminou. Pode fechar esta janela.
echo ------------------------------------------
pause
