@echo off
cd /d "%~dp0"
echo Preparando o app, aguarde...
py -c "import openpyxl, win32com, reportlab" 2>nul || py -m pip install openpyxl pywin32 reportlab
py -c "import openpyxl, win32com, reportlab" || goto erro
start "" pyw "APP_TICKET_MEDIO.pyw"
exit /b
:erro
echo.
echo Nao foi possivel abrir o app. Copie a mensagem acima e me envie.
pause
