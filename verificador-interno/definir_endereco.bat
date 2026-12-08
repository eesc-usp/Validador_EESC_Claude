@echo off
REM Define o endereco oficial do Verificador na rede (o nome criado pela STI) e/ou a porta.
REM Rode neste computador (o servidor). Os atalhos, a folha para imprimir e o app passam a usar o endereco.
cd /d "%~dp0"
echo.
echo  Endereco oficial do Verificador na rede (o nome que a STI criou),
echo  por exemplo: verificador.eesc.usp.br
echo  Deixe em branco para manter o atual; digite - para remover.
echo.
set "END="
set /p END=  Endereco: 
echo.
echo  Usar a porta 80? Assim o endereco fica sem ":8501" no final.
echo  (so funciona se nenhum outro programa usar a porta 80 neste computador)
set "P80="
set /p P80=  Porta 80? (S/N): 
set PORTA=8501
if /i "%P80%"=="S" set PORTA=80
if "%END%"=="" (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0instalar.ps1" -Servidor -PortaWeb %PORTA%
) else (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0instalar.ps1" -Servidor -Endereco "%END%" -PortaWeb %PORTA%
)
echo.
pause
