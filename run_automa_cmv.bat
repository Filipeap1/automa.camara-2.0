@echo off
REM Executa o script automa_cmv_win32.py com o Python padrão
setlocal

REM Ajuste o caminho abaixo se necessário
set SCRIPT=automa_cmv_win32.py

if not exist %SCRIPT% (
  echo Arquivo %SCRIPT% não encontrado.
  pause
  exit /b 1
)

python "%SCRIPT%"

if %errorlevel% neq 0 (
  echo Ocorreu um erro durante a execução.
  pause
  exit /b %errorlevel%
)

echo Concluido.
pause
