@echo off
setlocal
cd /d "%~dp0"

set "PYTHON_EXE="
set "RUN_PYTHON="
if "%PYTHON_EXE%"=="" py --version >nul 2>nul && set "PYTHON_EXE=py"
if "%PYTHON_EXE%"=="" python --version >nul 2>nul && set "PYTHON_EXE=python"
if "%PYTHON_EXE%"=="" if exist "%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" set "PYTHON_EXE=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"

if "%PYTHON_EXE%"=="" (
  echo Python nao encontrado. Instale Python 3.11+ ou rode este app em um ambiente com Python.
  pause
  exit /b 1
)

if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" -m pip --version >nul 2>nul
  if not errorlevel 1 set "RUN_PYTHON=.venv\Scripts\python.exe"
) else (
  "%PYTHON_EXE%" -m venv .venv
  if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" -m pip --version >nul 2>nul
    if not errorlevel 1 set "RUN_PYTHON=.venv\Scripts\python.exe"
  )
)

if "%RUN_PYTHON%"=="" (
  echo Ambiente virtual indisponivel; usando dependencias locais em .packages.
  if not exist ".packages\streamlit" (
    "%PYTHON_EXE%" -m pip install --target ".packages" -r requirements.txt
    if errorlevel 1 (
      echo Nao foi possivel instalar as dependencias.
      pause
      exit /b 1
    )
  )
  set "PYTHONPATH=%CD%\.packages;%PYTHONPATH%"
  "%PYTHON_EXE%" -m streamlit run app.py --global.developmentMode=false --server.headless=true --server.port=8502
) else (
  "%RUN_PYTHON%" -m pip install --upgrade pip
  "%RUN_PYTHON%" -m pip install -r requirements.txt
  "%RUN_PYTHON%" -m streamlit run app.py --global.developmentMode=false --server.headless=true --server.port=8502
)
