@echo off
setlocal
cd /d "%~dp0"

set "PYTHON_EXE="
if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" -m pip --version >nul 2>nul
  if not errorlevel 1 set "PYTHON_EXE=.venv\Scripts\python.exe"
)
if "%PYTHON_EXE%"=="" py --version >nul 2>nul && set "PYTHON_EXE=py"
if "%PYTHON_EXE%"=="" python --version >nul 2>nul && set "PYTHON_EXE=python"
if "%PYTHON_EXE%"=="" if exist "%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" set "PYTHON_EXE=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"

if "%PYTHON_EXE%"=="" (
  echo Python nao encontrado.
  pause
  exit /b 1
)

if exist ".packages" set "PYTHONPATH=%CD%\.packages;%PYTHONPATH%"
"%PYTHON_EXE%" -m unittest discover -s tests -v
