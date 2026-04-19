@echo off
setlocal

cd /d "%~dp0"

set "PYTHON_EXE="

if defined CONDA_PREFIX (
  if exist "%CONDA_PREFIX%\python.exe" (
    set "PYTHON_EXE=%CONDA_PREFIX%\python.exe"
  )
)

if not defined PYTHON_EXE (
  if exist "%USERPROFILE%\anaconda3\envs\analytics\python.exe" (
    set "PYTHON_EXE=%USERPROFILE%\anaconda3\envs\analytics\python.exe"
  )
)

if not defined PYTHON_EXE (
  for /f "delims=" %%I in ('where python 2^>nul') do (
    if not defined PYTHON_EXE set "PYTHON_EXE=%%I"
  )
)

if not defined PYTHON_EXE (
  echo Python executable not found.
  echo Activate your conda env or install Python.
  pause
  exit /b 1
)

echo [1/2] Installing/updating dependencies...
call "%PYTHON_EXE%" -m pip install --upgrade pip
if errorlevel 1 (
  echo Failed to upgrade pip.
  pause
  exit /b 1
)

call "%PYTHON_EXE%" -m pip install -r requirements.txt
if errorlevel 1 (
  echo Failed to install dependencies.
  pause
  exit /b 1
)

echo [2/2] Starting Streamlit app...
call "%PYTHON_EXE%" -m streamlit run app.py

endlocal
