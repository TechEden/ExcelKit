@echo off
setlocal

cd /d "%~dp0\.."

if not defined PYTHON_BIN set PYTHON_BIN=python
if not defined VENV_DIR set VENV_DIR=%CD%\.venv

if not exist "%VENV_DIR%" (
    echo Creating local Python virtual environment...
    "%PYTHON_BIN%" -m venv "%VENV_DIR%"
    if errorlevel 1 goto error
)

call "%VENV_DIR%\Scripts\activate.bat"
if errorlevel 1 goto error

echo Installing Python dependencies...
python -m pip install --upgrade pip
if errorlevel 1 goto error
python -m pip install -r requirements.txt
if errorlevel 1 goto error

if not defined APP_DATA_DIR set APP_DATA_DIR=%CD%
if not defined FLASK_HOST set FLASK_HOST=127.0.0.1
if not defined FLASK_PORT set FLASK_PORT=5001
if not defined FLASK_DEBUG set FLASK_DEBUG=0

echo Starting Excel batch tool...
echo Open http://%FLASK_HOST%:%FLASK_PORT% in your browser.
python app.py
goto end

:error
echo Startup failed. Please check Python and pip output above.
pause
exit /b 1

:end
pause
