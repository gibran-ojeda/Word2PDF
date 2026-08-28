@echo off
REM ---------------------------------------------------------------------------
REM  Genera dist\word2pdf.exe a partir del codigo de esta carpeta.
REM
REM  Crea el entorno virtual .venv si no existe, instala ahi
REM  requirements-dev.txt y construye con PyInstaller. El .exe resultante NO
REM  necesita Python ni el venv: lleva todo dentro.
REM
REM  Uso:  construir_exe.bat
REM ---------------------------------------------------------------------------
setlocal
cd /d "%~dp0"

set "VENV=.venv\Scripts\python.exe"

if exist "%VENV%" goto :con_venv

echo.
echo === Creando el entorno virtual .venv ===
where py >nul 2>&1
if errorlevel 1 (python -m venv .venv) else (py -3 -m venv .venv)
if not exist "%VENV%" goto :sin_python

:con_venv
echo.
echo === Instalando dependencias en .venv ===
"%VENV%" -m pip install --upgrade --quiet pip || goto :error
"%VENV%" -m pip install --quiet -r requirements-dev.txt || goto :error

echo.
echo === Construyendo word2pdf.exe ===
REM  --collect-all pikepdf : arrastra sus DLL, que el analisis no ve solas.
REM  --hidden-import       : win32com, pythoncom y restaurar_imagenes se
REM                          importan dentro de funciones.
"%VENV%" -m PyInstaller ^
  --onefile ^
  --console ^
  --name word2pdf ^
  --clean --noconfirm ^
  --collect-all pikepdf ^
  --hidden-import win32com.client ^
  --hidden-import pythoncom ^
  --hidden-import restaurar_imagenes ^
  word2pdf.py || goto :error

echo.
echo === Listo: dist\word2pdf.exe ===
dir /b dist\word2pdf.exe
goto :fin

:sin_python
echo.
echo *** No encontre Python. Instalalo desde https://www.python.org  ***
echo *** (marca "Add python.exe to PATH") y vuelve a ejecutar esto.  ***
exit /b 1

:error
echo.
echo *** La construccion fallo. Revisa el mensaje de arriba. ***
exit /b 1

:fin
endlocal
