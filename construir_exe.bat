@echo off
REM ---------------------------------------------------------------------------
REM  Genera dist\word2pdf.exe : un solo archivo, sin instalar nada en la maquina
REM  donde se use. Requiere Python en esta maquina, no en la del usuario final.
REM
REM  Uso:  construir_exe.bat
REM ---------------------------------------------------------------------------
setlocal

set "PY=py -3"
where py >nul 2>&1 || set "PY=python"

echo.
echo === Instalando lo necesario para construir ===
%PY% -m pip install --upgrade --quiet pyinstaller pikepdf pillow pywin32 numpy || goto :error

echo.
echo === Construyendo word2pdf.exe ===
%PY% -m PyInstaller ^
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

:error
echo.
echo *** La construccion fallo. Revisa el mensaje de arriba. ***
exit /b 1

:fin
endlocal
