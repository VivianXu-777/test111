@echo off
setlocal

cd /d "%~dp0\.."

if not exist ".venv" (
  py -m venv .venv
)

call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m pip install -r requirements-build.txt
python -m pip install -e .

pyinstaller ^
  --noconfirm ^
  --clean ^
  --windowed ^
  --name memoq-qa-tool ^
  --paths src ^
  launch_gui.py

echo.
echo Build complete. EXE output: dist\memoq-qa-tool\memoq-qa-tool.exe
endlocal
