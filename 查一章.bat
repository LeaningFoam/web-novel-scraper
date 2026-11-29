@echo off
cd /d "%~dp0"
chcp 65001 >nul
title Chapter Check

if exist "python_path.txt" goto usefile
where python >nul 2>nul && goto usepython
where py >nul 2>nul && goto usepy
goto nopy

:usefile
set /p PY=<python_path.txt
"%PY%" -X utf8 "查一章.py" %*
goto done

:usepython
python -X utf8 "查一章.py" %*
goto done

:usepy
py -3 -X utf8 "查一章.py" %*
goto done

:nopy
echo.
echo [ERROR] Python not found.
echo.
echo   1. Install Python 3.9+ from https://www.python.org/downloads/
echo      and tick "Add python.exe to PATH" during install
echo   2. Or create a file named python_path.txt in this folder,
echo      containing the full path to python.exe on a single line
echo.
pause
exit /b 1

:done
echo.
pause
