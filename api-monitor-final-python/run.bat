@echo off
title API Monitor — All Services
color 0A
echo.
echo  ============================================
echo   API MONITOR — Starting All Services
echo  ============================================
echo.

:: Find base directory
set "BASE=%~dp0"

if exist "%BASE%backend\main.py" (
    set "ROOT=%BASE%"
) else if exist "%BASE%api-monitor-final-python\backend\main.py" (
    set "ROOT=%BASE%api-monitor-final-python\"
) else (
    echo ERROR: Cannot find project folder.
    echo Please run this bat file from inside the extracted zip folder.
    pause
    exit /b 1
)

echo  Found project at: %ROOT%
echo.

:: Start Students API (port 8081)
echo  Starting Students API on port 8081...
start "Students API :8081" cmd /k "cd /d "%ROOT%students-api" && python -m uvicorn main:app --reload --port 8081"

timeout /t 2 /nobreak >nul

:: Start HR API (port 8082)
echo  Starting HR API on port 8082...
start "HR API :8082" cmd /k "cd /d "%ROOT%hr-api" && python -m uvicorn main:app --reload --port 8082"

timeout /t 2 /nobreak >nul

:: Start Finance API (port 8083)
echo  Starting Finance API on port 8083...
start "Finance API :8083" cmd /k "cd /d "%ROOT%finance-api" && python -m uvicorn main:app --reload --port 8083"

timeout /t 2 /nobreak >nul

:: Start Main Backend (port 8000)
echo  Starting Main Backend on port 8000...
echo.
echo  ============================================
echo   All 4 services started in separate windows
echo   Open frontend\index.html in your browser
echo  ============================================
echo.

cd /d "%ROOT%backend"
python -m uvicorn main:app --reload --port 8000

pause