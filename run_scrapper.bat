@echo off
title SMSU KB Scrapper Utility
echo ======================================================================
echo                  SMSU Knowledge Base Scrapper Setup
echo ======================================================================
echo.

:: Check for python
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not in your PATH.
    echo Please install Python and try again.
    pause
    exit /b
)

echo [1/3] Installing required Python libraries (playwright, python-docx)...
python -m pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo [ERROR] Failed to install requirements.
    pause
    exit /b
)

echo.
echo [2/3] Installing Playwright Chromium browser binaries...
python -m playwright install chromium
if %errorlevel% neq 0 (
    echo [ERROR] Failed to install Playwright browser binaries.
    pause
    exit /b
)

echo.
echo ======================================================================
echo Choose Scrape Mode:
echo ======================================================================
echo 1. Public Scrape (Headless, no login required)
echo 2. Full Enterprise Scrape (Headed, lets you login with StarID & MFA)
echo 3. Scrape Single Webpage (Scrapes any general webpage URL)
echo ======================================================================
set /p choice="Enter choice (1, 2, or 3): "

if "%choice%"=="2" (
    echo.
    echo [3/3] Starting Full Enterprise Authenticated Scrape...
    python scrapper.py auth
) else if "%choice%"=="3" (
    echo.
    set /p target_url="Enter the full URL (e.g. https://example.com): "
    echo [3/3] Scraping webpage...
    python scrapper.py "%target_url%"
) else (
    echo.
    echo [3/3] Starting Public Scrape...
    python scrapper.py public
)

echo.
echo ======================================================================
echo Processing Finished! All Word documents are saved in "scraped_articles"
echo ======================================================================
pause
