@echo off
rem Publish records.json / index.html to GitHub Pages (phone view)
cd /d "%~dp0"
where node >nul 2>nul
if errorlevel 1 (
  echo [WARN] node not found: skipping the paste-parsing tests.
) else (
  node run_tests.js
  if errorlevel 1 (
    echo.
    echo [STOP] Tests failed. Not published. Please tell Claude.
    pause
    exit /b 1
  )
)
if exist check_records.js (
  where node >nul 2>nul
  if not errorlevel 1 (
    node check_records.js
    if errorlevel 1 (
      pause
      exit /b 1
    )
  )
)
if exist stamp_version.js (
  where node >nul 2>nul
  if not errorlevel 1 node stamp_version.js
)
rem pull first: records may have been published from the app
git pull --rebase --autostash
git add docs
git commit -m "update records"
git push
echo.
echo Done. Wait about 1 minute, then reload the page on your phone.
pause
