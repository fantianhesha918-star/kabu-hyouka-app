@echo off
rem Publish records.json / index.html to GitHub Pages (phone view)
cd /d "%~dp0"
git add docs
git commit -m "update records"
git push
echo.
echo Done. Wait about 1 minute, then reload the page on your phone.
pause
