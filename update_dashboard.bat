@echo off
REM Madrassah Project dashboard - rebuild and publish. Add "nopush" to rebuild only.
cd /d "%~dp0"
python build_dashboard.py || (echo. & echo BUILD FAILED & pause & exit /b 1)
if /i "%1"=="nopush" (echo Built only - not pushed. & pause & exit /b 0)
git add -A
git diff --cached --name-only | findstr /i /r "\.csv \.dta \.xls password" >nul && (echo STOP: a data or password file is staged. & git reset >nul & pause & exit /b 1)
git diff --cached --quiet && (echo No changes - dashboard already up to date. & pause & exit /b 0)
git commit -m "Daily data refresh: %date% %time%"
git push origin main || (echo PUSH FAILED - check internet / GitHub login & pause & exit /b 1)
echo Done. Live in about 1 minute at https://madrassah.project.rs.org.pk
pause
