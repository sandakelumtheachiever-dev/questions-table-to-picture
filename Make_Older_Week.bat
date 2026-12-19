@echo off
cd /d "%~dp0"
echo ==== Make pictures for an OLDER week ====
echo.
set /p SERIES=Which series? (2027 or 2028): 
set /p BAND=Which week, exactly as in Excel (example: Dec 7-13): 
echo.
echo ---- Preview (nothing saved yet) ----
python quiz_pics.py --series %SERIES% --band "%BAND%" --preview
echo.
set /p OK=Type YES to save these pictures (anything else cancels): 
if /i "%OK%"=="YES" (
  python quiz_pics.py --series %SERIES% --band "%BAND%"
) else (
  echo Cancelled. Nothing was changed.
)
echo.
pause
