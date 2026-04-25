@echo off
echo Starting GP Document Digitization System...
echo.

REM Activate Anaconda environment
call "%USERPROFILE%\anaconda3\Scripts\activate.bat" gp_docs_env

REM Go to drive and run the app
cd /d D:\

python -m gp_document_system.app.ui

pause