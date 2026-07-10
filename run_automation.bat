@echo off

title Data Automation Engine



color 0A



echo ==================================================

echo         E-Commerce Data Cleaner Automation

echo ==================================================

echo.

echo Checking Python installation...

echo.



:: Check Python

python --version >nul 2>&1



IF %ERRORLEVEL% NEQ 0 (

    echo ERROR: Python is not installed or not added to PATH.

    echo.

    pause

    exit

)



echo Python detected successfully.

echo.

echo Processing data.... Please wait.

echo.



:: Run cleaner.py from App_Engine folder

python "%~dp0App_engine\cleaner.py"



echo.

echo ==================================================

echo Process Finished Successfully!

echo Output File:

echo Cleaned_Business_Report.xlsx

echo ==================================================

echo.



pause

exit my exe file is not opning 

