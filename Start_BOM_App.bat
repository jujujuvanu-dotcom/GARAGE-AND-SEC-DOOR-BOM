@echo off
:: Move into the folder where your code lives
cd /d "C:\Users\admin\OneDrive\Desktop\app.py"

:: Activate your virtual environment
call .venv\Scripts\activate

:: Open the browser
start http://127.0.0.1:8080

:: Run the app using the 'python' command inside the venv
python app.py

pause