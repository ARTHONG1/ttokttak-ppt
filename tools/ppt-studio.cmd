@echo off
"%~dp0..\python\python.exe" -X utf8 "%~dp0..\engine\cli.py" %*
exit /b %errorlevel%
