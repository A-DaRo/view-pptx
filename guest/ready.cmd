@echo off
rem Exit 0 once a user desktop (explorer.exe) is running.
tasklist /nh /fi "imagename eq explorer.exe" | find /i "explorer.exe" >nul
