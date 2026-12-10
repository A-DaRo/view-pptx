@echo off
rem Double-click this on the VPTOOLS CD: it runs setup.ps1 in a PowerShell window with
rem administrator rights (Windows asks to allow that).
powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process powershell -Verb RunAs -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-NoExit','-File','%~dp0setup.ps1'"
