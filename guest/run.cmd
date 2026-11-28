@echo off
rem Slide-show task (scheduled task "view-pptx", runs in the autologon user's desktop session).
rem The host inserts a CD holding presentation.<ext>, starts this task through the guest agent
rem (start.cmd), and polls for C:\view-pptx\done (poll.cmd), which holds PowerPoint's exit code.
setlocal EnableExtensions
set "D=C:\view-pptx"
call "%D%\config.cmd"
del /q "%D%\done" 2>nul
set "SRC="
set /a n=0
:find
for %%L in (D E F G H I J K L M N O P Q R S T U V W X Y Z) do (
  if exist %%L:\presentation.* for %%F in (%%L:\presentation.*) do set "SRC=%%~fF"
)
if defined SRC goto found
set /a n+=1
if %n% geq 30 goto nomedia
ping -n 2 127.0.0.1 >nul
goto find

:nomedia
>"%D%\done" echo no presentation found on the CD
exit /b 1

:found
for %%F in ("%SRC%") do set "EXT=%%~xF"
set "DST=%TEMP%\view-pptx%EXT%"
copy /y "%SRC%" "%DST%" >nul
if errorlevel 1 (
  >"%D%\done" echo copy from the CD failed
  exit /b 1
)
if not defined PPT (
  >"%D%\done" echo POWERPNT.EXE not configured, run setup.ps1 again
  exit /b 1
)
>>"%D%\log.txt" echo %date% %time% show "%DST%"
start "" /wait "%PPT%" /s "%DST%"
set "RC=%errorlevel%"
>>"%D%\log.txt" echo %date% %time% PowerPoint exited %RC%
>"%D%\done" echo %RC%
