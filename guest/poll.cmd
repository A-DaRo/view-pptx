@echo off
rem Exit 3 while the slide show runs; otherwise print the result (PowerPoint's exit code).
if exist C:\view-pptx\done (
  type C:\view-pptx\done
  exit /b 0
)
exit /b 3
