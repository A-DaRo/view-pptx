@echo off
rem Called by the host through the guest agent (session 0): start the slide show task.
del /q C:\view-pptx\done 2>nul
schtasks /run /tn view-pptx
