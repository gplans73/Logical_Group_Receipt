@echo off
echo Stopping any Logical Group Receipt Processor web server on ports 8765-8815...
for /L %%p in (8765,1,8815) do (
  for /f "tokens=5" %%a in ('netstat -ano ^| findstr :%%p') do (
    echo Stopping PID %%a on port %%p
    taskkill /PID %%a /F
  )
)
echo Done.
pause
