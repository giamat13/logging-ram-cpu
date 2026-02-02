@echo off
setlocal

:: מיקום הקובץ בתיקיית ההורדות
set "downloads=%USERPROFILE%\Downloads"
set "outfile=%downloads%\ram_log.csv"

:: אם הקובץ לא קיים - צור כותרת
if not exist "%outfile%" (
    echo Used_RAM_GB,Used_CPU_Pct > "%outfile%"
)

:loop
:: חישוב שימוש בזיכרון (RAM) ב-GB
for /f %%a in (
    'powershell -nologo -command "$total = (Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory; $free = (Get-CimInstance Win32_OperatingSystem).FreePhysicalMemory * 1024; $used = $total - $free; [math]::Round($used / 1GB, 2)"'
) do set "UsedMemGB=%%a"

:: חישוב שימוש ב-CPU באחוזים
for /f %%a in (
    'powershell -nologo -command "(Get-CimInstance Win32_Processor | Measure-Object -Property LoadPercentage -Average).Average"'
) do set "UsedCPU=%%a%%"

:: הדפסה למסך
echo RAM: %UsedMemGB% GB    CPU: %UsedCPU%

:: כתיבה לקובץ עם סימן %
echo %UsedMemGB%,%UsedCPU% >> "%outfile%"

:: המתנה 10 שניות
timeout /t 10 /nobreak >nul
goto loop
