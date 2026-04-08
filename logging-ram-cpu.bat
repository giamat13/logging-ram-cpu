@echo off
setlocal

:: מיקום הקובץ בתיקיית ההורדות
set "downloads=%USERPROFILE%\Downloads"
set "outfile=%downloads%\ram_log.csv"

:: קבלת פרמטר אינטרוול (שניות)
set "interval=%~1"
if "%interval%"=="" set "interval=10"
if %interval% LSS 1 set "interval=10"

:: אם הקובץ לא קיים - צור כותרת
if not exist "%outfile%" (
    echo Timestamp,Used_RAM_GB,Used_CPU_Pct > "%outfile%"
)

:loop
:: בדיקה אם הקובץ עדיין קיים - אם נמחק, צא
if not exist "%outfile%" goto end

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

:: עריכת תאריך ושעה
for /f "usebackq" %%t in (`powershell -nologo -command "Get-Date -Format 'yyyy-MM-dd HH:mm:ss'"`) do set "timestamp=%%t"

:: כתיבה לקובץ עם סימן %
echo %timestamp%,%UsedMemGB%,%UsedCPU% >> "%outfile%"

:: המתנה %interval% שניות
timeout /t %interval% /nobreak >nul
goto loop

:end
echo Logging stopped because the output file was deleted.
pause
