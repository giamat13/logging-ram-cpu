Set WshShell = CreateObject("WScript.Shell")
WshShell.Run chr(34) & "logging-ram-cpu.bat" & chr(34), 0
Set WshShell = Nothing
