Set WshShell = CreateObject("WScript.Shell")
WshShell.Run chr(34) & "C:\BatCMD\cmds\logging-ram-cpu\logging-ram-cpu.bat" & chr(34), 0
Set WshShell = Nothing
