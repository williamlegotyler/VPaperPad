@echo off

IF EXIST "C:\Windows\SysWOW64\regsvr32.exe" (
"C:\Windows\SysWOW64\regsvr32" "%~dp0Kixforms.dll"
) ELSE (
regsvr32 "Kixforms.dll"
)