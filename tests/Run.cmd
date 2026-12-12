@echo off
setlocal
pushd "%~dp0" || exit /b 1
set "testExe=%TEMP%\OfficeChannelTests-%RANDOM%-%RANDOM%.exe"
"%SystemRoot%\Microsoft.NET\Framework\v4.0.30319\csc.exe" /nologo /target:exe /platform:anycpu /main:OfficeChannels.Tests /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /out:"%testExe%" ..\source\Office.cs ..\source\CloudChannel.cs ..\source\Window.cs Tests.cs
if errorlevel 1 exit /b 1
"%testExe%"
set "result=%errorlevel%"
del /q "%testExe%"
popd
exit /b %result%
