@echo off
setlocal
pushd "%~dp0" || exit /b 1
"%SystemRoot%\Microsoft.NET\Framework\v4.0.30319\csc.exe" /nologo /target:winexe /platform:anycpu /optimize+ /win32manifest:app.manifest /win32icon:switch.ico /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /out:"..\Office Channel Switcher.exe" Office.cs CloudChannel.cs Window.cs
set "buildResult=%errorlevel%"
popd
exit /b %buildResult%
