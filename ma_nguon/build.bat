@echo off
rem Bien dich DwgDxfConverter.exe bang trinh bien dich C# co san trong .NET Framework 4.x
cd /d "%~dp0"
set CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe
if not exist "%CSC%" (
  echo Khong tim thay csc.exe cua .NET Framework 4.x
  pause
  exit /b 1
)
"%CSC%" /nologo /codepage:65001 /target:winexe /optimize+ /win32icon:app.ico /out:DwgDxfConverter.exe /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Core.dll Program.cs
if errorlevel 1 (
  echo.
  echo BIEN DICH LOI - xem thong bao phia tren.
) else (
  echo.
  echo Xong: %~dp0DwgDxfConverter.exe
)
pause
