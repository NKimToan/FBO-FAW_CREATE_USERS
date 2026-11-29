@echo off
setlocal
REM Build FBO_CreateUser.exe bang csc.exe co san trong .NET Framework 4.5+ (khong can Visual Studio)
cd /d "%~dp0"

set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%CSC%" (
    echo Khong tim thay csc.exe - hay cai .NET Framework 4.5 tro len.
    pause
    exit /b 1
)

"%CSC%" /nologo /target:winexe /codepage:65001 /optimize+ /platform:anycpu ^
 /out:FBO_CreateUser.exe ^
 /r:System.dll /r:System.Core.dll /r:System.Data.dll /r:System.Drawing.dll ^
 /r:System.Windows.Forms.dll /r:System.Xml.dll /r:System.Xml.Linq.dll /r:System.IO.Compression.dll ^
 src\*.cs

if errorlevel 1 (
    echo.
    echo BUILD THAT BAI - xem loi o tren.
    pause
    exit /b 1
)

echo.
echo BUILD THANH CONG: FBO_CreateUser.exe
pause
