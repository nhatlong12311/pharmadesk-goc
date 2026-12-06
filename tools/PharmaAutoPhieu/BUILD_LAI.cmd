@echo off
setlocal
cd /d "%~dp0"
set "PHARMA_CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if exist "%PHARMA_CSC%" goto build
set "PHARMA_CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if exist "%PHARMA_CSC%" goto build
echo Khong tim thay trinh bien dich .NET Framework. Co the dung EXE da co san.
pause
exit /b 1
:build
for %%F in ("%PHARMA_CSC%") do set "PHARMA_WPF=%%~dpFWPF"
"%PHARMA_CSC%" /nologo /codepage:65001 /langversion:5 /target:winexe /platform:anycpu /optimize+ /out:PharmaAutoPhieu_Macro.exe /win32manifest:app.manifest /win32icon:"..\..\PharmaDesk_GopPhieu.ico" /reference:Accessibility.dll /reference:OpenMcdf.dll /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:System.Xml.dll /lib:"%PHARMA_WPF%" /reference:UIAutomationClient.dll /reference:UIAutomationTypes.dll /reference:WindowsBase.dll src\*.cs
if errorlevel 1 goto failed
echo Build thanh cong PharmaAutoPhieu_Macro.exe
pause
exit /b 0
:failed
echo Build that bai. Xem loi phia tren.
pause
exit /b 1
