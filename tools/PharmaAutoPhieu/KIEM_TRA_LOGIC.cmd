@echo off
setlocal
cd /d "%~dp0"
set "PHARMA_CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if exist "%PHARMA_CSC%" goto check
set "PHARMA_CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%PHARMA_CSC%" exit /b 1
:check
if not exist test-output mkdir test-output
"%PHARMA_CSC%" /nologo /codepage:65001 /target:exe /out:test-output\MacroEngineTests.exe /reference:System.dll /reference:System.Core.dll src\MacroEngine.cs src\ReportPreviewWait.cs src\RptCompletionRules.cs tests\MacroEngineTests.cs
if errorlevel 1 exit /b 1
test-output\MacroEngineTests.exe
if errorlevel 1 exit /b 1
"%PHARMA_CSC%" /nologo /codepage:65001 /target:exe /out:test-output\VoucherRowTests.exe /reference:System.dll,System.Xml.dll src\VoucherRow.cs src\Settings.cs tests\VoucherRowTests.cs
if errorlevel 1 exit /b 1
test-output\VoucherRowTests.exe
if errorlevel 1 exit /b 1
copy /y OpenMcdf.dll test-output\OpenMcdf.dll >nul
if errorlevel 1 exit /b 1
"%PHARMA_CSC%" /nologo /codepage:65001 /target:exe /out:test-output\RptFileTests.exe /reference:OpenMcdf.dll /reference:System.dll /reference:System.Core.dll /reference:System.Xml.dll src\Settings.cs src\RptFile.cs tests\RptFileTests.cs
if errorlevel 1 exit /b 1
test-output\RptFileTests.exe
if errorlevel 1 exit /b 1
copy /y PharmaAutoPhieu_Macro.exe test-output\PharmaAutoPhieu_Macro.exe >nul
if errorlevel 1 exit /b 1
"%PHARMA_CSC%" /nologo /codepage:65001 /target:exe /out:test-output\MacroFormUiTests.exe /reference:PharmaAutoPhieu_Macro.exe,System.dll,System.Drawing.dll,System.Windows.Forms.dll tests\MacroFormUiTests.cs
if errorlevel 1 exit /b 1
test-output\MacroFormUiTests.exe
if errorlevel 1 exit /b 1
"%PHARMA_CSC%" /nologo /codepage:65001 /target:exe /out:test-output\VoucherGridTests.exe /reference:PharmaAutoPhieu_Macro.exe,System.dll,System.Core.dll,System.Drawing.dll,System.Windows.Forms.dll tests\VoucherGridTests.cs
if errorlevel 1 exit /b 1
test-output\VoucherGridTests.exe
if errorlevel 1 exit /b 1
pause
exit /b 0
