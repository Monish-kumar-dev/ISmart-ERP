@echo off
setlocal
pushd "%~dp0" || exit /b 1
set "COMPILER=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%COMPILER%" set "COMPILER=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%COMPILER%" (
    echo Windows .NET Framework C# compiler was not found.
    goto failed
)
set "THEME=..\ErpAppearance.cs"
if exist "ErpAppearance.cs" set "THEME=ErpAppearance.cs"
if not exist "%THEME%" goto missing
if not exist "ThemeCheck.cs" goto missing
set "ISMART_THEME_SKIP="
set "MODE=%ISMART_THEME%"
if not defined MODE set "MODE=Teal"
if not exist "bin" mkdir "bin"
echo Compiling only the appearance layer and UI check...
"%COMPILER%" /nologo /noconfig /codepage:65001 /target:exe /out:"bin\ThemeCheck.exe" /reference:System.dll,System.Core.dll,System.Drawing.dll,System.Windows.Forms.dll,System.Data.dll,System.Xml.dll "%THEME%" ThemeCheck.cs
if errorlevel 1 goto failed
for %%A in (Classic Teal Blue Violet) do (
    set "ISMART_THEME=%%A"
    "bin\ThemeCheck.exe" --check
    if errorlevel 1 goto failed
)
set "ISMART_THEME=%MODE%"
if /i "%~1"=="--check" goto done
echo Opening the sample window. Close it when finished.
"bin\ThemeCheck.exe"
if errorlevel 1 goto failed
:done
popd
exit /b 0
:missing
echo Missing ErpAppearance.cs or ThemeCheck.cs.
:failed
echo Check failed. Keep the production ERP unchanged.
popd
exit /b 1
