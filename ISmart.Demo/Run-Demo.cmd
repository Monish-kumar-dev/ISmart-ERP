@echo off
setlocal
pushd "%~dp0" || exit /b 1
for %%F in (Program.cs ErpScreens.cs ErpCatalog.cs ItemMaster.cs CustomerMaster.cs) do if not exist "%%F" goto failed
set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%CSC%" goto sdk
if not exist "bin\Standalone" mkdir "bin\Standalone"
echo Building the offline demo...
"%CSC%" /nologo /noconfig /codepage:65001 /target:winexe /out:"bin\Standalone\ISmartDemo.exe" /reference:System.dll,System.Core.dll,System.Drawing.dll,System.Windows.Forms.dll,System.Xml.dll Program.cs ErpScreens.cs ErpCatalog.cs ItemMaster.cs CustomerMaster.cs
if errorlevel 1 goto failed
echo Checking sample data and validation...
start "" /wait "bin\Standalone\ISmartDemo.exe" --self-test
if errorlevel 1 goto failed
echo Checks passed. Starting ISmart...
start "" "bin\Standalone\ISmartDemo.exe"
goto done
:sdk
dotnet run --project ISmart.Demo.csproj -- --self-test
if errorlevel 1 goto failed
dotnet run --project ISmart.Demo.csproj
if errorlevel 1 goto failed
:done
popd
exit /b 0
:failed
echo Please check the error above. You can also run dotnet run with the .NET 10 SDK.
pause
popd
exit /b 1
