@echo off
echo Building application...

REM Try different MSBuild locations
if exist "C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe" (
    "C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe" CalendarAnalyzer.MVVM.csproj -p:Configuration=Release
) else if exist "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe" (
    "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe" CalendarAnalyzer.MVVM.csproj -p:Configuration=Release
) else if exist "C:\Program Files\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe" (
    "C:\Program Files\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe" CalendarAnalyzer.MVVM.csproj -p:Configuration=Release
) else (
    echo MSBuild not found. Please build in Visual Studio first.
    pause
    exit /b 1
)

echo Creating NuGet package...
C:\Users\sndeemz\.nuget\packages\nuget.commandline\7.0.0\tools\NuGet.exe pack Releasespec.nuspec -OutputDirectory "Deployment\GeneratedNugets"

echo Deploying Calendar Analyzer...
C:\Users\sndeemz\.nuget\packages\clowd.squirrel\2.11.1\tools\Squirrel.exe releasify --package="Deployment\GeneratedNugets\CalendarAnalyzer.1.0.0.nupkg" --releaseDir="Deployment\Releases" --allowUnaware --msi=x64 --framework-version=8.0.0

echo Deployment complete!
pause