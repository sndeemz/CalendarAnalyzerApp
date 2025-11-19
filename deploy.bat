@echo off
echo Deploying Calendar Analyzer...
C:\Users\sndeemz\.nuget\packages\clowd.squirrel\2.11.1\tools\Squirrel.exe releasify --package="Deployment\GeneratedNugets\CalendarAnalyzer.1.0.0.nupkg" --releaseDir="Deployment\Releases" --allowUnaware --msi=x64 --framework-version=8.0.0
echo Deployment complete!
pause