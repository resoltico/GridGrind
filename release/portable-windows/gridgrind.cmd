@echo off
rem Runs GridGrind from this package where gridgrind.exe cannot run, such as Windows with
rem Smart App Control enforced. GridGrind reads each argument's full Unicode text from the
rem process command line, so this script passes the arguments through unchanged.
setlocal DisableDelayedExpansion
set "_gridgrind_home=%~dp0.."
rem cmd.exe resolves %~dp0 against the working directory for a quoted name found on PATH.
if not exist "%_gridgrind_home%\lib\gridgrind.jar" for %%I in ("%~n0.cmd") do set "_gridgrind_home=%%~dp$PATH:I.."
"%_gridgrind_home%\runtime\bin\java.exe" -jar "%_gridgrind_home%\lib\gridgrind.jar" %*
