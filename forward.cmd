@echo off
REM forward.cmd - Windows CLI wrapper for outlook-fwd
REM Usage examples:
REM   forward.cmd login --account you@organization.com
REM   forward.cmd --to archive@example.com --dry
REM   forward.cmd once --to archive@example.com
REM   forward.cmd seed
REM   forward.cmd loop --to archive@example.com
REM   forward.cmd auto
REM   forward.cmd --help
setlocal
cd /d "%~dp0"
node "%~dp0forward.js" %*
endlocal
