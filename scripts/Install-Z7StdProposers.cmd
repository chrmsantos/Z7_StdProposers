@echo off
setlocal
rem =========================================================================
rem Z7_StdProposers - instalador do complemento do Word (sem admin)
rem Uso:
rem   Install-Z7StdProposers.cmd                instala o complemento
rem   Install-Z7StdProposers.cmd -CheckOnly     apenas verifica o ambiente
rem   Install-Z7StdProposers.cmd -BuildOnly     apenas gera o .dotm
rem   Install-Z7StdProposers.cmd -Uninstall     remove o complemento
rem =========================================================================
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-Z7StdProposers.ps1" %*
exit /b %ERRORLEVEL%
