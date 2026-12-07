@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==========================================================
echo  CONNECTANT AMB EL COMPTE DE GITHUB: PepAls
echo ==========================================================
echo.
echo 1. Esborrant la sessio antiga de GitHub...
echo protocol=https> "%TEMP%\git_cred_clean.txt"
echo host=github.com>> "%TEMP%\git_cred_clean.txt"
echo.>> "%TEMP%\git_cred_clean.txt"
git credential-manager erase < "%TEMP%\git_cred_clean.txt" 2>nul
git credential reject < "%TEMP%\git_cred_clean.txt" 2>nul
del "%TEMP%\git_cred_clean.txt" 2>nul

echo 2. Ara s'obrira la finestra de GitHub per iniciar sessio amb PepAls...
echo    (Clica "Sign in with your browser" a la finestra que aparegui)
echo.
git remote set-url origin https://PepAls@github.com/PepAls/FCB_ALEVI_2025.git
git push -u origin main

echo.
echo ==========================================================
echo  Si a dalt posa "branch 'main' set up to track...", ja esta!
echo ==========================================================
pause

