@echo off
chcp 65001 >nul
REM ================================================================
REM  Publicar informe - Golty
REM  Sube a GitHub los Excel de la carpeta "datos" y cualquier cambio
REM  del informe. GitHub Actions publica la pagina en 1-2 minutos.
REM  Requisito: Git instalado y este repositorio clonado (GitHub Desktop sirve).
REM ================================================================
cd /d "%~dp0"
git --version >nul 2>&1 || (echo No se encontro Git. Instale Git o use GitHub Desktop. & pause & exit /b 1)
echo Descargando cambios recientes...
git pull --rebase --autostash
git add datos index.html logo-golty.png scripts .github README.md
git diff --cached --quiet && (echo No hay cambios para publicar. & pause & exit /b 0)
git commit -m "Actualizar informe %date% %time:~0,5%"
git push || (echo No se pudo subir. Revise su conexion o sus credenciales de GitHub. & pause & exit /b 1)
echo.
echo Listo. En 1-2 minutos el informe estara actualizado en GitHub Pages.
pause
