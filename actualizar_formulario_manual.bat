@echo off
REM actualizar_formulario_manual.bat
REM ---------------------------------
REM Version "para hacer doble clic" de actualizar_formulario_diario.bat.
REM No reemplaza la tarea programada de la 1pm -- solo la deja disponible
REM para correrla a mano cuando Valeria quiera, sin abrir una terminal ni
REM escribir comandos. Llama al mismo script de siempre (asi que hace
REM exactamente lo mismo: git pull, lee el Formulario, actualiza el
REM dashboard, sube los cambios a GitHub) y al final deja la ventana
REM abierta para que se pueda leer el resultado antes de que se cierre.
cd /d "%~dp0"

call actualizar_formulario_diario.bat

echo.
echo ============================================
echo Proceso terminado. Revisa los mensajes de arriba.
echo Si dice "OK -- cambios subidos a GitHub" o
echo "no hubo cambios que subir", todo salio bien.
echo ============================================
echo.
pause
