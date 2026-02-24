@echo off
REM Compilar Equipark en un SOLO .EXE (onefile) incluyendo mod_* y con dashboard_app_fixed.py
REM 1) Copia dashboard_app_fixed.py encima de dashboard_app.py (o ajusta tu entrypoint si usas dashboard)
REM 2) Ejecuta este .bat desde la carpeta del proyecto

py -m pip install --upgrade pyinstaller >NUL 2>&1

pyinstaller --noconfirm --clean --onefile --windowed ^
  --name Equipark ^
  --icon "icono.ico" ^
  --add-data "assets;assets" ^
  --add-data "app_config.json;." ^
  --add-data "sedes_config.json;." ^
  --add-data "sedes.json;." ^
  --add-data "licencia.json;." ^
  --add-data "fondo_vehiculos.jpg;." ^
  --add-data "icon_lock.png;." ^
  --add-data "icon_user.png;." ^
  --add-data "logo_empresa.png;." ^
  --add-data "login_left_bg.png;." ^
  --hidden-import fdb ^
  --hidden-import customtkinter ^
  --hidden-import PIL ^
  --hidden-import PIL.Image ^
  --hidden-import module_registry ^
  login_app.py

echo.
echo Listo. Tu EXE queda en: dist\Equipark.exe
pause
