# TUPI | Gestión de activos TI

## Instalación local (Windows / PowerShell)
1. Crear una hoja de Google Sheets vacía. Copiar el ID entre /d/ y /edit de su URL.
2. En Google Cloud crear una cuenta de servicio, habilitar Google Sheets API y descargar su clave JSON como `credenciales.json` en esta carpeta. Compartir la hoja con el correo client_email de esa cuenta como editor.
3. Ejecutar:
```
py -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
Copy-Item .env.example .env
```
4. Editar .env: completar GOOGLE_SHEET_ID, APP_PASSWORD (contraseña fuerte) y SECRET_KEY (generar con `py -c "import secrets; print(secrets.token_hex(32))"`).
5. Ejecutar `.venv\Scripts\python app.py` y abrir http://127.0.0.1:8085. Las pestañas se crean automáticamente. Agregar departamentos y técnicos en Configuración antes de registrar equipos.

## Render
Subir a GitHub privado sin .env ni credenciales.json. Crear Web Service Python en Render, build `pip install -r requirements.txt`, start `gunicorn --workers 1 --threads 2 --timeout 120 app:app`. Variables: GOOGLE_SHEET_ID, GOOGLE_CREDENTIALS_JSON (contenido completo del JSON), APP_PASSWORD, SECRET_KEY. Usar una sola instancia para limitar conflictos de escritura. No editar las hojas directamente mientras se usa la aplicación. Mantener copias de seguridad. No compartir el acceso públicamente: contiene datos personales. La contraseña es compartida; el técnico se declara manualmente y no constituye auditoría autenticada individual. La caché dura hasta 20 segundos para cambios externos. Google Sheets tiene cuotas y no ofrece transacciones entre pestañas; una interrupción puede dejar operaciones parciales. Los gráficos requieren acceso al CDN Chart.js. Los informes exportan el inventario filtrado, no todo el historial. El sistema no incluye datos reales ni credenciales. 
