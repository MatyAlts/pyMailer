# Mailer de recordatorios

Este script envía correos a los alumnos con actividades pendientes, leyendo desde una planilla Excel `.xlsx` ubicada en la misma carpeta.

## Requisitos
- Python 3.9+
- Tener un archivo `.xlsx` con encabezados que incluyan "Alumno", "Email" y "Pendientes" (acepta variaciones como "Pendiente(s)"). La hoja activa será usada.
- Cuenta Gmail del remitente con 2FA activado y Contraseña de aplicación.

## Configuración
1. Crear el archivo `.env` a partir de `.env.example` y completar:
   - `SENDER_EMAIL`: tu mail de Gmail (ej.: tuusuario@gmail.com)
   - `SENDER_PASSWORD`: tu Contraseña de aplicación de Gmail
   - `MATERIA`: nombre de la materia
   - Opcional: `SMTP_SERVER`, `SMTP_PORT`, `ASUNTO` (por defecto ya apuntan a Gmail)

Cómo crear una Contraseña de aplicación en Gmail:
1) Activá la Verificación en dos pasos (2FA) en tu Cuenta de Google.
2) En Seguridad > Contraseñas de aplicaciones, generá una para "Mail" en "Windows Computer" (o similar). Acceso directo: https://myaccount.google.com/apppasswords
3) Pegá esa contraseña (16 caracteres sin espacios) en `SENDER_PASSWORD`.

## Instalación de dependencias
```python
pip install -r requirements.txt
```

## Uso
- Colocar el `.xlsx` en la carpeta del script (ya hay uno de ejemplo) o indicar la ruta con `--file`.
- Ejecutar primero en modo vista previa para verificar:
```python
python main.py --dry-run
```
- Enviar correos reales:
```python
python main.py
```

### Opciones
- `--file` / `-f`: ruta al `.xlsx` a usar.
- `--dry-run`: no envía, solo muestra el contenido de cada mensaje.
- `--limit N`: limita la cantidad de emails procesados.

## Formato del mensaje
```html
<p>Hola <b>{nombres apellido}</b>,</p>

<p>Detectamos que tenés {pendientes} actividades pendientes en la materia <strong>{materia}</strong>.</p>
<p>Por favor, ingresá al campus y completá las tareas para mantenerte al día.</p>
<hr>

<p>-Quedamos a disposición, Saludos,<br>
-------------------------------------   
<br>
<p><b>UTN-TUP AD</b> </p>
<p>Equipo docente</p>
```

El script interpretará la columna "Alumno" en formato `Apellido, Nombres`. Si el formato no coincide, usará el valor completo como nombres.

## Notas
- Con Gmail no se puede usar la "contraseña normal" cuando 2FA está activo; siempre usá Contraseña de aplicación.
- El script omite filas sin email válido o con `Pendientes <= 0`.
- La validación de email es básica.
