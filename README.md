# Plataforma pastoral — Iglesia Bautista Bethel Echegaray

Gestión de personas, asistencia, importación desde Excel, reportes descargables
y sistema de usuarios con contraseña.

## Qué incluye
- **Acceso con usuario y contraseña** (roles: administrador y líder)
- **Personas**: directorio con búsqueda, filtros, ficha individual y notas pastorales
- **Importar Excel**: plantilla descargable; si la persona ya existe se actualiza, no se duplica
- **Asistencia**: registrar servicios y pasar lista desde el celular
- **Reportes**: directorio, visitantes y asistencia en Excel + resumen mensual del pastor en PDF
- **Panel de resumen**: asistencia reciente, visitantes de los últimos 30 días y cumpleaños del mes

## Primer acceso
- Usuario: `admin`
- Contraseña: `bethel2026` (o la variable de entorno `ADMIN_PASSWORD` si la defines)

**IMPORTANTE: cambia esta contraseña de inmediato** desde tu nombre (arriba a la derecha)
→ Cambiar contraseña. Luego crea los usuarios de los demás líderes en la pestaña Usuarios.

## Correr en tu computadora (pruebas)
```bash
pip install -r requirements.txt
python app.py
```
Abre http://localhost:5000

## Desplegar en Render (igual que el bot de WhatsApp)
1. Sube esta carpeta a un repositorio de GitHub.
2. En Render: **New → Web Service** y conecta el repositorio.
3. Configuración:
   - Build command: `pip install -r requirements.txt`
   - Start command: `gunicorn app:app`
4. Variables de entorno:
   - `SECRET_KEY` → una cadena larga y aleatoria (obligatoria en producción)
   - `ADMIN_PASSWORD` → contraseña inicial del admin (opcional)
   - `DATABASE_URL` → la URL de una base **PostgreSQL de Render** (ver abajo)
5. Crea la base: **New → PostgreSQL** (plan gratuito sirve para empezar),
   copia su "Internal Database URL" y pégala como `DATABASE_URL` en el web service.

> Sin `DATABASE_URL` la app usa SQLite (un archivo local). Funciona para probar,
> pero en Render el disco se borra con cada despliegue: para uso real usa PostgreSQL.

## Formato del Excel de importación
Columnas (solo **Nombre** es obligatoria):

| Nombre | Teléfono | Email | Estado | Ministerio | Fecha de nacimiento (DD/MM/AAAA) | Notas |
|--------|----------|-------|--------|------------|----------------------------------|-------|

- Estado: `Miembro`, `Asistente` o `Visitante`
- La coincidencia para actualizar es por teléfono primero y por nombre después

## Estructura
```
app.py            # Toda la lógica (Flask + SQLAlchemy)
templates/        # Pantallas (HTML)
static/           # Estilos y logo
requirements.txt  # Dependencias
```
