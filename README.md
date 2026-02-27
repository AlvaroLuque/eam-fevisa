# EAM FEVISA — Enterprise Asset Management

Sistema de gestión de activos empresariales para FEVISA Mexicali.
Compatible con las plantillas de carga de datos del EAM QAD.

## 🚀 Despliegue en EasyPanel

### Opción 1: Desde GitHub (recomendada)

1. Sube este directorio a un repo de GitHub
2. En EasyPanel → **New Project** → **App** → **GitHub**
3. Selecciona el repo
4. Build: **Dockerfile**
5. Puerto: **3000**
6. Agrega un **Volume**:
   - Mount Path: `/app/db`
   - Esto persiste la base de datos entre reinicios
7. Deploy

### Opción 2: Docker directo

```bash
# En tu servidor
git clone <tu-repo> eam-fevisa
cd eam-fevisa
docker compose up -d
```

### Opción 3: EasyPanel con Docker Compose

1. En EasyPanel → **New Project** → **Docker Compose**
2. Pega el contenido de `docker-compose.yml`
3. Deploy

## 📱 Instalar como App en Celular

Una vez desplegado:
1. Abre la URL del servidor en Chrome (Android) o Safari (iOS)
2. **Android**: Toca menú → "Instalar app" o "Agregar a pantalla de inicio"
3. **iPhone**: Toca compartir (↑) → "Agregar a pantalla de inicio"

## 📊 Cargar Datos desde Plantillas Excel

El sistema acepta las plantillas originales de FEVISA:

| Plantilla | Hojas que procesa | Datos |
|-----------|-------------------|-------|
| `PLANTILLA_DE_EQUIPOS_14JUL.xls` | Equipment, EQ_BOM, EQ_UOM | 5,400+ equipos |
| `01_-_Plantilla_de_Partes_14_JUL.xlsx` | Parts, PARTS_LOC, PARTS_VEND | 36,000+ partes |
| `PMS_GENERAL_nivelacion_de_consecutivos.xls` | prevent_maint, pm_instr, pm_parts | 3,700+ PMs |
| `Plantilla_de_empleados_22jul16.xlsx` | Hoja1 (plantilla), Hoja2 (datos) | 45 empleados |
| `DEPARTAMENTOS_14JUL.xls` | departamentos | 29 departamentos |
| `USUARIOS.xls` | user, user_sec, user_role | 170 usuarios |

### Cómo cargar:
1. Abre la app → pestaña **Cargar**
2. Selecciona el archivo Excel
3. El sistema auto-detecta las hojas y columnas
4. Muestra resultados: registros procesados, insertados, errores

## 🔗 API Endpoints

```
GET    /api/dashboard              — KPIs y estadísticas generales
GET    /api/equipment?search=&limit=&offset=  — Listar equipos
GET    /api/equipment/:id          — Detalle de equipo
POST   /api/equipment              — Crear equipo
PUT    /api/equipment/:id          — Actualizar equipo
DELETE /api/equipment/:id          — Eliminar equipo
GET    /api/export/equipment       — Exportar a Excel

# Misma estructura para:
/api/parts, /api/pm, /api/employees, /api/departments,
/api/users, /api/workorders, /api/service-requests

POST   /api/upload                 — Subir plantilla (auto-detect)
POST   /api/upload/:module         — Subir para módulo específico
GET    /api/uploads                — Historial de cargas
GET    /api/template/:module       — Descargar plantilla vacía
```

## 🏗️ Arquitectura

```
┌─────────────────────────────────────┐
│          PWA Mobile App             │
│   (HTML/CSS/JS — index.html)        │
│   Instalable en Android/iOS         │
├─────────────────────────────────────┤
│         Express.js API              │
│   CRUD + Upload + Export            │
├─────────────────────────────────────┤
│     SQLite (better-sqlite3)         │
│   /app/db/eam.db (persistent vol)  │
└─────────────────────────────────────┘
```

## 📂 Estructura de Archivos

```
eam-server/
├── Dockerfile
├── docker-compose.yml
├── package.json
├── server.js              ← API + DB + parser de plantillas
├── public/
│   └── index.html         ← PWA mobile app
├── db/
│   └── eam.db            ← Base de datos (auto-creada)
└── uploads/              ← Temporal para archivos subidos
```

## ⚙️ Variables de Entorno

| Variable | Default | Descripción |
|----------|---------|-------------|
| `PORT` | `3000` | Puerto del servidor |
| `DB_PATH` | `/app/db/eam.db` | Ruta a la base de datos SQLite |
| `NODE_ENV` | `production` | Entorno |
