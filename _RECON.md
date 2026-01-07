# Reconocimiento: Calculadora de Impactos Radio
Fecha: 2026-01-07

---

## 1. Estructura del Proyecto

```
.
├── app.js              # Lógica principal de la aplicación (1695 líneas)
├── index.html          # Interfaz de usuario (514 líneas)
├── netlify.toml        # Configuración de deploy en Netlify
├── .gitignore          # Archivos ignorados por Git
└── Table_2 (1).xls     # Archivo Excel de ejemplo/pruebas
```

**Total de código:** 2,209 líneas (JS + HTML)

**Package Manager:** Ninguno - proyecto frontend puro sin dependencias locales

**Archivos de configuración:**
- `netlify.toml` → Deploy en Netlify con headers de seguridad

---

## 2. Stack Tecnológico

```
STACK:
├── Lenguaje: JavaScript (Vanilla ES6+)
├── Framework: Ninguno (HTML/JS puro)
├── CSS: TailwindCSS (via CDN)
├── Librerías: SheetJS/XLSX (via CDN) - lectura/escritura Excel
├── Base de datos: Ninguna (procesa archivos en memoria)
├── Auth: Ninguna
└── Deploy: Netlify (static site hosting)
```

**CDNs utilizados:**
- `cdn.tailwindcss.com` → Framework CSS
- `cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js` → Procesamiento Excel
- `fonts.googleapis.com` → Fuente Inter

---

## 3. Archivos Clave

```
ARCHIVOS CLAVE:
├── index.html     → UI completa: wizard de 4 pasos, estilos Tailwind, modals
├── app.js         → Toda la lógica: parsing, mapeo emisoras, pivot tables, export
├── netlify.toml   → Config deploy: headers seguridad (X-Frame-Options, XSS, etc.)
└── .gitignore     → Excluye node_modules, IDE files, package.json
```

---

## 4. Dependencias

**Backend:** N/A (no hay backend)

**Frontend (via CDN - sin package.json):**
```
- TailwindCSS (CDN)     → Framework CSS utility-first
- SheetJS/XLSX 0.18.5   → Lectura y escritura de archivos Excel
- Google Fonts (Inter)  → Tipografía
```

**Nota:** El proyecto NO tiene `package.json` ni `requirements.txt`. Todas las dependencias se cargan via CDN en el HTML.

---

## 5. Propósito de la Herramienta

### 5.1 ¿Qué hace esta herramienta?
Calculadora de **impactos publicitarios de radio** que combina datos de spots publicitarios con datos de audiencia por emisora y región. Genera tablas pivot con cálculos de impactos (spots × audiencia × 1000) y permite exportar los resultados a Excel.

### 5.2 ¿Quién la usa?
- **Media planners** / Planificadores de medios
- **Analistas de publicidad en radio**
- Equipos de agencias de medios ("The Lab" según el footer)

### 5.3 ¿Qué recibe?
**Paso 1 - Datos de Impactos:**
- Archivos TXT delimitados por `|` con columnas como: DIA, REGION, EMISORA/SITE, SPOTS, INVERSION, MARCA, PRODUCTO, etc.
- O archivos Excel (.xlsx, .xls) con estructura similar

**Paso 2 - Datos de Audiencia:**
- Uno o más archivos Excel con:
  - Columna "Emisora" con nombres de emisoras
  - Columnas por ciudad (AREQUIPA, PIURA, LIMA, etc.)
  - Valores numéricos de audiencia (en "Miles")

### 5.4 ¿Qué produce?
- **Tabla pivot configurable** con agrupación por campos (Año, Mes, Región, Emisora, Marca, etc.)
- **Columnas calculadas:**
  - Suma/Conteo/Promedio de Spots/Inversión
  - Audiencia (mapeada desde Excel)
  - **Impactos = Spots × Audiencia × 1000**
- **Exportación a Excel** con filtros y formato tabla

---

## 6. Flujo de la Aplicación (4 Pasos)

```
┌─────────────────┐    ┌─────────────────┐    ┌─────────────────┐    ┌─────────────────┐
│  PASO 1         │    │  PASO 2         │    │  PASO 3         │    │  PASO 4         │
│  Carga TXT/XLS  │───▶│  Carga Excel    │───▶│  Configura      │───▶│  Resultados     │
│  (datos spots)  │    │  (audiencia)    │    │  Pivot Table    │    │  + Export XLS   │
└─────────────────┘    └─────────────────┘    └─────────────────┘    └─────────────────┘
                              │
                              ▼
                       ┌─────────────────┐
                       │  Validar Mapeo  │
                       │  Emisoras       │
                       │  (fuzzy match)  │
                       └─────────────────┘
```

---

## 7. Funcionalidades Principales

| Funcionalidad | Descripción |
|---------------|-------------|
| **Drag & Drop** | Carga de archivos arrastrando |
| **Multi-file upload** | Múltiples Excel de audiencia (uno por ciudad) |
| **Auto-detección ciudad** | Extrae ciudad del Excel (fila 4 o nombre archivo) |
| **Fuzzy matching** | Mapeo automático emisoras TXT↔Excel con % similitud |
| **Mapeo manual** | Corrección de mapeos incorrectos |
| **Selección masiva** | Seleccionar emisoras por nivel de coincidencia |
| **Presets** | Configuraciones rápidas de pivot |
| **Drag & drop ordenar** | Reordenar campos de filas arrastrando |
| **Cálculo impactos** | Spots × Audiencia × 1000 |
| **Export Excel** | Con filtros automáticos |

---

## 8. Algoritmos Clave

### 8.1 Fuzzy Matching de Emisoras
```javascript
// Normalización: mayúsculas, sin acentos, sin FM/AM
// Levenshtein distance para similitud
// Umbrales: >80% verde, 50-80% amarillo, <50% rojo
```

### 8.2 Cálculo de Impactos
```javascript
// impactos = audienceValue * spots * 1000
// audienceValue viene en "Miles" del Excel
```

---

## 9. Regiones/Ciudades Soportadas

```
AREQUIPA | CHICLAYO | CUSCO | HUANCAYO | PIURA | TRUJILLO | LIMA | ICA | TACNA | PUNO
```

---

## 10. Observaciones Técnicas

- **Sin backend:** Todo se procesa en el navegador (client-side)
- **Sin persistencia:** Los datos no se guardan, solo se procesan en memoria
- **Encoding:** Maneja problemas de encoding en columna REGION/ÁMBITO
- **Fechas:** Parsea DIA (dd/mm/yyyy) para extraer AÑO, MES, SEMANA
- **Seguridad:** Headers en Netlify (X-Frame-Options, XSS Protection)

---

## 11. Commits Recientes

```
ba4803e fix: Multiply impactos by 1000 to correctly calculate from 'Miles' audience values
f857c03 fix: Improve Excel processing to properly preserve data values
d82f81e feat: Add Excel file support for step 1 (impactos data)
b5ec0e7 feat: Auto-detect city from Excel files and map audience data by city
dcbacd0 feat: Enable multiple Excel file upload for audience data (e.g., one per city)
```

---

## 12. Posibles Puntos de Mejora (solo observación)

1. No hay validación de tipos de datos
2. No hay manejo de errores robusto
3. No hay tests automatizados
4. No hay minificación de código
5. Estado global mutable (variables globales)
6. No hay TypeScript

---

*Reconocimiento completado por auditor técnico.*
