# Análisis Técnico: Calculadora de Impactos Radio
Fecha: 2026-01-07

---

## 1. Features (Funcionalidades)

### FEATURE: Carga de Archivo de Impactos (Paso 1)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
**Archivo(s):** `app.js:444-596`
**Descripción:** Carga y parsea archivos TXT (delimitado por |) o Excel con datos de spots publicitarios
**Input:** Archivo TXT o Excel (.xlsx/.xls) con columnas de datos de radio
**Output:** Array `parsedData[]` con objetos de cada registro + campos calculados (AÑO, MES, SEMANA)
**Estado:** ✅ Funcional

---

### FEATURE: Carga de Archivos de Audiencia (Paso 2)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
**Archivo(s):** `app.js:146-411`
**Descripción:** Carga múltiples Excel de audiencia (uno por ciudad), detecta ciudad automáticamente, combina datos
**Input:** Uno o más archivos Excel con columnas Emisora + valores de audiencia
**Output:** Arrays `audienceData[]`, `audienceEmisoras[]`, `audienceRegions[]`
**Estado:** ✅ Funcional

---

### FEATURE: Mapeo Fuzzy de Emisoras (Paso 2.5)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
**Archivo(s):** `app.js:897-1008, 1010-1206`
**Descripción:** Mapea automáticamente emisoras del TXT a emisoras del Excel usando fuzzy matching (Levenshtein)
**Input:** Lista de emisoras TXT + Lista de emisoras Excel
**Output:** Objeto `emisoraMapping{}` con { excelEmisora, score, confirmed }
**Estado:** ✅ Funcional

---

### FEATURE: Configuración de Tabla Pivot (Paso 3)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
**Archivo(s):** `app.js:1216-1389`
**Descripción:** Permite seleccionar campos para filas, valores y tipo de agregación. Incluye presets y drag-drop para reordenar
**Input:** Selección de campos del usuario
**Output:** Configuración para generar pivot table
**Estado:** ✅ Funcional

---

### FEATURE: Generación de Tabla Pivot (Paso 4)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
**Archivo(s):** `app.js:1432-1638`
**Descripción:** Genera tabla pivot con agregaciones + columnas de Audiencia e Impactos calculados
**Input:** parsedData + configuración + audienceData
**Output:** Tabla HTML con datos agregados
**Estado:** ✅ Funcional

---

### FEATURE: Exportación a Excel
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
**Archivo(s):** `app.js:1650-1692`
**Descripción:** Exporta tabla pivot a Excel con filtros automáticos
**Input:** Tabla HTML del DOM
**Output:** Archivo .xlsx descargable
**Estado:** ✅ Funcional

---

## 2. Lógica de Negocio Crítica

### ════════════════════════════════════════════
### FUNCIÓN: parseData()
### ARCHIVO: app.js:599-665
### ════════════════════════════════════════════

**QUÉ HACE:**
Parsea contenido de archivo TXT delimitado por pipes (|), extrae headers y datos, calcula campos derivados de fecha.

**PARÁMETROS:**
- `content`: String con contenido completo del archivo TXT

**RETORNA:**
Modifica variables globales `headers[]` y `parsedData[]`

**ALGORITMO:**
1. Divide contenido en líneas
2. Busca línea de headers (empieza con `#|` o tiene >10 pipes)
3. Extrae headers, normaliza columna REGION
4. Parsea cada fila de datos
5. Calcula AÑO, MES, MES_NOMBRE, SEMANA desde campo DIA

**CÓDIGO CLAVE:**
```javascript
// Parse pipe-delimited data
function parseData(content) {
    const lines = content.split('\n').filter(line => line.trim());

    // Find header line (starts with #|)
    let headerLineIndex = lines.findIndex(line => line.startsWith('#|'));
    if (headerLineIndex === -1) {
        headerLineIndex = lines.findIndex(line => (line.match(/\|/g) || []).length > 10);
    }

    // Parse headers
    const headerLine = lines[headerLineIndex];
    headers = headerLine.split('|').map(h => {
        let header = h.trim().replace(/^#/, '');
        // Normalize region column name (handle encoding issues)
        if (header.toUpperCase().startsWith('REGION/') || header.toUpperCase().includes('MBITO')) {
            header = 'REGION';
        }
        return header;
    });

    // Add computed fields
    headers.push('AÑO');
    headers.push('MES');
    headers.push('MES_NOMBRE');
    headers.push('SEMANA');

    // Parse data rows
    parsedData = [];
    for (let i = headerLineIndex + 1; i < lines.length; i++) {
        const line = lines[i].trim();
        if (!line || line.startsWith('#')) continue;

        const values = line.split('|').map(v => v.trim());
        if (values.length < headers.length - 4) continue; // -4 for computed fields

        const row = {};
        headers.forEach((header, index) => {
            if (index < values.length) {
                row[header] = values[index];
            }
        });

        // Compute year, month and week from DIA field
        const dateField = row['DIA'] || '';
        if (dateField) {
            const dateParts = dateField.split('/');
            if (dateParts.length === 3) {
                const day = parseInt(dateParts[0]);
                const month = parseInt(dateParts[1]);
                const year = parseInt(dateParts[2]);

                row['AÑO'] = dateParts[2];
                row['MES'] = dateParts[1];
                row['MES_NOMBRE'] = getMonthName(month);
                row['SEMANA'] = getWeekNumber(year, month, day);
            }
        }

        parsedData.push(row);
    }
}
```

---

### ════════════════════════════════════════════
### FUNCIÓN: processAudienceFileData()
### ARCHIVO: app.js:183-270
### ════════════════════════════════════════════

**QUÉ HACE:**
Procesa un archivo Excel de audiencia, detecta la ciudad automáticamente (de fila 4 o nombre archivo), encuentra headers dinámicamente.

**PARÁMETROS:**
- `file`: Objeto File del Excel

**RETORNA:**
Promise que resuelve a `{ ciudad: string, data: array }`

**ALGORITMO:**
1. Lee archivo como ArrayBuffer
2. Parsea con SheetJS
3. Busca ciudad en fila 4 (busca "Ciudad:" y siguiente celda)
4. Si no encuentra, extrae ciudad del nombre del archivo
5. Busca fila de headers (busca "Emisora" o "Rnkg" en primeras 10 filas)
6. Convierte a JSON desde la fila de headers

**CÓDIGO CLAVE:**
```javascript
// Extract city from row 4 (index 3)
let ciudad = null;
for (let col = 0; col <= Math.min(10, range.e.c); col++) {
    const cellRef = XLSX.utils.encode_cell({ r: 3, c: col }); // Row 4 = index 3
    const cell = worksheet[cellRef];
    if (cell && cell.v) {
        const value = cell.v.toString().trim();
        if (value.toLowerCase().includes('ciudad')) {
            // Check next cell for the actual city name
            const nextCellRef = XLSX.utils.encode_cell({ r: 3, c: col + 1 });
            const nextCell = worksheet[nextCellRef];
            if (nextCell && nextCell.v) {
                ciudad = nextCell.v.toString().trim().toUpperCase();
                break;
            }
        }
    }
}

// If no city found in row 4, try to extract from filename
if (!ciudad) {
    const knownCities = ['AREQUIPA', 'CHICLAYO', 'CUSCO', 'HUANCAYO', 'PIURA', 'TRUJILLO', 'LIMA', 'ICA', 'TACNA', 'PUNO'];
    const fileNameUpper = file.name.toUpperCase();
    ciudad = knownCities.find(city => fileNameUpper.includes(city));
}
```

---

### ════════════════════════════════════════════
### FUNCIÓN: combineAudienceData()
### ARCHIVO: app.js:273-411
### ════════════════════════════════════════════

**QUÉ HACE:**
Combina datos de múltiples archivos de audiencia (uno por ciudad) en una estructura unificada.

**PARÁMETROS:**
- `allParsedData`: Array de { fileName, ciudad, data }

**RETORNA:**
Modifica variables globales `audienceData[]`, `audienceEmisoras[]`, `audienceRegions[]`

**ALGORITMO:**
1. Itera cada archivo procesado
2. Detecta columna de emisora (busca "Emisora" o columna con >30% texto)
3. Detecta columna de valor (busca "Miles" o "%" o primera numérica)
4. Para cada emisora, guarda valor de audiencia indexado por ciudad
5. Maneja caso especial "Otras Emisoras" agregando frecuencia (AM/FM)

**CÓDIGO CLAVE:**
```javascript
// Columns to skip (not emisoras, not values)
const skipColumns = ['rnkg', 'ranking', 'frc', 'frc.', 'frecuencia'];

// Find emisora column
let emisoraKey = keys.find(k => k.toLowerCase().trim() === 'emisora');
if (!emisoraKey) {
    emisoraKey = keys.find(k => k.toLowerCase().includes('emisora'));
}
if (!emisoraKey) {
    // Find column with text values that are NOT numbers
    emisoraKey = keys.find(k => {
        const textCount = data.filter(row => {
            const val = row[k];
            if (!val) return false;
            const strVal = val.toString().trim();
            return /[a-zA-Z]/.test(strVal) && isNaN(parseFloat(strVal));
        }).length;
        return textCount > data.length * 0.3;
    });
}

// Find the value column (Miles, %, etc.)
let valueKey = keys.find(k => k.toLowerCase().includes('miles'));
if (!valueKey) {
    valueKey = keys.find(k => k.toLowerCase().trim() === '%');
}

// For "Otras Emisoras", append frequency (AM/FM)
if (frcKey && emisoraStr.toLowerCase().includes('otras emisoras')) {
    const frc = row[frcKey];
    if (frc) {
        const frcStr = frc.toString().trim().toUpperCase();
        if (frcStr === 'AM' || frcStr === 'FM' || frcStr === 'FM/AM') {
            emisoraStr = `${emisoraStr}-${frcStr}`;
        }
    }
}
```

---

### ════════════════════════════════════════════
### FUNCIÓN: calculateSimilarity() + levenshteinDistance()
### ARCHIVO: app.js:922-977
### ════════════════════════════════════════════

**QUÉ HACE:**
Calcula porcentaje de similitud entre dos strings usando normalización + Levenshtein distance.

**PARÁMETROS:**
- `str1`, `str2`: Strings a comparar

**RETORNA:**
Número 0-100 representando porcentaje de similitud

**ALGORITMO:**
1. Normaliza emisoras (quita FM/AM, puntos, acentos)
2. Si match exacto después de normalizar → 100%
3. Si uno contiene al otro → ratio de longitudes
4. Si no, calcula Levenshtein distance y convierte a porcentaje

**CÓDIGO CLAVE:**
```javascript
function normalizeEmisoraName(name) {
    return name
        .toUpperCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '') // Remove accents
        .replace(/\s*(FM|AM|F\.M\.|A\.M\.)\s*$/g, '') // Remove radio suffixes
        .replace(/\./g, '') // Remove dots (R.P.P. -> RPP)
        .replace(/\s+/g, ' ')
        .trim();
}

function levenshteinDistance(str1, str2) {
    const m = str1.length;
    const n = str2.length;
    const dp = Array(m + 1).fill(null).map(() => Array(n + 1).fill(0));

    for (let i = 0; i <= m; i++) dp[i][0] = i;
    for (let j = 0; j <= n; j++) dp[0][j] = j;

    for (let i = 1; i <= m; i++) {
        for (let j = 1; j <= n; j++) {
            if (str1[i - 1] === str2[j - 1]) {
                dp[i][j] = dp[i - 1][j - 1];
            } else {
                dp[i][j] = 1 + Math.min(dp[i - 1][j], dp[i][j - 1], dp[i - 1][j - 1]);
            }
        }
    }
    return dp[m][n];
}

function calculateSimilarity(str1, str2) {
    const emisora1 = normalizeEmisoraName(str1);
    const emisora2 = normalizeEmisoraName(str2);

    // Exact match after normalization
    if (emisora1 === emisora2) return 100;

    const norm1 = normalizeString(str1);
    const norm2 = normalizeString(str2);

    if (norm1 === norm2) return 100;

    // Check if one contains the other
    if (norm1.includes(norm2) || norm2.includes(norm1)) {
        const longer = Math.max(norm1.length, norm2.length);
        const shorter = Math.min(norm1.length, norm2.length);
        return Math.round((shorter / longer) * 100);
    }

    // Levenshtein distance
    const maxLen = Math.max(norm1.length, norm2.length);
    if (maxLen === 0) return 100;

    const distance = levenshteinDistance(norm1, norm2);
    return Math.round((1 - distance / maxLen) * 100);
}
```

---

### ════════════════════════════════════════════
### FUNCIÓN: createPivotData()
### ARCHIVO: app.js:1471-1553
### ════════════════════════════════════════════

**QUÉ HACE:**
Crea estructura de datos para pivot table, agrupando por campos seleccionados y calculando agregaciones.

**PARÁMETROS:**
- `rowFields`: Array de campos para agrupar (ej: ['AÑO', 'REGION', 'EMISORA/SITE'])
- `valueField`: Campo a agregar (ej: 'SPOTS')
- `aggregationType`: Tipo de agregación ('sum', 'count', 'average', 'min', 'max')
- `includeAudience`: Boolean para incluir datos de audiencia

**RETORNA:**
Array de objetos `{ keys, value, count, audienceValue }`

**ALGORITMO:**
1. Crea Map para agrupar por combinación de campos
2. Para cada fila de datos, genera key concatenando valores de campos
3. Acumula valores y cuenta registros
4. Calcula agregación según tipo
5. Si hay audiencia, busca valor para región/emisora

**CÓDIGO CLAVE:**
```javascript
function createPivotData(rowFields, valueField, aggregationType, includeAudience) {
    const pivot = new Map();

    // Check if we have region and emisora fields for audience lookup
    const regionFieldIndex = rowFields.indexOf('REGION');
    const emisoraFieldIndex = rowFields.indexOf('EMISORA/SITE');

    parsedData.forEach(row => {
        // Create key from row fields
        const keyParts = rowFields.map(field => row[field] || '(vacío)');
        const key = keyParts.join('|||');

        if (!pivot.has(key)) {
            pivot.set(key, {
                keys: keyParts,
                values: [],
                count: 0,
                region: regionFieldIndex >= 0 ? keyParts[regionFieldIndex] : null,
                emisora: emisoraFieldIndex >= 0 ? keyParts[emisoraFieldIndex] : null
            });
        }

        const entry = pivot.get(key);
        entry.count++;

        if (valueField) {
            const val = parseFloat(row[valueField]) || 0;
            entry.values.push(val);
        }
    });

    // Calculate aggregations
    const result = [];
    pivot.forEach((entry, key) => {
        let aggregatedValue;

        switch(aggregationType) {
            case 'sum':
                aggregatedValue = entry.values.reduce((a, b) => a + b, 0);
                break;
            case 'count':
                aggregatedValue = entry.count;
                break;
            case 'average':
                aggregatedValue = entry.values.length > 0
                    ? entry.values.reduce((a, b) => a + b, 0) / entry.values.length
                    : 0;
                break;
            case 'min':
                aggregatedValue = entry.values.length > 0 ? Math.min(...entry.values) : 0;
                break;
            case 'max':
                aggregatedValue = entry.values.length > 0 ? Math.max(...entry.values) : 0;
                break;
        }

        // Get audience value if applicable
        let audienceValue = null;
        if (includeAudience && entry.region && entry.emisora) {
            audienceValue = getAudienceValue(entry.region, entry.emisora);
        }

        result.push({
            keys: entry.keys,
            value: aggregatedValue,
            count: entry.count,
            audienceValue: audienceValue
        });
    });

    return result;
}
```

---

### ════════════════════════════════════════════
### FUNCIÓN: getAudienceValue()
### ARCHIVO: app.js:1392-1430
### ════════════════════════════════════════════

**QUÉ HACE:**
Obtiene valor de audiencia para una combinación región/emisora usando el mapeo.

**PARÁMETROS:**
- `region`: Nombre de región (ej: 'AREQUIPA')
- `emisora`: Nombre de emisora del TXT (ej: 'RPP FM')

**RETORNA:**
Número (valor de audiencia) o null si no hay mapeo

**CÓDIGO CLAVE:**
```javascript
function getAudienceValue(region, emisora) {
    if (!hasAudienceData) return null;

    // Normalize region
    const normalizedRegion = region?.toUpperCase().trim();

    // Get mapped emisora
    const mapping = emisoraMapping[emisora];

    if (!mapping || !mapping.excelEmisora) return null;

    // Find audience data
    const audienceRow = audienceData.find(a => a.emisora === mapping.excelEmisora);
    if (!audienceRow) return null;

    // Find matching region
    const value = audienceRow.values[normalizedRegion];
    return value !== undefined ? value : null;
}
```

---

### ════════════════════════════════════════════
### FUNCIÓN: getWeekNumber()
### ARCHIVO: app.js:676-686
### ════════════════════════════════════════════

**QUÉ HACE:**
Calcula número de semana ISO (semanas empiezan en lunes).

**PARÁMETROS:**
- `year`, `month`, `day`: Componentes de fecha

**RETORNA:**
String "Sem X" donde X es el número de semana

**CÓDIGO CLAVE:**
```javascript
function getWeekNumber(year, month, day) {
    const date = new Date(year, month - 1, day);
    // Set to nearest Thursday: current date + 4 - current day number (Monday = 1)
    const dayNum = date.getDay() || 7; // Convert Sunday (0) to 7
    date.setDate(date.getDate() + 4 - dayNum);
    // Get first day of year
    const yearStart = new Date(date.getFullYear(), 0, 1);
    // Calculate full weeks to nearest Thursday
    const weekNo = Math.ceil((((date - yearStart) / 86400000) + 1) / 7);
    return `Sem ${weekNo}`;
}
```

---

## 3. Endpoints / Rutas

**N/A** - Esta es una aplicación frontend pura sin backend. No hay endpoints API.

El flujo es controlado por eventos de UI:
```
[Paso 1] dropZone/fileInput → processFile() → parseData/processExcelFile()
    ↓
[Paso 2] audienceDropZone → processMultipleAudienceFiles() → combineAudienceData()
    ↓
[Paso 2.5] continueWithAudienceBtn → showMappingSection() → renderMappingTable()
    ↓
[Paso 3] confirmMappingBtn → confirmMappingAndContinue() → populateFieldSelectors()
    ↓
[Paso 4] generateBtn → generatePivotTable() → createPivotData() + renderPivotTable()
    ↓
[Export] exportExcel → exportToExcel()
```

---

## 4. Procesamiento de Datos

### 4.1 Archivos que Procesa

| Tipo | Extensiones | Uso |
|------|-------------|-----|
| TXT | .txt | Datos de spots (delimitado por \|) |
| Excel | .xlsx, .xls | Datos de spots O datos de audiencia |

### 4.2 Columnas Esperadas - Archivo de Spots (TXT/Excel)

```
COLUMNAS REQUERIDAS:
├── DIA              → Fecha (dd/mm/yyyy) - para calcular AÑO, MES, SEMANA
├── REGION           → Ciudad/región (AREQUIPA, LIMA, etc.)
├── EMISORA/SITE     → Nombre de la emisora
├── SPOTS            → Cantidad de spots (valor a agregar)
└── INVERSION        → Inversión monetaria (opcional)

COLUMNAS OPCIONALES (para agrupar):
├── MARCA            → Marca anunciante
├── PRODUCTO         → Producto anunciado
├── MEDIO            → Tipo de medio
└── [otras]          → Cualquier columna adicional
```

### 4.3 Columnas Esperadas - Archivo de Audiencia (Excel)

```
ESTRUCTURA ESPERADA:
├── Fila 4           → "Ciudad:" + nombre de ciudad (auto-detectado)
├── Fila header      → Emisora | Miles | % | Frc. (auto-detectada)
└── Datos            → Nombre emisora + valores numéricos

COLUMNAS:
├── Emisora          → Nombre de la emisora (texto)
├── Miles            → Audiencia en miles (valor usado)
├── %                → Porcentaje (alternativo)
├── Frc.             → Frecuencia AM/FM (para diferenciar "Otras Emisoras")
└── Rnkg             → Ranking (ignorado)
```

### 4.4 Transformaciones Aplicadas

```javascript
// 1. NORMALIZACIÓN DE HEADERS
if (header.toUpperCase().startsWith('REGION/') || header.toUpperCase().includes('MBITO')) {
    header = 'REGION';  // Normaliza REGION/ÁMBITO → REGION
}

// 2. CÁLCULO DE CAMPOS DERIVADOS
row['AÑO'] = dateParts[2];                    // Extrae año de DIA
row['MES'] = dateParts[1];                    // Extrae mes de DIA
row['MES_NOMBRE'] = getMonthName(month);      // Convierte 1 → "Enero"
row['SEMANA'] = getWeekNumber(year, month, day); // Calcula semana ISO

// 3. NORMALIZACIÓN DE EMISORAS (para matching)
.toUpperCase()
.normalize('NFD').replace(/[\u0300-\u036f]/g, '') // Quita acentos
.replace(/\s*(FM|AM|F\.M\.|A\.M\.)\s*$/g, '')    // Quita sufijos radio
.replace(/\./g, '')                               // Quita puntos (R.P.P. → RPP)

// 4. MANEJO DE "Otras Emisoras"
if (emisoraStr.toLowerCase().includes('otras emisoras')) {
    emisoraStr = `${emisoraStr}-${frcStr}`;  // "Otras Emisoras-FM"
}
```

### 4.5 Validaciones

```javascript
// Validación de tipo de archivo (Paso 1)
const isExcel = file.name.match(/\.xlsx?$/i);
const isTxt = file.name.endsWith('.txt');
if (!isExcel && !isTxt) {
    alert('Por favor selecciona un archivo TXT o Excel');
}

// Validación de archivos de audiencia (Paso 2)
const invalidFiles = files.filter(file => !file.name.match(/\.xlsx?$/i));
if (invalidFiles.length > 0) {
    alert(`Los siguientes archivos no son Excel: ${invalidFiles.map(f => f.name).join(', ')}`);
}

// Validación de archivo vacío
if (jsonData.length === 0) {
    alert('El archivo Excel está vacío');
}

// Validación de headers
if (headerLineIndex === -1) {
    alert('No se encontró la línea de encabezados');
}

// Validación de configuración pivot
if (rowFields.length === 0) {
    alert('Selecciona al menos un campo para las filas');
}

// Filtros de filas inválidas en audiencia
if (/^\d+$/.test(emisoraStr)) return;           // Skip números
if (emisoraStr.toLowerCase().includes('audiencia')) return;
if (emisoraStr.toLowerCase().includes('promedio')) return;
if (emisoraStr.toLowerCase() === 'total') return;
```

### 4.6 Fórmulas y Cálculos Críticos

```javascript
// ═══════════════════════════════════════════════════════════════
// FÓRMULA: CÁLCULO DE IMPACTOS
// CONTEXTO: Renderizado de tabla pivot (renderPivotTable)
// ARCHIVO: app.js:1593-1594
// ═══════════════════════════════════════════════════════════════

const impactos = (row.audienceValue !== null && row.value)
    ? row.audienceValue * row.value * 1000
    : null;

// EXPLICACIÓN:
// - row.audienceValue = audiencia en "Miles" (ej: 45.2 = 45,200 personas)
// - row.value = suma de spots
// - Multiplica por 1000 porque audiencia está en miles
// - Resultado: impactos totales (personas alcanzadas × spots)

// ═══════════════════════════════════════════════════════════════
// FÓRMULA: AGREGACIÓN SUM
// CONTEXTO: createPivotData
// ═══════════════════════════════════════════════════════════════

case 'sum':
    aggregatedValue = entry.values.reduce((a, b) => a + b, 0);
    break;

// ═══════════════════════════════════════════════════════════════
// FÓRMULA: AGREGACIÓN AVERAGE
// ═══════════════════════════════════════════════════════════════

case 'average':
    aggregatedValue = entry.values.length > 0
        ? entry.values.reduce((a, b) => a + b, 0) / entry.values.length
        : 0;
    break;

// ═══════════════════════════════════════════════════════════════
// FÓRMULA: SIMILITUD (Levenshtein)
// CONTEXTO: calculateSimilarity
// ═══════════════════════════════════════════════════════════════

const distance = levenshteinDistance(norm1, norm2);
return Math.round((1 - distance / maxLen) * 100);

// ═══════════════════════════════════════════════════════════════
// FÓRMULA: NÚMERO DE SEMANA ISO
// CONTEXTO: getWeekNumber
// ═══════════════════════════════════════════════════════════════

const dayNum = date.getDay() || 7;
date.setDate(date.getDate() + 4 - dayNum);
const yearStart = new Date(date.getFullYear(), 0, 1);
const weekNo = Math.ceil((((date - yearStart) / 86400000) + 1) / 7);
```

---

## 5. Problemas Detectados (Code Smells)

### 🔴 CRÍTICO

```
🔴 CRÍTICO: Variables globales mutables sin encapsulamiento
   Ubicación: app.js:1-11
   Código:
     let parsedData = [];
     let headers = [];
     let audienceData = [];
     let emisoraMapping = {};
     // ... más variables globales
   Fix: Encapsular en clase o módulo con estado privado
```

```
🔴 CRÍTICO: Ciudades hardcodeadas - no escalable
   Ubicación: app.js:226, 300, 774
   Código:
     const knownCities = ['AREQUIPA', 'CHICLAYO', 'CUSCO', 'HUANCAYO', 'PIURA', 'TRUJILLO', 'LIMA', 'ICA', 'TACNA', 'PUNO'];
   Fix: Mover a configuración externa o detectar automáticamente
```

```
🔴 CRÍTICO: Sin validación de estructura de datos de entrada
   Ubicación: app.js:530-571, 599-665
   Código: Asume que los campos existen sin verificar
   Fix: Validar schema de datos antes de procesar
```

---

### 🟡 MODERADO

```
🟡 MODERADO: Console.log de debug en producción
   Ubicación: app.js:231, 289, 348, 401, 573, 716, 730-731, 770-771, 823, 830, 845, 1401-1412, 1420, 1427
   Fix: Remover o usar sistema de logging condicional
```

```
🟡 MODERADO: Funciones muy largas (>50 líneas)
   Ubicaciones:
     - processAudienceFileData(): 88 líneas (app.js:183-270)
     - combineAudienceData(): 139 líneas (app.js:273-411)
     - processExcelFile(): 116 líneas (app.js:481-596)
     - parseAudienceData(): 134 líneas (app.js:762-895)
     - createPivotData(): 83 líneas (app.js:1471-1553)
     - renderPivotTable(): 83 líneas (app.js:1556-1638)
   Fix: Dividir en funciones más pequeñas y reutilizables
```

```
🟡 MODERADO: Código duplicado - lógica de detección de emisora
   Ubicación: app.js:294-314 y app.js:783-815
   Fix: Extraer a función reutilizable findEmisoraColumn()
```

```
🟡 MODERADO: Código duplicado - lógica de filtrado de emisoras inválidas
   Ubicación: app.js:357-362 y app.js:858-863
   Código (repetido):
     if (/^\d+$/.test(emisoraStr)) return;
     if (emisoraStr.toLowerCase().includes('audiencia')) return;
     if (emisoraStr.toLowerCase().includes('promedio')) return;
     if (emisoraStr.toLowerCase() === 'total') return;
   Fix: Extraer a función isValidEmisora()
```

```
🟡 MODERADO: Uso de innerHTML para renderizar HTML dinámico
   Ubicación: app.js:426-440, 747-757, 1131-1150, 1574-1631
   Riesgo: Potencial XSS si datos contienen HTML malicioso
   Fix: Usar DOM API o sanitizar contenido
```

```
🟡 MODERADO: Función muerta - processAudienceFile() no se usa
   Ubicación: app.js:689-760
   Evidencia: processMultipleAudienceFiles() reemplazó esta función
   Fix: Eliminar código muerto
```

```
🟡 MODERADO: Presets hardcodeados
   Ubicación: app.js:1352-1388
   Fix: Mover a configuración externa
```

---

### 🟢 MENOR

```
🟢 MENOR: Variable no usada - score calculado pero no usado
   Ubicación: app.js:1189
   Código: const score = calculateSimilarity(currentEditingEmisora, selectedEmisora);
   Fix: Remover o usar el valor

🟢 MENOR: Variable global para debug no limpiada
   Ubicación: app.js:1402
   Código: if (!window._audienceDebugCount) window._audienceDebugCount = 0;
   Fix: Remover o usar sistema de logging apropiado

🟢 MENOR: Mezcla de convenciones de nomenclatura
   - camelCase: parsedData, rowFieldCount
   - snake_case implícito en datos: EMISORA/SITE, MES_NOMBRE
   Fix: Normalizar convenciones

🟢 MENOR: Magic numbers
   Ubicación: app.js:198, 236-237, 605, 638, 708-709
   Código:
     Math.min(10, range.e.c)  // ¿Por qué 10?
     Math.min(5, range.e.c)   // ¿Por qué 5?
     headers.length - 4       // ¿Por qué 4?
   Fix: Extraer a constantes con nombres descriptivos

🟢 MENOR: Patrón inconsistente de manejo de errores
   - Algunos usos de try/catch (processExcelFile)
   - Otros solo usan alert() sin try/catch (parseData)
   Fix: Implementar manejo de errores consistente
```

---

## 6. Casos Edge

### CASO EDGE: Archivo TXT sin línea de header estándar
```
Qué lo causa: TXT que no empieza con "#|"
Cómo se maneja: Busca línea con >10 pipes como fallback
Código: app.js:604-606
  if (headerLineIndex === -1) {
      headerLineIndex = lines.findIndex(line => (line.match(/\|/g) || []).length > 10);
  }
```

### CASO EDGE: Columna REGION con encoding corrupto
```
Qué lo causa: Archivos con encoding incorrecto (REGION/ÁMBITO aparece como REGION/�MBITO)
Cómo se maneja: Normaliza cualquier variación a "REGION"
Código: app.js:619-621
  if (header.toUpperCase().startsWith('REGION/') || header.toUpperCase().includes('MBITO')) {
      header = 'REGION';
  }
```

### CASO EDGE: Ciudad no encontrada en Excel de audiencia
```
Qué lo causa: Excel sin "Ciudad:" en fila 4 y nombre de archivo sin ciudad conocida
Cómo se maneja: Intenta extraer de filename, si falla retorna null y se ignora archivo
Código: app.js:224-229
  if (!ciudad) {
      const knownCities = ['AREQUIPA', ...];
      const fileNameUpper = file.name.toUpperCase();
      ciudad = knownCities.find(city => fileNameUpper.includes(city));
  }
```

### CASO EDGE: Emisoras duplicadas "Otras Emisoras"
```
Qué lo causa: Excel de audiencia tiene múltiples "Otras Emisoras" (una AM, una FM)
Cómo se maneja: Agrega frecuencia al nombre ("Otras Emisoras-FM", "Otras Emisoras-AM")
Código: app.js:364-373
  if (frcKey && emisoraStr.toLowerCase().includes('otras emisoras')) {
      const frcStr = frc.toString().trim().toUpperCase();
      if (frcStr === 'AM' || frcStr === 'FM') {
          emisoraStr = `${emisoraStr}-${frcStr}`;
      }
  }
```

### CASO EDGE: Valores vacíos en campos de agrupación
```
Qué lo causa: Datos con campos vacíos o null
Cómo se maneja: Reemplaza con "(vacío)" para agrupar correctamente
Código: app.js:1480
  const keyParts = rowFields.map(field => row[field] || '(vacío)');
```

### CASO EDGE: Emisora sin mapeo a audiencia
```
Qué lo causa: Emisora del TXT no tiene equivalente en Excel de audiencia
Cómo se maneja: getAudienceValue retorna null, impactos muestra "-"
Código: app.js:1614-1615
  if (row.audienceValue !== null) { ... }
  else { html += '<td class="...">-</td>'; }
```

### CASO EDGE: Formato de fecha inconsistente
```
Qué lo causa: Fechas en formato d/m/yyyy vs dd/mm/yyyy
Cómo se maneja: parseInt() maneja ambos (no requiere padding)
Código: app.js:554-559
  const dateParts = dateField.split('/');
  const day = parseInt(dateParts[0]);   // Funciona con "5" o "05"
  const month = parseInt(dateParts[1]);
```

### CASO EDGE: Header de audiencia en fila no estándar
```
Qué lo causa: Excel con metadata en primeras filas
Cómo se maneja: Busca "Emisora" o "Rnkg" en primeras 10 filas
Código: app.js:236-249
  for (let row = 0; row <= Math.min(10, range.e.r); row++) {
      // Busca header dinámicamente
  }
```

---

## 7. Resumen de Deuda Técnica

| Severidad | Cantidad | Impacto |
|-----------|----------|---------|
| 🔴 Crítico | 3 | Escalabilidad, mantenibilidad, bugs potenciales |
| 🟡 Moderado | 8 | Código duplicado, funciones largas, seguridad XSS |
| 🟢 Menor | 5 | Legibilidad, convenciones |

**Esfuerzo estimado para limpiar:** ~4-6 horas de refactoring

---

*Análisis técnico completado.*
