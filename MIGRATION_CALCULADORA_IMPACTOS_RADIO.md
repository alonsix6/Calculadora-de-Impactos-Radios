# Migración: Calculadora de Impactos Radio → SiReset

> **Documento autocontenido para migración completa**
> Fecha: 2026-01-07
> Fuente: Legacy frontend (JS vanilla)
> Destino: SiReset (FastAPI + React)

---

## 1. Resumen Ejecutivo

**Propósito:** Calculadora que combina datos de spots publicitarios de radio con datos de audiencia por emisora/región para calcular impactos (spots × audiencia × 1000).

**Usuarios:** Media planners, analistas de publicidad, agencias de medios

**Complejidad:** Media-Alta (fuzzy matching, múltiples parsers de archivos, pivot tables)

**Tiempo estimado:** 4-5 días

### Funcionalidades a migrar:
1. **Carga de datos de spots** (TXT pipe-delimited o Excel)
2. **Carga de datos de audiencia** (múltiples Excel, uno por ciudad)
3. **Auto-detección de ciudad** desde Excel o nombre de archivo
4. **Fuzzy matching de emisoras** con Levenshtein distance
5. **Mapeo manual de emisoras** con UI de validación
6. **Generación de pivot table** con agregaciones configurables
7. **Cálculo de impactos** (fórmula: spots × audiencia × 1000)
8. **Exportación a Excel** con filtros automáticos

---

## 2. Arquitectura Propuesta en SiReset

### Backend (FastAPI)

```
backend/app/
├── api/routes/
│   └── impactos_radio.py          # Endpoints REST
├── processors/
│   ├── impactos_processor.py      # Parseo de archivos de spots
│   ├── audiencia_processor.py     # Parseo de archivos de audiencia
│   ├── fuzzy_matcher.py           # Algoritmo Levenshtein
│   └── pivot_generator.py         # Generación de pivot table
├── schemas/
│   └── impactos_radio.py          # Pydantic models
├── models/
│   └── impactos_radio.py          # SQLAlchemy (opcional, para guardar config)
└── utils/
    └── excel_utils.py             # Utilidades SheetJS/openpyxl
```

### Frontend (React)

```
frontend/src/
├── pages/
│   └── ImpactosRadio.jsx          # Página principal (wizard 4 pasos)
├── components/
│   └── ImpactosRadio/
│       ├── FileUploader.jsx       # Drag & drop archivos
│       ├── AudienceUploader.jsx   # Multi-file upload audiencia
│       ├── EmisoraMapper.jsx      # UI de mapeo fuzzy
│       ├── PivotConfig.jsx        # Configuración de pivot
│       ├── PivotTable.jsx         # Tabla de resultados
│       └── ExportButton.jsx       # Exportar a Excel
└── hooks/
    └── useImpactosRadio.js        # Estado y lógica del wizard
```

### Configuración

```
data/
└── config/
    └── impactos_radio.json        # Ciudades, presets, configuración
```

---

## 3. Mapeo Legacy → SiReset

| Legacy (app.js) | SiReset | Cambios |
|-----------------|---------|---------|
| `parseData()` :599-665 | `processors/impactos_processor.py` | Mover a Python, usar pandas |
| `processExcelFile()` :481-596 | `processors/impactos_processor.py` | Usar openpyxl |
| `processAudienceFileData()` :183-270 | `processors/audiencia_processor.py` | Async con FastAPI |
| `combineAudienceData()` :273-411 | `processors/audiencia_processor.py` | Simplificar con pandas |
| `levenshteinDistance()` :922-940 | `processors/fuzzy_matcher.py` | Usar `rapidfuzz` library |
| `calculateSimilarity()` :942-977 | `processors/fuzzy_matcher.py` | Mantener lógica |
| `createPivotData()` :1471-1553 | `processors/pivot_generator.py` | Usar pandas pivot_table |
| `getAudienceValue()` :1392-1430 | `processors/pivot_generator.py` | Integrar en pivot |
| `getWeekNumber()` :676-686 | `utils/date_utils.py` | Usar `isocalendar()` |
| `exportToExcel()` :1650-1692 | `api/routes/impactos_radio.py` | Endpoint de descarga |
| UI Wizard (index.html) | `pages/ImpactosRadio.jsx` | Aplicar Design System Reset |
| Mapping Table UI | `components/EmisoraMapper.jsx` | React + Tailwind Reset |

---

## 4. Código Crítico a Migrar

### 4.1 Constantes y Configuración

```python
# backend/app/config/impactos_radio.py

KNOWN_CITIES = [
    'AREQUIPA', 'CHICLAYO', 'CUSCO', 'HUANCAYO',
    'PIURA', 'TRUJILLO', 'LIMA', 'ICA', 'TACNA', 'PUNO'
]

SKIP_COLUMNS = ['rnkg', 'ranking', 'frc', 'frc.', 'frecuencia', '%', 'miles']

INVALID_EMISORA_PATTERNS = [
    r'^\d+$',           # Solo números
    'audiencia',        # Filas de resumen
    'promedio',
    'total'
]

PIVOT_PRESETS = {
    'yearMonthRegionEmisora': {
        'row_fields': ['AÑO', 'MES_NOMBRE', 'REGION', 'EMISORA/SITE'],
        'value_field': 'SPOTS',
        'aggregation': 'sum'
    },
    'regionEmisora': {
        'row_fields': ['REGION', 'EMISORA/SITE'],
        'value_field': 'SPOTS',
        'aggregation': 'sum'
    },
    'marcaProducto': {
        'row_fields': ['MARCA', 'PRODUCTO'],
        'value_field': 'INVERSION',
        'aggregation': 'sum'
    }
}

MONTH_NAMES = [
    'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
    'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
]

# Umbrales de fuzzy matching
MATCH_THRESHOLD_HIGH = 80    # Verde
MATCH_THRESHOLD_MEDIUM = 50  # Amarillo
# < 50 = Rojo
```

---

### 4.2 Schemas Pydantic

```python
# backend/app/schemas/impactos_radio.py

from pydantic import BaseModel, Field
from typing import Optional, List, Dict, Any
from enum import Enum

class AggregationType(str, Enum):
    SUM = "sum"
    COUNT = "count"
    AVERAGE = "average"
    MIN = "min"
    MAX = "max"

class SpotDataRow(BaseModel):
    """Fila de datos de spots parseada"""
    DIA: str
    REGION: str
    EMISORA_SITE: str = Field(alias="EMISORA/SITE")
    SPOTS: Optional[float] = 0
    INVERSION: Optional[float] = 0
    MARCA: Optional[str] = None
    PRODUCTO: Optional[str] = None
    MEDIO: Optional[str] = None
    # Campos calculados
    AÑO: Optional[str] = None
    MES: Optional[str] = None
    MES_NOMBRE: Optional[str] = None
    SEMANA: Optional[str] = None

    class Config:
        populate_by_name = True

class AudienceData(BaseModel):
    """Datos de audiencia por emisora"""
    emisora: str
    values: Dict[str, float]  # {ciudad: valor_audiencia}

class EmisoraMapping(BaseModel):
    """Mapeo de emisora TXT a Excel"""
    txt_emisora: str
    excel_emisora: Optional[str]
    score: int = Field(ge=0, le=100)
    confirmed: bool = False

class PivotConfig(BaseModel):
    """Configuración para generar pivot table"""
    row_fields: List[str]
    value_field: str
    aggregation_type: AggregationType = AggregationType.SUM
    include_audience: bool = True

class PivotRow(BaseModel):
    """Fila de resultado del pivot"""
    keys: List[str]
    value: float
    count: int
    audience_value: Optional[float] = None
    impactos: Optional[float] = None

class UploadSpotsResponse(BaseModel):
    """Respuesta al subir archivo de spots"""
    filename: str
    row_count: int
    headers: List[str]
    sample_data: List[Dict[str, Any]]

class UploadAudienceResponse(BaseModel):
    """Respuesta al subir archivos de audiencia"""
    files_processed: int
    cities_detected: List[str]
    emisoras_count: int
    mappings: List[EmisoraMapping]

class PivotResponse(BaseModel):
    """Respuesta de generación de pivot"""
    rows: List[PivotRow]
    total_records: int
    total_impactos: Optional[float] = None
```

---

### 4.3 Procesador de Archivos de Spots

```python
# backend/app/processors/impactos_processor.py

import pandas as pd
from io import BytesIO
from typing import Tuple, List, Dict, Any
from datetime import datetime
import re

from app.config.impactos_radio import MONTH_NAMES

def get_month_name(month: int) -> str:
    """Convierte número de mes a nombre"""
    if 1 <= month <= 12:
        return MONTH_NAMES[month - 1]
    return ""

def get_week_number(year: int, month: int, day: int) -> str:
    """Calcula número de semana ISO"""
    try:
        date = datetime(year, month, day)
        week_num = date.isocalendar()[1]
        return f"Sem {week_num}"
    except ValueError:
        return ""

def normalize_header(header: str) -> str:
    """Normaliza nombres de columnas"""
    header = header.strip()
    # Normalizar REGION/ÁMBITO y variaciones con encoding corrupto
    if header.upper().startswith('REGION/') or 'MBITO' in header.upper():
        return 'REGION'
    return header

def parse_date_fields(row: Dict[str, Any]) -> Dict[str, Any]:
    """Extrae AÑO, MES, MES_NOMBRE, SEMANA desde campo DIA"""
    date_field = row.get('DIA', '')
    if not date_field:
        return row

    try:
        # Soporta dd/mm/yyyy y d/m/yyyy
        parts = str(date_field).split('/')
        if len(parts) == 3:
            day = int(parts[0])
            month = int(parts[1])
            year = int(parts[2])

            row['AÑO'] = str(year)
            row['MES'] = str(month).zfill(2)
            row['MES_NOMBRE'] = get_month_name(month)
            row['SEMANA'] = get_week_number(year, month, day)
    except (ValueError, IndexError):
        pass

    return row

def parse_txt_file(content: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    """
    Parsea archivo TXT delimitado por pipes (|)

    Retorna: (headers, data_rows)
    """
    lines = [line.strip() for line in content.split('\n') if line.strip()]

    # Buscar línea de headers
    header_line_index = -1

    # Primero: buscar línea que empieza con #|
    for i, line in enumerate(lines):
        if line.startswith('#|'):
            header_line_index = i
            break

    # Fallback: buscar línea con >10 pipes
    if header_line_index == -1:
        for i, line in enumerate(lines):
            if line.count('|') > 10:
                header_line_index = i
                break

    if header_line_index == -1:
        raise ValueError("No se encontró la línea de encabezados")

    # Parsear headers
    header_line = lines[header_line_index]
    headers = [normalize_header(h.replace('#', '')) for h in header_line.split('|')]

    # Agregar campos calculados
    computed_fields = ['AÑO', 'MES', 'MES_NOMBRE', 'SEMANA']
    headers.extend(computed_fields)

    # Parsear datos
    data_rows = []
    for i in range(header_line_index + 1, len(lines)):
        line = lines[i]
        if not line or line.startswith('#'):
            continue

        values = [v.strip() for v in line.split('|')]

        # Verificar que tiene suficientes columnas
        if len(values) < len(headers) - len(computed_fields):
            continue

        row = {}
        for j, header in enumerate(headers):
            if j < len(values):
                row[header] = values[j]
            else:
                row[header] = None

        # Calcular campos de fecha
        row = parse_date_fields(row)
        data_rows.append(row)

    return headers, data_rows

def parse_excel_file(file_content: bytes) -> Tuple[List[str], List[Dict[str, Any]]]:
    """
    Parsea archivo Excel con estructura de spots

    Retorna: (headers, data_rows)
    """
    df = pd.read_excel(BytesIO(file_content), dtype=str)

    if df.empty:
        raise ValueError("El archivo Excel está vacío")

    # Normalizar headers
    df.columns = [normalize_header(str(col)) for col in df.columns]

    # Eliminar duplicados de columnas (mantener primera)
    df = df.loc[:, ~df.columns.duplicated()]

    # Convertir a lista de diccionarios
    data_rows = df.fillna('').to_dict('records')

    # Agregar campos calculados a cada fila
    for row in data_rows:
        row = parse_date_fields(row)

    headers = list(df.columns) + ['AÑO', 'MES', 'MES_NOMBRE', 'SEMANA']

    return headers, data_rows

def process_spots_file(filename: str, content: bytes) -> Tuple[List[str], List[Dict[str, Any]]]:
    """
    Procesa archivo de spots (TXT o Excel)

    Args:
        filename: Nombre del archivo
        content: Contenido en bytes

    Returns:
        (headers, data_rows)
    """
    if filename.lower().endswith('.txt'):
        text_content = content.decode('utf-8')
        return parse_txt_file(text_content)
    elif filename.lower().endswith(('.xlsx', '.xls')):
        return parse_excel_file(content)
    else:
        raise ValueError(f"Tipo de archivo no soportado: {filename}")
```

---

### 4.4 Procesador de Archivos de Audiencia

```python
# backend/app/processors/audiencia_processor.py

import pandas as pd
from io import BytesIO
from typing import Tuple, List, Dict, Optional
import re

from app.config.impactos_radio import KNOWN_CITIES, SKIP_COLUMNS, INVALID_EMISORA_PATTERNS
from app.schemas.impactos_radio import AudienceData

def detect_city_from_excel(df: pd.DataFrame, filename: str) -> Optional[str]:
    """
    Detecta ciudad desde:
    1. Fila 4 del Excel (busca "Ciudad:" y siguiente celda)
    2. Nombre del archivo
    """
    # Intentar desde fila 4 (índice 3)
    try:
        # Leer las primeras filas raw para buscar "Ciudad:"
        for col_idx in range(min(10, len(df.columns))):
            for row_idx in range(min(5, len(df))):
                cell_value = str(df.iloc[row_idx, col_idx]).strip().lower()
                if 'ciudad' in cell_value:
                    # Buscar en siguiente celda
                    if col_idx + 1 < len(df.columns):
                        city = str(df.iloc[row_idx, col_idx + 1]).strip().upper()
                        if city and city != 'NAN':
                            return city
    except Exception:
        pass

    # Fallback: extraer de nombre de archivo
    filename_upper = filename.upper()
    for city in KNOWN_CITIES:
        if city in filename_upper:
            return city

    return None

def is_valid_emisora(emisora_str: str) -> bool:
    """Valida que la string sea una emisora válida"""
    if not emisora_str or not emisora_str.strip():
        return False

    emisora_lower = emisora_str.lower().strip()

    for pattern in INVALID_EMISORA_PATTERNS:
        if pattern.startswith('^'):
            # Es regex
            if re.match(pattern, emisora_str):
                return False
        else:
            # Es substring
            if pattern in emisora_lower:
                return False

    return True

def find_emisora_column(df: pd.DataFrame) -> Optional[str]:
    """Encuentra la columna de emisoras"""
    columns = df.columns.tolist()

    # Intento 1: nombre exacto "Emisora"
    for col in columns:
        if col.lower().strip() == 'emisora':
            return col

    # Intento 2: contiene "emisora"
    for col in columns:
        if 'emisora' in col.lower():
            return col

    # Intento 3: columna con mayoría de texto (>30%)
    for col in columns:
        col_lower = col.lower().strip()
        if col_lower in SKIP_COLUMNS:
            continue
        if any(city in col.upper() for city in KNOWN_CITIES):
            continue

        text_count = 0
        for val in df[col].dropna():
            str_val = str(val).strip()
            if re.search(r'[a-zA-Z]', str_val) and not str_val.replace('.', '').replace(',', '').isdigit():
                text_count += 1

        if text_count > len(df) * 0.3:
            return col

    return None

def find_value_column(df: pd.DataFrame, emisora_col: str) -> Optional[str]:
    """Encuentra la columna de valores de audiencia"""
    columns = df.columns.tolist()

    # Intento 1: columna "Miles"
    for col in columns:
        if 'miles' in col.lower():
            return col

    # Intento 2: columna "%"
    for col in columns:
        if col.strip() == '%':
            return col

    # Intento 3: primera columna numérica que no sea ranking
    for col in columns:
        col_lower = col.lower().strip()
        if col_lower in SKIP_COLUMNS:
            continue
        if col == emisora_col:
            continue

        numeric_count = df[col].apply(lambda x: pd.to_numeric(x, errors='coerce')).notna().sum()
        if numeric_count > len(df) * 0.5:
            return col

    return None

def process_audience_file(filename: str, content: bytes) -> Tuple[str, List[Dict]]:
    """
    Procesa un archivo Excel de audiencia

    Returns:
        (ciudad, data_rows)
    """
    # Leer Excel completo para detectar ciudad
    df_full = pd.read_excel(BytesIO(content), header=None)
    ciudad = detect_city_from_excel(df_full, filename)

    if not ciudad:
        raise ValueError(f"No se pudo detectar la ciudad para {filename}")

    # Encontrar fila de headers (buscar "Emisora" o "Rnkg")
    header_row = 0
    for idx in range(min(10, len(df_full))):
        row_values = df_full.iloc[idx].astype(str).str.lower().tolist()
        if 'emisora' in row_values or 'rnkg' in row_values:
            header_row = idx
            break

    # Leer con el header correcto
    df = pd.read_excel(BytesIO(content), header=header_row)

    if df.empty:
        raise ValueError(f"El archivo {filename} está vacío")

    # Encontrar columnas
    emisora_col = find_emisora_column(df)
    if not emisora_col:
        raise ValueError(f"No se encontró columna de emisoras en {filename}")

    value_col = find_value_column(df, emisora_col)

    # Columna de frecuencia (para "Otras Emisoras")
    frc_col = None
    for col in df.columns:
        if col.lower().strip() in ['frc', 'frc.', 'frecuencia']:
            frc_col = col
            break

    # Procesar filas
    data_rows = []
    for _, row in df.iterrows():
        emisora = str(row[emisora_col]).strip() if pd.notna(row[emisora_col]) else ''

        if not is_valid_emisora(emisora):
            continue

        # Manejar "Otras Emisoras"
        if frc_col and 'otras emisoras' in emisora.lower():
            frc = str(row[frc_col]).strip().upper() if pd.notna(row[frc_col]) else ''
            if frc in ['AM', 'FM', 'FM/AM']:
                emisora = f"{emisora}-{frc}"

        # Obtener valor de audiencia
        value = 0.0
        if value_col and pd.notna(row[value_col]):
            try:
                value = float(row[value_col])
            except (ValueError, TypeError):
                value = 0.0

        data_rows.append({
            'emisora': emisora,
            'ciudad': ciudad,
            'value': value
        })

    return ciudad, data_rows

def combine_audience_data(all_parsed_data: List[Tuple[str, str, List[Dict]]]) -> Tuple[List[AudienceData], List[str], List[str]]:
    """
    Combina datos de múltiples archivos de audiencia

    Args:
        all_parsed_data: Lista de (filename, ciudad, data_rows)

    Returns:
        (audience_data, emisoras_list, regions_list)
    """
    emisora_map = {}  # emisora -> {ciudad: value}
    regions = set()

    for filename, ciudad, data_rows in all_parsed_data:
        if not ciudad:
            continue

        regions.add(ciudad)

        for row in data_rows:
            emisora = row['emisora']
            value = row['value']

            if emisora not in emisora_map:
                emisora_map[emisora] = {}

            # Solo guardar si no existe (primera ocurrencia)
            if ciudad not in emisora_map[emisora]:
                emisora_map[emisora][ciudad] = value

    # Convertir a estructura final
    audience_data = [
        AudienceData(emisora=emisora, values=values)
        for emisora, values in sorted(emisora_map.items())
    ]

    emisoras_list = sorted(emisora_map.keys())
    regions_list = sorted(regions)

    return audience_data, emisoras_list, regions_list
```

---

### 4.5 Fuzzy Matcher (Levenshtein)

```python
# backend/app/processors/fuzzy_matcher.py

from typing import List, Tuple, Optional
import re
import unicodedata

# Usar rapidfuzz para mejor performance (pip install rapidfuzz)
try:
    from rapidfuzz import fuzz
    USE_RAPIDFUZZ = True
except ImportError:
    USE_RAPIDFUZZ = False

from app.config.impactos_radio import MATCH_THRESHOLD_HIGH
from app.schemas.impactos_radio import EmisoraMapping

def normalize_emisora_name(name: str) -> str:
    """Normaliza nombre de emisora para matching"""
    if not name:
        return ""

    result = name.upper()

    # Remover acentos
    result = unicodedata.normalize('NFD', result)
    result = ''.join(c for c in result if unicodedata.category(c) != 'Mn')

    # Remover sufijos de radio
    result = re.sub(r'\s*(FM|AM|F\.M\.|A\.M\.)\s*$', '', result)

    # Remover puntos (R.P.P. -> RPP)
    result = result.replace('.', '')

    # Normalizar espacios
    result = ' '.join(result.split())

    return result.strip()

def normalize_string(s: str) -> str:
    """Normalización más agresiva para comparación"""
    if not s:
        return ""

    result = normalize_emisora_name(s)

    # Remover FM/AM en cualquier posición
    result = re.sub(r'\s*(FM|AM|F\.M\.|A\.M\.)\s*', '', result)

    # Mantener solo alfanuméricos
    result = re.sub(r'[^A-Z0-9]', '', result)

    return result

def levenshtein_distance(str1: str, str2: str) -> int:
    """Calcula distancia de Levenshtein entre dos strings"""
    m, n = len(str1), len(str2)

    # Crear matriz de distancias
    dp = [[0] * (n + 1) for _ in range(m + 1)]

    # Inicializar primera fila y columna
    for i in range(m + 1):
        dp[i][0] = i
    for j in range(n + 1):
        dp[0][j] = j

    # Llenar matriz
    for i in range(1, m + 1):
        for j in range(1, n + 1):
            if str1[i - 1] == str2[j - 1]:
                dp[i][j] = dp[i - 1][j - 1]
            else:
                dp[i][j] = 1 + min(
                    dp[i - 1][j],      # Eliminación
                    dp[i][j - 1],      # Inserción
                    dp[i - 1][j - 1]   # Sustitución
                )

    return dp[m][n]

def calculate_similarity(str1: str, str2: str) -> int:
    """
    Calcula porcentaje de similitud (0-100) entre dos strings

    Algoritmo:
    1. Match exacto después de normalización → 100%
    2. Si uno contiene al otro → ratio de longitudes
    3. Si no, Levenshtein distance convertido a porcentaje
    """
    # Usar rapidfuzz si está disponible (más rápido)
    if USE_RAPIDFUZZ:
        # Normalizar primero
        emisora1 = normalize_emisora_name(str1)
        emisora2 = normalize_emisora_name(str2)

        if emisora1 == emisora2:
            return 100

        # Usar ratio de rapidfuzz
        return int(fuzz.ratio(emisora1, emisora2))

    # Implementación manual
    emisora1 = normalize_emisora_name(str1)
    emisora2 = normalize_emisora_name(str2)

    # Match exacto después de normalización de emisora
    if emisora1 == emisora2:
        return 100

    norm1 = normalize_string(str1)
    norm2 = normalize_string(str2)

    # Match exacto después de normalización completa
    if norm1 == norm2:
        return 100

    # Verificar si uno contiene al otro
    if norm1 and norm2:
        if norm1 in norm2 or norm2 in norm1:
            longer = max(len(norm1), len(norm2))
            shorter = min(len(norm1), len(norm2))
            return round((shorter / longer) * 100)

        # También verificar con nombres de emisora
        if emisora1 in emisora2 or emisora2 in emisora1:
            longer = max(len(emisora1), len(emisora2))
            shorter = min(len(emisora1), len(emisora2))
            return round((shorter / longer) * 100)

    # Levenshtein distance
    max_len = max(len(norm1), len(norm2))
    if max_len == 0:
        return 100

    distance = levenshtein_distance(norm1, norm2)
    return round((1 - distance / max_len) * 100)

def find_best_match(txt_emisora: str, excel_emisoras: List[str]) -> Tuple[Optional[str], int]:
    """
    Encuentra la mejor coincidencia para una emisora

    Returns:
        (mejor_match, score)
    """
    best_match = None
    best_score = 0

    for excel_emisora in excel_emisoras:
        score = calculate_similarity(txt_emisora, excel_emisora)
        if score > best_score:
            best_score = score
            best_match = excel_emisora

    return best_match, best_score

def create_initial_mappings(
    txt_emisoras: List[str],
    excel_emisoras: List[str]
) -> List[EmisoraMapping]:
    """
    Crea mapeos iniciales usando fuzzy matching

    Returns:
        Lista de EmisoraMapping con score y estado confirmed
    """
    mappings = []

    for txt_emisora in txt_emisoras:
        match, score = find_best_match(txt_emisora, excel_emisoras)

        mappings.append(EmisoraMapping(
            txt_emisora=txt_emisora,
            excel_emisora=match,
            score=score,
            confirmed=score >= MATCH_THRESHOLD_HIGH
        ))

    return mappings
```

---

### 4.6 Generador de Pivot Table

```python
# backend/app/processors/pivot_generator.py

from typing import List, Dict, Any, Optional
from collections import defaultdict

from app.schemas.impactos_radio import (
    PivotConfig, PivotRow, AudienceData, EmisoraMapping, AggregationType
)

def get_audience_value(
    region: str,
    emisora: str,
    audience_data: List[AudienceData],
    mappings: Dict[str, str]  # txt_emisora -> excel_emisora
) -> Optional[float]:
    """
    Obtiene valor de audiencia para combinación región/emisora
    """
    if not region or not emisora:
        return None

    normalized_region = region.upper().strip()

    # Obtener emisora mapeada
    excel_emisora = mappings.get(emisora)
    if not excel_emisora:
        return None

    # Buscar en datos de audiencia
    for aud in audience_data:
        if aud.emisora == excel_emisora:
            return aud.values.get(normalized_region)

    return None

def calculate_aggregation(values: List[float], agg_type: AggregationType) -> float:
    """Calcula agregación según tipo"""
    if not values:
        return 0.0

    if agg_type == AggregationType.SUM:
        return sum(values)
    elif agg_type == AggregationType.COUNT:
        return len(values)
    elif agg_type == AggregationType.AVERAGE:
        return sum(values) / len(values)
    elif agg_type == AggregationType.MIN:
        return min(values)
    elif agg_type == AggregationType.MAX:
        return max(values)
    else:
        return sum(values)

def create_pivot_data(
    data: List[Dict[str, Any]],
    config: PivotConfig,
    audience_data: Optional[List[AudienceData]] = None,
    mappings: Optional[Dict[str, str]] = None
) -> List[PivotRow]:
    """
    Genera datos de pivot table

    Algoritmo:
    1. Agrupa por combinación de row_fields
    2. Acumula valores del value_field
    3. Calcula agregación
    4. Si hay audiencia, calcula impactos

    FÓRMULA DE IMPACTOS:
    impactos = audience_value * aggregated_value * 1000
    (audiencia en "Miles" × spots × 1000 = impactos totales)
    """
    # Detectar índices de campos especiales
    region_field_index = -1
    emisora_field_index = -1

    for i, field in enumerate(config.row_fields):
        if field == 'REGION':
            region_field_index = i
        elif field == 'EMISORA/SITE':
            emisora_field_index = i

    # Agrupar datos
    pivot = defaultdict(lambda: {
        'keys': [],
        'values': [],
        'count': 0,
        'region': None,
        'emisora': None
    })

    for row in data:
        # Crear key desde campos
        key_parts = []
        for field in config.row_fields:
            value = row.get(field, '') or '(vacío)'
            key_parts.append(str(value))

        key = '|||'.join(key_parts)

        entry = pivot[key]
        entry['keys'] = key_parts
        entry['count'] += 1

        # Guardar región y emisora para lookup de audiencia
        if region_field_index >= 0:
            entry['region'] = key_parts[region_field_index]
        if emisora_field_index >= 0:
            entry['emisora'] = key_parts[emisora_field_index]

        # Acumular valor
        if config.value_field:
            try:
                val = float(row.get(config.value_field, 0) or 0)
                entry['values'].append(val)
            except (ValueError, TypeError):
                pass

    # Calcular agregaciones y crear resultado
    result = []

    for key, entry in pivot.items():
        # Calcular valor agregado
        aggregated_value = calculate_aggregation(
            entry['values'],
            config.aggregation_type
        )

        # Obtener audiencia si aplica
        audience_value = None
        impactos = None

        if config.include_audience and audience_data and mappings:
            if entry['region'] and entry['emisora']:
                audience_value = get_audience_value(
                    entry['region'],
                    entry['emisora'],
                    audience_data,
                    mappings
                )

                # FÓRMULA CRÍTICA: Impactos = audiencia * valor * 1000
                if audience_value is not None and aggregated_value:
                    impactos = audience_value * aggregated_value * 1000

        result.append(PivotRow(
            keys=entry['keys'],
            value=aggregated_value,
            count=entry['count'],
            audience_value=audience_value,
            impactos=impactos
        ))

    # Ordenar por keys
    result.sort(key=lambda x: x.keys)

    return result
```

---

### 4.7 Endpoints FastAPI

```python
# backend/app/api/routes/impactos_radio.py

from fastapi import APIRouter, UploadFile, File, HTTPException
from fastapi.responses import StreamingResponse
from typing import List, Optional
import pandas as pd
from io import BytesIO

from app.schemas.impactos_radio import (
    UploadSpotsResponse, UploadAudienceResponse, PivotConfig,
    PivotResponse, EmisoraMapping
)
from app.processors.impactos_processor import process_spots_file
from app.processors.audiencia_processor import process_audience_file, combine_audience_data
from app.processors.fuzzy_matcher import create_initial_mappings
from app.processors.pivot_generator import create_pivot_data

router = APIRouter(prefix="/api/impactos-radio", tags=["Impactos Radio"])

# Estado en memoria (en producción usar Redis o DB)
_session_data = {}

@router.post("/upload-spots", response_model=UploadSpotsResponse)
async def upload_spots_file(file: UploadFile = File(...)):
    """
    Paso 1: Sube archivo de spots (TXT o Excel)
    """
    content = await file.read()

    try:
        headers, data = process_spots_file(file.filename, content)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))

    # Guardar en sesión
    session_id = "current"  # En producción: generar UUID
    _session_data[session_id] = {
        'spots_headers': headers,
        'spots_data': data
    }

    return UploadSpotsResponse(
        filename=file.filename,
        row_count=len(data),
        headers=headers,
        sample_data=data[:5]
    )

@router.post("/upload-audience", response_model=UploadAudienceResponse)
async def upload_audience_files(files: List[UploadFile] = File(...)):
    """
    Paso 2: Sube archivos de audiencia (múltiples Excel)
    """
    session_id = "current"
    session = _session_data.get(session_id, {})
    spots_data = session.get('spots_data', [])

    if not spots_data:
        raise HTTPException(status_code=400, detail="Primero sube el archivo de spots")

    all_parsed = []

    for file in files:
        if not file.filename.lower().endswith(('.xlsx', '.xls')):
            raise HTTPException(
                status_code=400,
                detail=f"Archivo no es Excel: {file.filename}"
            )

        content = await file.read()

        try:
            ciudad, data = process_audience_file(file.filename, content)
            all_parsed.append((file.filename, ciudad, data))
        except ValueError as e:
            raise HTTPException(status_code=400, detail=str(e))

    # Combinar datos
    audience_data, emisoras_list, regions_list = combine_audience_data(all_parsed)

    # Obtener emisoras únicas del TXT
    txt_emisoras = list(set(
        row.get('EMISORA/SITE', '')
        for row in spots_data
        if row.get('EMISORA/SITE')
    ))

    # Crear mapeos iniciales
    mappings = create_initial_mappings(txt_emisoras, emisoras_list)

    # Guardar en sesión
    _session_data[session_id].update({
        'audience_data': audience_data,
        'audience_emisoras': emisoras_list,
        'audience_regions': regions_list,
        'mappings': {m.txt_emisora: m for m in mappings}
    })

    return UploadAudienceResponse(
        files_processed=len(files),
        cities_detected=regions_list,
        emisoras_count=len(emisoras_list),
        mappings=mappings
    )

@router.put("/mappings")
async def update_mappings(mappings: List[EmisoraMapping]):
    """
    Paso 2.5: Actualiza mapeos de emisoras
    """
    session_id = "current"
    session = _session_data.get(session_id, {})

    if 'mappings' not in session:
        raise HTTPException(status_code=400, detail="No hay mapeos para actualizar")

    for mapping in mappings:
        session['mappings'][mapping.txt_emisora] = mapping

    return {"status": "ok", "updated": len(mappings)}

@router.post("/generate-pivot", response_model=PivotResponse)
async def generate_pivot(config: PivotConfig):
    """
    Paso 4: Genera tabla pivot
    """
    session_id = "current"
    session = _session_data.get(session_id, {})

    spots_data = session.get('spots_data', [])
    if not spots_data:
        raise HTTPException(status_code=400, detail="No hay datos de spots")

    # Preparar mapeos como dict
    mappings_dict = {}
    if session.get('mappings'):
        mappings_dict = {
            txt: m.excel_emisora
            for txt, m in session['mappings'].items()
            if m.excel_emisora
        }

    # Generar pivot
    rows = create_pivot_data(
        data=spots_data,
        config=config,
        audience_data=session.get('audience_data'),
        mappings=mappings_dict
    )

    # Calcular total de impactos
    total_impactos = sum(r.impactos or 0 for r in rows)

    return PivotResponse(
        rows=rows,
        total_records=len(spots_data),
        total_impactos=total_impactos if total_impactos > 0 else None
    )

@router.post("/export-excel")
async def export_to_excel(config: PivotConfig):
    """
    Exporta pivot a Excel
    """
    session_id = "current"
    session = _session_data.get(session_id, {})

    spots_data = session.get('spots_data', [])
    if not spots_data:
        raise HTTPException(status_code=400, detail="No hay datos")

    # Generar pivot
    mappings_dict = {}
    if session.get('mappings'):
        mappings_dict = {
            txt: m.excel_emisora
            for txt, m in session['mappings'].items()
            if m.excel_emisora
        }

    rows = create_pivot_data(
        data=spots_data,
        config=config,
        audience_data=session.get('audience_data'),
        mappings=mappings_dict
    )

    # Crear DataFrame
    data_for_df = []
    for row in rows:
        row_dict = {}
        for i, field in enumerate(config.row_fields):
            row_dict[field] = row.keys[i]
        row_dict['Valor'] = row.value
        if config.include_audience:
            row_dict['Audiencia'] = row.audience_value
            row_dict['Impactos'] = row.impactos
        data_for_df.append(row_dict)

    df = pd.DataFrame(data_for_df)

    # Generar Excel
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Impactos Radio')

    output.seek(0)

    from datetime import datetime
    filename = f"Impactos_Radio_{datetime.now().strftime('%d-%m-%Y_%H%M')}.xlsx"

    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )
```

---

### 4.8 Componente React Principal

```jsx
// frontend/src/pages/ImpactosRadio.jsx

import React, { useState } from 'react';
import FileUploader from '../components/ImpactosRadio/FileUploader';
import AudienceUploader from '../components/ImpactosRadio/AudienceUploader';
import EmisoraMapper from '../components/ImpactosRadio/EmisoraMapper';
import PivotConfig from '../components/ImpactosRadio/PivotConfig';
import PivotTable from '../components/ImpactosRadio/PivotTable';

const STEPS = [
  { id: 1, name: 'Datos TXT' },
  { id: 2, name: 'Audiencia' },
  { id: 3, name: 'Configurar' },
  { id: 4, name: 'Resultados' }
];

export default function ImpactosRadio() {
  const [currentStep, setCurrentStep] = useState(1);
  const [spotsData, setSpotsData] = useState(null);
  const [audienceData, setAudienceData] = useState(null);
  const [mappings, setMappings] = useState([]);
  const [pivotConfig, setPivotConfig] = useState(null);
  const [pivotResults, setPivotResults] = useState(null);

  const handleSpotsUploaded = (data) => {
    setSpotsData(data);
    setCurrentStep(2);
  };

  const handleAudienceUploaded = (data) => {
    setAudienceData(data);
    setMappings(data.mappings);
    // Mostrar mapeo si hay emisoras con bajo score
    const hasLowScore = data.mappings.some(m => m.score < 80);
    if (hasLowScore) {
      // Mostrar sección de mapeo
    }
    setCurrentStep(3);
  };

  const handleMappingsConfirmed = (confirmedMappings) => {
    setMappings(confirmedMappings);
    setCurrentStep(3);
  };

  const handlePivotGenerated = (results) => {
    setPivotResults(results);
    setCurrentStep(4);
  };

  return (
    <div className="min-h-screen bg-black text-white">
      {/* Header */}
      <header className="border-b border-[#333] bg-[#0A0A0A]">
        <div className="container mx-auto px-6 py-4">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-[#00FF85] rounded-xl flex items-center justify-center">
              <span className="text-xl">📻</span>
            </div>
            <div>
              <h1 className="text-xl font-bebas text-white">CALCULADORA DE IMPACTOS</h1>
              <p className="text-xs text-gray-500 font-montserrat">Radio</p>
            </div>
          </div>
        </div>
      </header>

      {/* Step Indicator */}
      <div className="container mx-auto px-6 py-8">
        <div className="flex items-center justify-center gap-4 mb-8">
          {STEPS.map((step, index) => (
            <React.Fragment key={step.id}>
              <div className="flex items-center">
                <div className={`
                  w-8 h-8 rounded-full flex items-center justify-center text-sm font-montserrat font-medium
                  ${currentStep > step.id ? 'bg-[#00FF85] text-black' :
                    currentStep === step.id ? 'bg-[#6F42C1] text-white' :
                    'bg-[#333] text-gray-500'}
                `}>
                  {step.id}
                </div>
                <span className={`ml-2 text-sm font-montserrat ${
                  currentStep >= step.id ? 'text-white' : 'text-gray-500'
                }`}>
                  {step.name}
                </span>
              </div>
              {index < STEPS.length - 1 && (
                <div className="w-12 h-0.5 bg-[#333]" />
              )}
            </React.Fragment>
          ))}
        </div>

        {/* Step Content */}
        <div className="max-w-4xl mx-auto">
          {currentStep === 1 && (
            <FileUploader onUploaded={handleSpotsUploaded} />
          )}

          {currentStep === 2 && (
            <AudienceUploader onUploaded={handleAudienceUploaded} />
          )}

          {currentStep === 3 && (
            <>
              {mappings.some(m => m.score < 80) && (
                <EmisoraMapper
                  mappings={mappings}
                  audienceEmisoras={audienceData?.emisoras || []}
                  onConfirm={handleMappingsConfirmed}
                />
              )}
              <PivotConfig
                headers={spotsData?.headers || []}
                onGenerate={handlePivotGenerated}
              />
            </>
          )}

          {currentStep === 4 && (
            <PivotTable
              data={pivotResults}
              onNewAnalysis={() => setCurrentStep(3)}
            />
          )}
        </div>
      </div>

      {/* Footer */}
      <footer className="border-t border-[#333] mt-12">
        <div className="container mx-auto px-6 py-4">
          <p className="text-center text-sm text-gray-500 font-montserrat">
            Calculadora de Impactos Radio | Reset
          </p>
        </div>
      </footer>
    </div>
  );
}
```

---

## 5. Mejoras a Implementar

| Problema Legacy | Solución SiReset |
|-----------------|------------------|
| Variables globales mutables | Estado encapsulado en hooks React + sesiones FastAPI |
| Ciudades hardcodeadas | Mover a `config/impactos_radio.json` editable |
| Sin validación de entrada | Schemas Pydantic con validación estricta |
| Console.logs en producción | Usar logging de Python con niveles |
| Funciones >50 líneas | Dividir en módulos especializados |
| Código duplicado (emisora detection) | Función reutilizable `find_emisora_column()` |
| innerHTML (riesgo XSS) | Usar JSX de React (auto-escape) |
| Sin manejo de errores | try/catch + HTTPException + error boundaries |
| Magic numbers | Constantes nombradas en `config/` |
| Presets hardcodeados | JSON configurable |

---

## 6. Plan de Implementación

### Día 1: Setup + Schemas
- [ ] Crear estructura de carpetas
- [ ] Crear `config/impactos_radio.py` con constantes
- [ ] Crear `schemas/impactos_radio.py` con Pydantic models
- [ ] Crear tests unitarios para schemas

### Día 2: Procesadores Backend
- [ ] Implementar `impactos_processor.py` (parseo TXT/Excel)
- [ ] Implementar `audiencia_processor.py` (multi-file)
- [ ] Implementar `fuzzy_matcher.py` (Levenshtein)
- [ ] Tests unitarios para procesadores

### Día 3: Pivot + Endpoints
- [ ] Implementar `pivot_generator.py`
- [ ] Implementar todos los endpoints en `routes/impactos_radio.py`
- [ ] Agregar export Excel con pandas
- [ ] Tests de integración de endpoints

### Día 4: Frontend
- [ ] Crear `pages/ImpactosRadio.jsx`
- [ ] Crear componentes:
  - `FileUploader.jsx`
  - `AudienceUploader.jsx`
  - `EmisoraMapper.jsx`
  - `PivotConfig.jsx`
  - `PivotTable.jsx`
- [ ] Aplicar Design System Reset (colores, fonts, border-radius)

### Día 5: Integración + Testing
- [ ] Agregar ruta en `App.jsx`
- [ ] Agregar al sidebar/dashboard
- [ ] Testing end-to-end con archivos reales
- [ ] Fix bugs y ajustes finales
- [ ] Documentar en README

---

## 7. Checklist Final

### Antes de PR:

#### Backend
- [ ] Endpoints documentados en Swagger (`/docs`)
- [ ] Validaciones con Pydantic implementadas
- [ ] Manejo de errores con HTTPException
- [ ] Logging configurado (sin print/console.log)
- [ ] Tests unitarios pasando
- [ ] Tests de integración pasando

#### Frontend
- [ ] Estilos Reset aplicados:
  - [ ] Background: `#000000` / Cards: `#1A1A1A`
  - [ ] Accent: `#00FF85`
  - [ ] Tablas: `#6F42C1`
  - [ ] Fonts: Bebas Neue / Montserrat
  - [ ] Border radius: 12px
- [ ] Responsive design
- [ ] Loading states
- [ ] Error handling con toasts

#### General
- [ ] Funciona igual que legacy (mismos resultados)
- [ ] Fórmula de impactos verificada: `spots × audiencia × 1000`
- [ ] Multi-file upload funcional
- [ ] Fuzzy matching funcional con umbrales (80/50)
- [ ] Export Excel funcional
- [ ] Sin console.logs en producción
- [ ] README actualizado

---

## 8. Archivos de Prueba

### Estructura esperada TXT (pipe-delimited):
```
#|DIA|REGION|EMISORA/SITE|SPOTS|INVERSION|MARCA|PRODUCTO
01/01/2024|LIMA|RPP FM|15|500.00|COCA COLA|SPRITE
01/01/2024|AREQUIPA|EXITOSA|8|250.00|COCA COLA|FANTA
```

### Estructura esperada Excel Audiencia:
```
Fila 4: [Ciudad:] [AREQUIPA]
Fila 7: [Rnkg] [Emisora] [Frc.] [Miles] [%]
Fila 8: [1] [RPP] [FM] [45.2] [12.5]
Fila 9: [2] [Exitosa] [FM] [38.1] [10.2]
```

---

*Documento de migración generado automáticamente.*
*Versión: 1.0 | Fecha: 2026-01-07*
