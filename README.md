# 📊 Macro Data Pipeline — INEGI BIE

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&labelColor=555555)
![Type](https://img.shields.io/badge/Type-Data%20Pipeline-84BD00?style=for-the-badge&labelColor=555555)
![Source](https://img.shields.io/badge/Source-INEGI%20API-F47C2C?style=for-the-badge&labelColor=555555)
![Output](https://img.shields.io/badge/Output-Excel%20%7C%20JSON-D4A017?style=for-the-badge&labelColor=555555)
![License](https://img.shields.io/badge/License-MIT-9E9E9E?style=for-the-badge&labelColor=555555)


Consumo + Normalización + Análisis Automático (INEGI API)

## 🎯 Objetivo

Construir un pipeline reproducible que:

1. Consuma series macroeconómicas oficiales del INEGI (API BIE).
2. Genere un histórico estructurado en formato largo.
3. Ejecute un análisis automático de calidad y comportamiento.
4. Produzca evidencia exportable en Excel | JSON.

Este proyecto forma parte del enfoque:

> **Conocimiento → Proyecto → Evidencia**

---

# 🧠 Conocimiento

El pipeline trabaja con indicadores macroeconómicos oficiales del INEGI agrupados en cuatro bloques:

| Bloque | Indicadores |
| --- | --- |
| **INPC** | General, Subyacente, No subyacente |
| **PIB** | Actividades Primarias, Secundarias, Terciarias, Total trimestral |
| **IGAE** | Total, Actividades Secundarias, Actividades Terciarias |
| **ENOE** | Tasa de Desocupación, Tasa de Participación, Informalidad Laboral |
| **IMCP** | Índice Mensual de Consumo Privado (Desestacionalizado y Tendencia) |

Los datos se consumen vía:

```
INEGI API – Banco de Información Económica (BIE)
```

La API devuelve observaciones con:

- `TIME_PERIOD`
- `OBS_VALUE`
- `OBS_STATUS`
- Metadatos adicionales

> **Nota sobre periodicidad:** la mayoría de series son mensuales, pero el PIB es trimestral. El pipeline registra la `periodicidad` declaradaen cada ejecución.

---

# 🏗️ Proyecto

## Arquitectura del flujo

```
1️⃣ Fetch API
2️⃣ Limpieza y normalización
3️⃣ Estructuración en formato largo
4️⃣ Exportación histórico
5️⃣ Análisis automático
6️⃣ Exportación reporte diagnóstico
```

## Estructura de carpetas

```
Project/
└── 02_INEGI/
    ├── .venv/
    ├── output/
    │   ├── INPC_INEGI_YYYYMMDD_HHMM.xlsx
    │   ├── Analisis_INPC_INEGI_YYYYMMDD_HHMM.xlsx
    │   └── Auditoria_INPC_INEGI_YYYYMMDD_HHMM.json
    ├── .env
    ├── .gitignore
    ├── main.py
    ├── README.md
    └── requirements.txt
```

---

# ⚙️ Instalación

**Python requerido:** 3.10+

Usando el archivo de dependencias:

```bash
pip install -r requirements.txt
```

Crear archivo `.env` a partir del ejemplo:

```bash
cp .env.example .env
```

Contenido del `.env`:

```
INEGI_KEY=TU_TOKEN_AQUI
```

> **¿Dónde obtener el token?** Regístrate en el [portal de desarrolladores del INEGI](https://www.inegi.org.mx/servicios/api_indicadores.html) para obtener tu llave de acceso a la API BIE.

---

# ▶️ Ejecución

```bash
python main.py
```

El pipeline ejecuta:

- Descarga todas las series configuradas en la lista de IDs (configura `mis_ids` y `nombres`) 
- Genera histórico completo en formato largo
- Genera análisis automático de calidad
- Genera reporte de auditoría en formato JSON
- Exporta los archivos a `/output`

## Configurar los IDs de series

Los IDs del BIE se definen en el bloque `if __name__ == "__main__"` dentro de `main.py`:

```python
mis_ids = ["910392", "910393", ...]  # IDs del Banco de Información Económica
nombres = {
    "910392": "INPC - General",
    ...
}
```

Para encontrar el ID de cualquier serie: entra al [BIE de INEGI](https://www.inegi.org.mx/servicios/api_indicadores.html), navega al indicador deseado y toma el número de la URL o del detalle del indicador.

---

# 📈 Evidencia generada

## 1️⃣ Histórico Completo

Archivo: `INPC_INEGI_YYYYMMDD_HHMM.xlsx` — hoja `Historico_Completo`

| Columna | Descripción |
| --- | --- |
| `Fecha` | Fecha normalizada `YYYY-MM-01` |
| `TIME_PERIOD` | Periodo original de la API |
| `OBS_VALUE` | Valor numérico de la observación |
| `Indicador` | Nombre del indicador (configurable) |
| `Fecha_Procesamiento` | Timestamp de ejecución |
| `Fuente` | `API_Inegi` |
| `Periodicidad` | `Mensual` / `Trimestral` |

## 2️⃣ Reporte de Análisis

Archivo: `Analisis_INPC_INEGI_YYYYMMDD_HHMM.xlsx` — múltiples hojas:

### Resumen_Indicador
- Observaciones totales y válidas
- Primer y último periodo
- Valor mínimo y fecha
- Valor máximo y fecha
- Conteo de nulos y duplicados por indicador

### Nulos_Global
- Conteo de valores nulos por columna en todo el dataframe

### Duplicados
- Registros con la misma combinación `Indicador` + `TIME_PERIOD`

### Valores_Negativos
- Bandera de control para detectar observaciones negativas inesperadas

---

# 📌 Principios Técnicos Aplicados

- Separación de responsabilidades (`fetch` vs `análisis` vs `exportación`).
- Normalización de fechas (`YYYY-MM-01` para consistencia con series macro).
- Tipificación explícita numérica con `pd.to_numeric(..., errors="coerce")`.
- Control de calidad automatizado en cada ejecución.
- Trazabilidad con timestamp en nombre de archivo y columna de procesamiento.
- Idempotencia: cada ejecución genera archivos nuevos sin sobreescribir.
- Evidencia reproducible y auditable.

---

# 🧭 Decisiones de Diseño

| Decisión | Motivo |
| --- | --- |
| Fecha normalizada `YYYY-MM-01` | Consistencia con series macro mensuales y trimestrales |
| Análisis separado del fetch | Escalabilidad: se puede re-analizar sin re-descargar |
| Nombres de indicadores como dict externo | Flexibilidad para agregar/renombrar series sin tocar la lógica |
| Sheet names truncados a 31 chars | Límite de Excel para nombres de hoja |
| Exportar evidencia con timestamp | Gobernanza de datos y control de versiones |

---

# 🔄️ Flujo

```mermaid
flowchart LR
    A([INEGI API<br/>Datos macro oficiales]) --> B[Pipeline de Datos]
    B --> C[Base Histórica Estructurada]
    C --> D[Análisis Automático]
    D --> E[Reportes y Evidencia]

    B --> B1[Consumo API]
    B --> B2[Limpieza y Normalización]
    B --> B3[Estructura Formato Largo]

    D --> D1[Resumen por Indicador]
    D --> D2[Calidad de Datos]
    D --> D3[Validaciones Automáticas]

    E --> E1[Excel Histórico]
    E --> E2[Excel Análisis]
    E --> E3[Registro de Auditoría]

    classDef core fill:#0f172a,color:#ffffff,stroke:#0f172a,stroke-width:2px;
    classDef block fill:#e2e8f0,color:#0f172a,stroke:#94a3b8;
    classDef out fill:#ecfeff,color:#155e75,stroke:#06b6d4,stroke-width:2px;

    class A,E core;
    class B,C,D block;
    class E1,E2,E3 out;
```

---

# 🛡️ Gobernanza

Cada ejecución genera:

- Archivo histórico con timestamp
- Archivo de análisis con timestamp
- Columna `Fuente` explícita en cada registro
- Columna `Fecha_Procesamiento` para trazabilidad

Permite auditoría, comparación entre ejecuciones y control de versiones de datos.

---

# 🧪 Próximos pasos

**Mediano plazo**
- [ ] Integración con PostgreSQL para persistencia
- [ ] Automatización con n8n o Airflow
- [ ] Dashboard

**Largo plazo**
- [ ] Dockerización
- [ ] CI/CD con GitHub Actions

---

# 🧩 Filosofía del Proyecto

No es solo descargar datos.

Es:

- Entender el indicador.
- Estructurarlo correctamente.
- Validar calidad.
- Generar evidencia.
- Construir narrativa económica.

---

# 👤 Autor


**Edgar Trejo**

Proyecto desarrollado bajo enfoque de:

**Macro Data Engineering + Gobernanza + Evidencia Técnica**