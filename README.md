<p align="center">
  <img src="assets/Logo_CCE.png" alt="Colombia Compra Eficiente" width="220"/>
</p>

<h1 align="center">Visualizador de Contratación Pública — 5 Rubros Clave (2021–2026)</h1>

<p align="center">
  <strong>Agencia Nacional de Contratación Pública – Colombia Compra Eficiente (ANCP–CCE)</strong><br/>
  Análisis interactivo de <strong>Vigilancia · Papelería · Tiquetes · Aseo y Cafetería · Tecnología</strong> en SECOP I, SECOP II y Tienda Virtual del Estado Colombiano (TVEC).
</p>

<p align="center">
  <a href="https://dashboardapp5rubros-zyntr6b5sdsgwtcahscxtx.streamlit.app/">
    <img src="https://static.streamlit.io/badges/streamlit_badge_black_white.svg" alt="Abrir en Streamlit Cloud"/>
  </a>
  <img src="https://img.shields.io/badge/Python-3.11%2B-18437F?logo=python&logoColor=white" alt="Python 3.11+"/>
  <img src="https://img.shields.io/badge/Plotly-Interactivo-3A4E6C?logo=plotly&logoColor=white" alt="Plotly"/>
  <img src="https://img.shields.io/badge/Moneda-MM%20COP-D98D36" alt="Moneda MM COP"/>
  <img src="https://img.shields.io/badge/Corte-21%2F12%2F2026-782153" alt="Corte 21/12/2026"/>
</p>

---

## 🎯 Resumen Ejecutivo

Esta aplicación web en **Streamlit** consolida, analiza y permite auditar contrato a contrato la contratación pública colombiana en cinco categorías transversales de alta demanda estatal entre **2021 y 2026** (corte `21/12/2026`), integrando **SECOP I**, **SECOP II** y la **Tienda Virtual del Estado Colombiano (TVEC)** bajo una unidad monetaria unificada en **Miles de Millones de Pesos Colombianos (`MM COP`)**.

### Cifras Consolidadas (`Consolidado_SECOP_TVEC_Rubros_2021_2026_v3 1.xlsx`)

| Rubro Priorizado | SECOP I + II (`MM COP`) | TVEC (`MM COP`) | **Total (`MM COP`)** | % Adopción TVEC | Registros / Órdenes |
|---|---:|---:|---:|---:|---:|
| **1. Vigilancia** | COP $19.747,64 | COP $0,00 | **COP $19.747,64** | 0,0 % | 10.457 |
| **2. Papelería** | COP $1.756,96 | COP $0,02 | **COP $1.756,98** | 0,0 % | 51.770 |
| **3. Tiquetes** | COP $1.963,53 | COP $59,73 | **COP $2.023,26** | 3,0 % | 7.161 |
| **4. Aseo y cafetería** | COP $4.720,20 | COP $5.244,88 | **COP $9.965,08** | **52,6 %** | 44.286 |
| **5. Tecnología** | COP $35.152,61 | COP $9.013,90 | **COP $44.166,51** | **20,4 %** | 115.704 |
| **GRAN TOTAL** | **COP $63.340,94** | **COP $14.318,53** | **COP $77.659,47** | **18,4 %** | **229.378** *(221.936 únicos)* |

> **Equivalente total:** **COP $77,66 billones** (`207.231` registros SECOP + `22.147` órdenes válidas TVEC en 22 instrumentos de agregación de demanda).

---

## 🧭 Módulos del Dashboard (5 Pestañas)

Todos los módulos responden en tiempo real a los **filtros globales del panel lateral** (*Rubro, Vigencia, Plataforma, Orden de Entidad, Departamento, Modalidad*) con botón de reinicio en un clic (`↺ Reiniciar todos los filtros`):

1. **🏠 Inicio**
   * 6 tarjetas KPI dinámicas (`Valor Contratado`, `Registros / Órdenes`, `Contratos / OC Únicos`, `Valor SECOP`, `Valor TVEC`, `% Adopción TVEC`).
   * **Cifras Dinámicas en 4 bloques narrativos** que recalculan automáticamente sus valores y porcentajes según el filtro activo.
   * Radiografía apilada *SECOP vs. TVEC* por rubro y tabla ejecutiva con barras de participación.
2. **🗺️ 1. Panorama y Mapa**
   * **Mapa coroplético departamental de Colombia (33 departamentos DANE, 100 % offline)** con GeoJSON oficial (incluye San Andrés y Providencia), escala degradada azul institucional sin solapamiento (`#E2E8F0` → `#0A2F66`) y filtro interactivo por rangos de gasto.
   * Evolución anual apilada *SECOP vs. TVEC* con curva de `% Adopción TVEC`, estacionalidad mensual comparativa (`2021–2026`) y ranking Top 15 departamentos.
3. **📊 2. Rubros y Evolución**
   * Matriz interactiva *Rubro × Vigencia* con mapa de calor azul ANCP–CCE (conmutable entre *Valor MM COP* / *N° Registros* y por canal *Consolidado / SECOP I / SECOP II / TVEC*).
   * Transición digital `SECOP I → SECOP II → TVEC`, combo anual *Cuantía vs. Volumen*, distribución por Modalidad de Contratación y Top 12 Clases UNSPSC.
4. **🛒 3. Tienda Virtual (TVEC)**
   * Indicadores específicos de la Tienda Virtual y cálculo del **mercado SECOP sin AMP vigente** (`COP $23,47 B` en Vigilancia, Tiquetes y Papelería).
   * Ranking de los **22 instrumentos válidos de agregación**, brecha de agregación 100 % apilada por rubro, evolución anual TVEC y participación por **tamaño empresarial** (Uniones Temporales y MiPymes).
5. **🏛️ 4. Entidades y Buscador**
   * Buscador instantáneo de texto libre por **Entidad Compradora**, **Proveedor** o palabra clave en el **Objeto Contractual**.
   * Rankings Top 15 Entidades y Top 15 Proveedores.
   * **Tabla contractual auditable** con los 500 contratos de mayor cuantía del universo filtrado, **enlace clicable directo a SECOP / Datos Abiertos TVEC** y descarga directa en `CSV` (separado por `;`, UTF-8 con BOM listo para Excel).

---

## ⚙️ Arquitectura y Estructura del Repositorio

```text
Dashboard_Streamlit_5_Rubros/
├── app.py                              # Aplicación principal Streamlit (5 pestañas + identidad visual ANCP–CCE)
├── preparar_datos.py                   # ETL streaming (lxml C-XML → Parquet ZSTD + GeoJSON DANE)
├── requirements.txt                    # Dependencias mínimas para despliegue en nube / local
├── iniciar_dashboard.bat               # Lanzador local en 1 clic para Windows
├── .streamlit/
│   └── config.toml                     # Tema institucional ANCP–CCE (#18437F / #F4F6F9)
├── assets/
│   └── Logo_CCE.png                    # Logo oficial ANCP – Colombia Compra Eficiente
└── data/
    ├── contratacion_5_rubros_v3.parquet # Base optimizada con compresión ZSTD (~19 MB / ~128 MB RAM)
    └── colombia_departamentos.geojson   # Cartografía oficial DANE (33 departamentos, offline)
```

### Optimización de Rendimiento
* El ETL ([preparar_datos.py](preparar_datos.py)) lee directamente los XML internos del libro Excel (`>600 MB` descomprimidos) mediante streaming de memoria constante con `lxml`, tipifica columnas categóricas (`category`) y comprime la tabla final en **Apache Parquet (`ZSTD`)**, reduciendo el insumo de `80,8 MB` en Excel a **`19,0 MB`** en disco y permitiendo tiempos de carga inferiores a `1 s` en memoria (`~128 MB RAM`, totalmente compatible con Streamlit Community Cloud).

---

## 📋 Notas Metodológicas y Calidad de Datos

* **Fuentes oficiales:** SECOP I y SECOP II (*Datos Abiertos*, por año de firma) y Tienda Virtual del Estado Colombiano (*base oficial Subdirección de Negocios*, por año de la orden). Las tres plataformas son mutuamente excluyentes y se consolidan sin duplicar órdenes entre SECOP y TVEC.
* **Cobertura TVEC (22 instrumentos válidos):** incluye los Acuerdos Marco e IAD de *Aseo y Cafetería (III, IV, V)*, *Tecnología (16 instrumentos de ETP, Software, Nube Pública/Privada, Conectividad, Mesa de Servicio y Servicios Digitales)*, *Papelería y Útiles de Oficina II* (2021) y *Tiquetes Aéreos / Tiquetes Aéreos II* (hasta 2023). Excluye **184 órdenes en estado `Cancelado`** y **11 instrumentos ajenos a los 5 rubros** (Servicios BPO, Imágenes Satelitales, Material Pedagógico, Videovigilancia, Fotovoltaicos y Grandes Almacenes).
* **Depuración en SECOP:** excluye contratos de prestación de servicios profesionales y de apoyo a la gestión, personas naturales, arrendamientos de inmuebles, objetos ajenos al rubro (p. ej. concesiones viales/peajes, cable aéreo, alimentación PAE, logística electoral, obras civiles) y registros atípicos por errores evidentes de digitación.
* **Contratos multi-rubro:** cuando un mismo contrato SECOP abarca bienes/servicios de más de un rubro (p. ej. papelería y aseo), aparece en cada rubro correspondiente; por transparencia, el dashboard reporta siempre tanto **Registros / Órdenes (`229.378`)** como **Contratos / Órdenes Únicos (`221.936`)**.

---

## 🚀 Ejecución Local y Actualización de Datos

### 1. Instalación rápida (cualquier entorno Python 3.11+)
```bash
git clone https://github.com/mdtrujillo73/Dashboard_Streamlit_5_Rubros.git
cd Dashboard_Streamlit_5_Rubros
pip install -r requirements.txt
streamlit run app.py
```

### 2. Lanzamiento en 1 clic (Windows local)
Ejecuta directamente con doble clic:
```cmd
iniciar_dashboard.bat
```
El aplicativo se abrirá automáticamente en `http://localhost:8501`.

### 3. Regenerar la caché Parquet ante una nueva versión del Excel
En ejecución local (cuando el archivo `Consolidado_SECOP_TVEC_Rubros_2021_2026_v3 1.xlsx` está disponible):
* Desde terminal:
  ```bash
  python preparar_datos.py
  ```
* O directamente desde el menú lateral del dashboard: **⚙️ Administración de datos → 🔄 Regenerar caché desde Excel**.

### 4. Despliegue en Streamlit Community Cloud
1. Conecta el repositorio `mdtrujillo73/Dashboard_Streamlit_5_Rubros` en [share.streamlit.io](https://share.streamlit.io/).
2. Selecciona la rama `main` y el archivo principal `app.py`.
3. Streamlit Cloud instalará automáticamente las dependencias definidas en `requirements.txt` y levantará el tablero con los datos Parquet precargados en `data/`.

---

## 📄 Transparencia y Fuente Pública

Información pública de contratación estatal dispuesta bajo los principios de transparencia y acceso a la información pública (**Ley 1712 de 2014**) — **Agencia Nacional de Contratación Pública – Colombia Compra Eficiente (ANCP–CCE)**.
