# Generador de Índice y Catálogo Documental desde Archivos Comprimidos

Sistema automatizado de alto rendimiento para la **extracción de metadatos, indexación jerárquica, análisis de duplicados y auditoría documental** a partir de archivos comprimidos RAR (incluyendo archivos multivolumen `.part01.rar`, `.part02.rar`, etc.) y paquetes anidados (`.zip`, `.7z`, `.rar`).

El sistema genera un **libro corporativo en Microsoft Excel (`.xlsx`)** con diseño profesional, tipos de archivo catalogados, árbol visual con niveles jerárquicos colapsables nativos de Excel, detección de duplicados y advertencias de rutas largas.

---

## Características Principales

- **Inspección en Streaming sin Descompresión Total:**  
  Analiza archivos RAR de decenas o cientos de gigabytes leyendo directamente el flujo de metadatos mediante `UnRAR` (`vta -v`), evitando saturar el almacenamiento en disco.
- **Inspección de Archivos Comprimidos Anidados:**  
  Detecta e inspecciona recursivamente archivos comprimidos internos (`.zip`, `.rar`, `.7z`) en una zona temporal aislada (`.temp_inspect`), garantizando un catálogo 100% completo de los documentos internos.
- **Árbol Jerárquico Interactivo en Excel:**  
  Genera sangrías visuales y asigna niveles de esquema nativos de Excel (`outline_level`), permitiendo al usuario expandir y colapsar carpetas interactivamente mediante los botones de nivel `[+]` y `[-]`.
- **Catálogo de Tipos Amigables:**  
  Clasifica extensiones técnicas en descripciones legibles (PDF, Word, Excel, Planos CAD `.dwg`, Cartografía SIG/GIS `.shp`/`.kml`/`.kmz`, Imágenes, Correos `.msg`, etc.).
- **Auditoría Documental Automatizada:**  
  Identifica **Duplicados Exactos** (mismo nombre y tamaño en bytes), **Posibles Duplicados** (mismo nombre pero distinto tamaño o versiones) y **Rutas Largas** (>200 caracteres, críticas para Windows, OneDrive y SharePoint).
- **Diseño Corporativo Verde Ejecutivo:**  
  Estilizado profesional con tipografía *Segoe UI*, paleta verde corporativa, encabezados congelados, autofiltros y bordes limpios.

---

## Estructura del Repositorio

```text
├── codigo/
│   ├── config.py             # Configuración central, rutas, estilos y catálogo de tipos
│   ├── generar_indice.py     # Script principal de extracción y generación del Excel
│   ├── verificar_indice.py   # Validador y auditor de integridad del libro generado
│   └── ejecutar_indice.bat   # Script Batch para ejecución rápida en Windows
├── docs/                     # Carpeta de entrada para los archivos comprimidos RAR
├── resultado/                # Carpeta de salida con el libro Excel generado
├── .gitignore                # Reglas de exclusión para datos pesados y temporales
└── README.md                 # Documentación del proyecto
```

---

## Requisitos del Sistema

1. **Python 3.10 o superior** instalado en el sistema.
2. **WinRAR / UnRAR**:
   - Por defecto busca `C:\Program Files\WinRAR\UnRAR.exe` o `UnRAR` en el `PATH` del sistema.
   - También es configurable mediante la variable de entorno `UNRAR_EXE` o por parámetro de línea de comandos.
3. **Librerías Python requeridas:**
   - [`openpyxl`](https://openpyxl.readthedocs.io/): Para la manipulación y estilizado de hojas de cálculo Excel.
   - [`py7zr`](https://py7zr.readthedocs.io/) *(opcional)*: Para la inspección de archivos comprimidos anidados `.7z`.

### Instalación de dependencias

Ejecute en la terminal o consola de comandos:

```bash
pip install openpyxl py7zr
```

---

## Modos de Uso

### 1. Ejecución Rápida (Script por Lotes en Windows)

Haga doble clic en:
```text
codigo/ejecutar_indice.bat
```
Este script:
1. Detecta automáticamente el archivo RAR principal dentro de la carpeta `docs/` (o carpetas de datos existentes).
2. Procesa los metadatos y crea el libro Excel en `resultado/`.
3. Ejecuta la auditoría automática con `verificar_indice.py` para asegurar que el archivo cumpla con los estándares.

---

### 2. Ejecución desde Consola (CLI Estándar)

Con los archivos RAR ubicados en la carpeta `docs/`:

```bash
python codigo/generar_indice.py
```

El script buscará automáticamente el primer volumen multivolumen (`*.part01.rar`, `*.part1.rar`) o cualquier archivo `.rar` disponible y creará el Excel en `resultado/Indice_<nombre_archivo>.xlsx`.

---

### 3. Ejecución Personalizada con Argumentos

Puede especificar rutas personalizadas de entrada, salida y límites usando los parámetros de línea de comandos:

```bash
python codigo/generar_indice.py -a "C:\MisDocumentos\Proyecto.part01.rar" -o "resultado/Catalogo_Proyecto.xlsx"
```

#### Parámetros disponibles:

| Parámetro | Argumento | Descripción | Valor por defecto |
| :--- | :--- | :--- | :--- |
| `-a`, `--archive` | `RUTA_RAR` | Ruta al archivo RAR o primer volumen multivolumen | Detección automática en `docs/` |
| `-o`, `--output` | `RUTA_EXCEL` | Ruta de salida del archivo Excel (`.xlsx`) | `resultado/Indice_<nombre>.xlsx` |
| `-u`, `--unrar` | `RUTA_UNRAR` | Ruta al ejecutable `UnRAR.exe` | Detección en WinRAR o `PATH` |
| `--max-path` | `NUMERO` | Límite de longitud de ruta para clasificar como ruta larga | `200` |
| `-h`, `--help` | | Muestra la ayuda de comandos y opciones | |

---

### 4. Auditoría y Verificación del Libro Generado

Para comprobar la integridad estructural y las especificaciones del Excel generado:

```bash
# Audita el archivo más reciente en la carpeta resultado/
python codigo/verificar_indice.py

# O especifica un archivo específico a auditar
python codigo/verificar_indice.py "resultado/Catalogo_Proyecto.xlsx"
```

El verificador validará:
- Existencia de las 5 hojas requeridas.
- Conteo de filas de cada hoja.
- Encabezados estandarizados y ausencia de columnas innecesarias.

---

## Estructura del Libro Excel Generado

El archivo `.xlsx` resultante contiene 5 hojas de trabajo:

| Hoja | Descripción | Contenido |
| :--- | :--- | :--- |
| **1. Índice** | Árbol jerárquico visual | Vista de árbol con sangrías `├──` y `└──`, niveles colapsables nativos de Excel (`outlineLevel`), tipo amigable, tamaño legible, fecha, ruta y origen. |
| **2. Lista de Archivos** | Catálogo plano de documentos | Listado exclusivo de archivos (excluye carpetas) con autofiltro activo, ideal para búsquedas, filtros por extensión o tablas dinámicas. |
| **3. Duplicados** | Archivos idénticos | Archivos que tienen el mismo nombre y exactamente el mismo tamaño en bytes, ubicados en distintas carpetas o subpaquetes. |
| **4. Posibles Duplicados** | Archivos homónimos con diferente tamaño | Documentos que comparten el mismo nombre pero tienen diferente tamaño (posibles revisiones o versiones distintas). |
| **5. Rutas Largas** | Advertencia de rutas extensas | Elementos cuya ruta excede el límite de caracteres (por defecto 200 caracteres), facilitando la prevención de errores de sincronización en OneDrive/SharePoint/Windows. |

---

## Configuración y Personalización

El archivo [`codigo/config.py`](codigo/config.py) centraliza los parámetros globales del sistema:

- **`DOCS_DIR`**: Directorio donde se buscan los archivos comprimidos de entrada.
- **`LONG_PATH_LIMIT`**: Límite numérico de caracteres para la alerta de rutas largas (por defecto `200`).
- **`MAPA_TIPOS`**: Diccionario extensible con mapeos de extensiones de archivo a nombres descriptivos.
- **Estilos Visuales**: Paletas de color HEX, fuentes tipográficas, bordes y alineaciones para openpyxl.

---

## Apoya el Proyecto

Si esta herramienta te ha ahorrado tiempo o te resulta útil en tus proyectos de auditoría y gestión documental, puedes apoyar su mantenimiento y desarrollo continuo:

[![Ko-fi](https://img.shields.io/badge/Ko--fi-Invítame%20un%20café-ff5f5f?style=for-the-badge&logo=ko-fi&logoColor=white)](https://ko-fi.com/TU_USUARIO_KOFI)

---

## Licencia

Distribuido bajo la licencia **MIT**. Consulta el archivo [`LICENSE`](LICENSE) para más detalles.

