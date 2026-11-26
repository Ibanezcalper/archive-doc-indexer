import os
import shutil
from pathlib import Path
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ==============================================================================
# RUTAS PRINCIPALES DEL SISTEMA
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent.parent
CODIGO_DIR = BASE_DIR / "codigo"
RESULTADO_DIR = BASE_DIR / "resultado"
TEMP_INSPECT_DIR = BASE_DIR / ".temp_inspect"

# Directorio de documentos de entrada (detecta 'docs' o 'docs Ricardo')
DOCS_DIR = BASE_DIR / "docs"
if not DOCS_DIR.exists() and (BASE_DIR / "docs Ricardo").exists():
    DOCS_DIR = BASE_DIR / "docs Ricardo"

# Detección automática del ejecutable UnRAR
def buscar_unrar():
    posibles = [
        os.environ.get("UNRAR_EXE"),
        r"C:\Program Files\WinRAR\UnRAR.exe",
        r"C:\Program Files (x86)\WinRAR\UnRAR.exe",
        shutil.which("unrar"),
        shutil.which("UnRAR"),
    ]
    for p in posibles:
        if p and Path(p).is_file():
            return str(Path(p))
    return r"C:\Program Files\WinRAR\UnRAR.exe"

# Detección automática del archivo RAR principal (multivolumen o único)
def buscar_archivo_rar(directorio=None):
    d = Path(directorio) if directorio else DOCS_DIR
    if not d.exists():
        return None
    
    # Prioridad 1: Primer volumen de archivo dividido (.part01, .part1, .part001)
    patrones_multivolumen = ["*.part01.rar", "*.part1.rar", "*.part001.rar", "*.part0001.rar"]
    for pat in patrones_multivolumen:
        encontrados = sorted(d.glob(pat))
        if encontrados:
            return encontrados[0]
            
    # Prioridad 2: Cualquier archivo .rar en el directorio
    rars = sorted(d.glob("*.rar"))
    if rars:
        return rars[0]
        
    return None

UNRAR_EXE = buscar_unrar()
RAR_MAIN_ARCHIVE = buscar_archivo_rar()

# Archivo Excel de salida por defecto
TARGET_WORKBOOK = RESULTADO_DIR / "Indice_Documentos.xlsx"

# Límite de caracteres para advertencia de rutas largas (compatibilidad Windows/SharePoint)
LONG_PATH_LIMIT = 200

# ==============================================================================
# CATÁLOGO DE TIPOS DE DOCUMENTO AMIGABLES
# ==============================================================================
MAPA_TIPOS = {
    # Documentos y ofimática
    "pdf": "Documento PDF",
    "docx": "Documento Word (.docx)",
    "doc": "Documento Word (.doc)",
    "xlsx": "Hoja de cálculo Excel (.xlsx)",
    "xls": "Hoja de cálculo Excel (.xls)",
    "xlsm": "Hoja de cálculo Excel con macros (.xlsm)",
    "csv": "Archivo de datos CSV (.csv)",
    "pptx": "Presentación PowerPoint (.pptx)",
    "ppt": "Presentación PowerPoint (.ppt)",
    "txt": "Archivo de texto (.txt)",
    "rtf": "Documento RTF (.rtf)",
    
    # Planos e Ingeniería
    "dwg": "Plano CAD (.dwg)",
    "dxf": "Plano CAD de intercambio (.dxf)",
    "dgn": "Plano MicroStation (.dgn)",
    
    # Georreferenciación y Cartografía SIG / GIS
    "kmz": "Mapa geográfico comprimido (.kmz)",
    "kml": "Archivo geográfico KML (.kml)",
    "shp": "Capa cartográfica Shapefile (.shp)",
    "shx": "Índice cartográfico Shapefile (.shx)",
    "dbf": "Tabla de atributos cartográficos (.dbf)",
    "prj": "Definición de proyección geográfica (.prj)",
    "cpg": "Codificación de caracteres SIG (.cpg)",
    "sbn": "Índice espacial cartográfico (.sbn)",
    "sbx": "Índice espacial cartográfico (.sbx)",
    "qmd": "Metadatos cartográficos (.qmd)",
    
    # Imágenes y Multimedia
    "jpg": "Fotografía / Imagen JPG (.jpg)",
    "jpeg": "Fotografía / Imagen JPEG (.jpeg)",
    "png": "Imagen PNG (.png)",
    "tif": "Imagen de alta resolución TIFF (.tif)",
    "tiff": "Imagen de alta resolución TIFF (.tiff)",
    "bmp": "Imagen BMP (.bmp)",
    "mp4": "Video (.mp4)",
    
    # Mensajería y Correo
    "msg": "Mensaje de correo Outlook (.msg)",
    "eml": "Mensaje de correo electrónico (.eml)",
    
    # Comprimidos
    "zip": "Paquete comprimido ZIP (.zip)",
    "rar": "Paquete comprimido RAR (.rar)",
    "7z": "Paquete comprimido 7-Zip (.7z)"
}

def obtener_tipo_amigable(extension, es_carpeta=False):
    if es_carpeta:
        return "Carpeta"
    ext_clean = extension.lower().lstrip('.')
    if ext_clean in MAPA_TIPOS:
        return MAPA_TIPOS[ext_clean]
    if ext_clean:
        return f"Archivo {ext_clean.upper()} (.{ext_clean})"
    return "Archivo sin extensión"

def formato_tamano(bytes_val):
    if bytes_val is None or bytes_val == "" or bytes_val == 0:
        return "0 B"
    try:
        n = float(bytes_val)
    except (ValueError, TypeError):
        return str(bytes_val)
    
    if n < 1024:
        return f"{int(n)} B"
    elif n < 1024 ** 2:
        return f"{n / 1024:.1f} KB"
    elif n < 1024 ** 3:
        return f"{n / (1024 ** 2):.2f} MB"
    else:
        return f"{n / (1024 ** 3):.2f} GB"

# ==============================================================================
# ESTILOS CORPORATIVOS VERDE ELEGANTE (SEGOE UI)
# ==============================================================================
FONT_FAMILY = "Segoe UI"

HEADER_FILL = PatternFill(start_color="1E4D2B", end_color="1E4D2B", fill_type="solid") # Verde oscuro corporativo
HEADER_FONT = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")

FOLDER_FILL = PatternFill(start_color="F0F7F4", end_color="F0F7F4", fill_type="solid") # Verde menta muy suave
FOLDER_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="0A3D1E") # Verde bosque oscuro

NESTED_FOLDER_FILL = PatternFill(start_color="EAF2EC", end_color="EAF2EC", fill_type="solid") # Verde suave para anidados
NESTED_FOLDER_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="1B5E20")

FILE_FONT = Font(name=FONT_FAMILY, size=10, bold=False, color="1E293B")
FILE_NESTED_FONT = Font(name=FONT_FAMILY, size=10, italic=True, color="2E4057")

TOTAL_FILL = PatternFill(start_color="E2F0E7", end_color="E2F0E7", fill_type="solid")
TOTAL_FONT = Font(name=FONT_FAMILY, size=11, bold=True, color="0A3D1E")

BORDER_SUBTLE = Border(
    bottom=Side(style='thin', color="DCE7E1"),
    right=Side(style='thin', color="DCE7E1")
)
BORDER_HEADER = Border(
    bottom=Side(style='medium', color="1E4D2B"),
    right=Side(style='thin', color="1E4D2B")
)

ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
