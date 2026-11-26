import os
import sys
import re
import time
import shutil
import zipfile
import subprocess
from datetime import datetime
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Asegurar import de módulos locales
CURRENT_DIR = Path(__file__).resolve().parent
if str(CURRENT_DIR) not in sys.path:
    sys.path.insert(0, str(CURRENT_DIR))

from config import (
    BASE_DIR, DOCS_DIR, RESULTADO_DIR, TEMP_INSPECT_DIR,
    RAR_MAIN_ARCHIVE, UNRAR_EXE, TARGET_WORKBOOK, LONG_PATH_LIMIT,
    MAPA_TIPOS, obtener_tipo_amigable, formato_tamano,
    FONT_FAMILY, HEADER_FILL, HEADER_FONT, FOLDER_FILL, FOLDER_FONT,
    NESTED_FOLDER_FILL, NESTED_FOLDER_FONT, FILE_FONT, FILE_NESTED_FONT,
    TOTAL_FILL, TOTAL_FONT, BORDER_SUBTLE, BORDER_HEADER,
    ALIGN_LEFT, ALIGN_CENTER, ALIGN_RIGHT
)

try:
    import py7zr
except ImportError:
    py7zr = None

# Aumentar límite de recursión para árboles profundos
sys.setrecursionlimit(30000)

# Limpiador de caracteres ilegales en celdas de Excel
ILLEGAL_CHARACTERS_RE = re.compile(r'[\000-\010]|[\013-\014]|[\016-\037]')

def sanitize_text(text):
    if text is None:
        return ""
    return ILLEGAL_CHARACTERS_RE.sub('', str(text)).strip()

def get_prefix(is_last_stack):
    if not is_last_stack:
        return ""
    prefix = ""
    for is_last in is_last_stack[:-1]:
        prefix += "    " if is_last else "│   "
    prefix += "└── " if is_last_stack[-1] else "├── "
    return prefix

def parse_rar_vta_stream(rar_path, unrar_exe):
    """
    Ejecuta UnRAR con switch vta -v y extrae secuencialmente la lista completa
    de archivos y carpetas del archivo RAR multivolumen sin descomprimir a disco.
    """
    print(f"[{time.strftime('%H:%M:%S')}] Iniciando lectura de metadatos desde RAR multivolumen con UnRAR.exe...")
    cmd = [unrar_exe, "vta", "-v", str(rar_path)]
    
    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.DEVNULL
    )

    items = []
    curr_item = {}

    for line_bytes in proc.stdout:
        try:
            line = line_bytes.decode('cp850', errors='ignore').strip()
        except Exception:
            continue

        if not line:
            if curr_item and "nombre" in curr_item:
                items.append(curr_item)
                curr_item = {}
            continue

        if line.startswith("Nombre:"):
            if curr_item and "nombre" in curr_item:
                items.append(curr_item)
                curr_item = {}
            curr_item["nombre_raw"] = line[7:].strip()
            # Normalizar separadores a contrabarra estándar de Windows
            curr_item["ruta_completa"] = curr_item["nombre_raw"].replace('/', '\\').rstrip('\\')
            parts = curr_item["ruta_completa"].split('\\')
            curr_item["nombre"] = parts[-1] if parts else ""
            curr_item["carpeta_padre"] = '\\'.join(parts[:-1]) if len(parts) > 1 else ""
            curr_item["es_carpeta"] = False
            curr_item["tamano"] = 0
            curr_item["fecha"] = ""
            curr_item["es_anidado"] = False
            curr_item["origen"] = "Archivo normal"
            curr_item["contenedor_original"] = ""

        elif line.startswith("Tipo:"):
            tipo_val = line[5:].strip().lower()
            if "directorio" in tipo_val or "carpeta" in tipo_val:
                curr_item["es_carpeta"] = True
                curr_item["origen"] = "Carpeta normal"

        elif line.startswith("Tamaño:") and not line.startswith("Tamaño comprimido"):
            try:
                curr_item["tamano"] = int(line[7:].strip())
            except ValueError:
                curr_item["tamano"] = 0

        elif line.startswith("Modi.:"):
            raw_fecha = line[6:].strip()
            # Ejemplo: 2026-10-28 14:47:14,000000000
            curr_item["fecha"] = raw_fecha[:19]

    proc.wait()

    if curr_item and "nombre" in curr_item:
        items.append(curr_item)

    print(f"[{time.strftime('%H:%M:%S')}] Leídos {len(items):,} elementos directos desde el archivo RAR multivolumen.")
    return items

def inspeccionar_comprimidos_anidados(items_directos, rar_path, unrar_exe, temp_dir):
    """
    Identifica archivos .zip, .rar y .7z directos, extrae temporalmente cada uno de forma individual
    y lee sus archivos internos como si fueran carpetas descomprimidas, borrando el temporal de inmediato.
    """
    os.makedirs(temp_dir, exist_ok=True)
    comprimidos_a_procesar = []

    for item in items_directos:
        if item["es_carpeta"]:
            continue
        ext = item["nombre"].split('.')[-1].lower() if '.' in item["nombre"] else ''
        if ext in ['zip', 'rar', '7z']:
            comprimidos_a_procesar.append(item)

    total_comprimidos = len(comprimidos_a_procesar)
    print(f"[{time.strftime('%H:%M:%S')}] Se detectaron {total_comprimidos} archivos comprimidos anidados para explorar.")

    elementos_anidados = []
    
    for idx, comp in enumerate(comprimidos_a_procesar, 1):
        nombre_comp = comp["nombre"]
        ruta_comp = comp["ruta_completa"]
        ext_comp = nombre_comp.split('.')[-1].lower()
        stem_comp = Path(nombre_comp).stem

        # Directorio virtual donde 'vivirán' los archivos descomprimidos
        carpeta_padre_comp = comp["carpeta_padre"]
        carpeta_descomprimida_rel = f"{carpeta_padre_comp}\\{stem_comp}" if carpeta_padre_comp else stem_comp

        if idx % 20 == 0 or idx == 1 or idx == total_comprimidos:
            print(f"[{time.strftime('%H:%M:%S')}] Procesando anidado {idx}/{total_comprimidos}: {nombre_comp}")

        # Extraer individualmente a la carpeta temporal
        cmd_extract = [
            unrar_exe, "e", "-y", "-idq",
            str(rar_path),
            comp["nombre_raw"],
            str(temp_dir) + "\\"
        ]
        
        try:
            subprocess.run(cmd_extract, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except Exception as e:
            print(f"  [AVISO] No se pudo extraer anidado: {nombre_comp} ({e})")
            continue

        archivo_temporal = temp_dir / nombre_comp
        if not archivo_temporal.exists():
            # Buscar por si UnRAR lo extrajo con nombre normalizado
            candidatos = list(temp_dir.glob("*"))
            if candidatos:
                archivo_temporal = candidatos[0]
            else:
                continue

        # Registrar la carpeta desempaquetada virtual
        elementos_anidados.append({
            "nombre": stem_comp,
            "ruta_completa": carpeta_descomprimida_rel,
            "carpeta_padre": carpeta_padre_comp,
            "es_carpeta": True,
            "tamano": 0,
            "fecha": comp.get("fecha", ""),
            "es_anidado": True,
            "origen": "Carpeta desempaquetada",
            "contenedor_original": nombre_comp
        })

        # Inspeccionar según la extensión del anidado
        try:
            if ext_comp == 'zip':
                with zipfile.ZipFile(archivo_temporal, 'r') as zf:
                    for zi in zf.infolist():
                        if not zi.filename or zi.filename.startswith('__MACOSX'):
                            continue
                        nom_int_clean = zi.filename.replace('/', '\\').strip('\\')
                        parts = nom_int_clean.split('\\')
                        if not parts or not parts[0]:
                            continue
                        
                        nom_elem = parts[-1]
                        padre_int = '\\'.join(parts[:-1])
                        
                        ruta_elem_rel = f"{carpeta_descomprimida_rel}\\{nom_int_clean}"
                        carpeta_elem_padre = f"{carpeta_descomprimida_rel}\\{padre_int}" if padre_int else carpeta_descomprimida_rel
                        
                        dt = datetime(*zi.date_time) if zi.date_time else None
                        fecha_str = dt.strftime("%Y-%m-%d %H:%M:%S") if dt else comp.get("fecha", "")

                        elementos_anidados.append({
                            "nombre": nom_elem,
                            "ruta_completa": ruta_elem_rel,
                            "carpeta_padre": carpeta_elem_padre,
                            "es_carpeta": zi.is_dir(),
                            "tamano": zi.file_size if not zi.is_dir() else 0,
                            "fecha": fecha_str,
                            "es_anidado": True,
                            "origen": "Carpeta desempaquetada" if zi.is_dir() else "Descomprimido de paquete",
                            "contenedor_original": nombre_comp
                        })

            elif ext_comp == '7z' and py7zr:
                with py7zr.SevenZipFile(archivo_temporal, mode='r') as archive:
                    for entry in archive.list():
                        if not entry.filename:
                            continue
                        nom_int_clean = entry.filename.replace('/', '\\').strip('\\')
                        parts = nom_int_clean.split('\\')
                        if not parts or not parts[0]:
                            continue
                        
                        nom_elem = parts[-1]
                        padre_int = '\\'.join(parts[:-1])
                        
                        ruta_elem_rel = f"{carpeta_descomprimida_rel}\\{nom_int_clean}"
                        carpeta_elem_padre = f"{carpeta_descomprimida_rel}\\{padre_int}" if padre_int else carpeta_descomprimida_rel
                        
                        dt = entry.creationtime or entry.modifiedtime
                        fecha_str = dt.strftime("%Y-%m-%d %H:%M:%S") if dt else comp.get("fecha", "")

                        elementos_anidados.append({
                            "nombre": nom_elem,
                            "ruta_completa": ruta_elem_rel,
                            "carpeta_padre": carpeta_elem_padre,
                            "es_carpeta": entry.is_directory,
                            "tamano": entry.uncompressed if not entry.is_directory else 0,
                            "fecha": fecha_str,
                            "es_anidado": True,
                            "origen": "Carpeta desempaquetada" if entry.is_directory else "Descomprimido de paquete",
                            "contenedor_original": nombre_comp
                        })

            elif ext_comp == 'rar':
                cmd_rar_inner = [unrar_exe, "vta", str(archivo_temporal)]
                proc_inner = subprocess.Popen(cmd_rar_inner, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)
                curr_inner = {}
                for lbytes in proc_inner.stdout:
                    try:
                        iline = lbytes.decode('cp850', errors='ignore').strip()
                    except Exception:
                        continue
                    if not iline:
                        if curr_inner and "nombre" in curr_inner:
                            elementos_anidados.append(curr_inner)
                            curr_inner = {}
                        continue
                    if iline.startswith("Nombre:"):
                        if curr_inner and "nombre" in curr_inner:
                            elementos_anidados.append(curr_inner)
                            curr_inner = {}
                        raw_nom_inner = iline[7:].strip().replace('/', '\\').strip('\\')
                        parts = raw_nom_inner.split('\\')
                        nom_elem = parts[-1] if parts else ""
                        padre_int = '\\'.join(parts[:-1]) if len(parts) > 1 else ""
                        
                        curr_inner = {
                            "nombre": nom_elem,
                            "ruta_completa": f"{carpeta_descomprimida_rel}\\{raw_nom_inner}",
                            "carpeta_padre": f"{carpeta_descomprimida_rel}\\{padre_int}" if padre_int else carpeta_descomprimida_rel,
                            "es_carpeta": False,
                            "tamano": 0,
                            "fecha": comp.get("fecha", ""),
                            "es_anidado": True,
                            "origen": "Descomprimido de paquete",
                            "contenedor_original": nombre_comp
                        }
                    elif iline.startswith("Tipo:"):
                        if "directorio" in iline.lower() or "carpeta" in iline.lower():
                            curr_inner["es_carpeta"] = True
                            curr_inner["origen"] = "Carpeta desempaquetada"
                    elif iline.startswith("Tamaño:") and not iline.startswith("Tamaño comprimido"):
                        try:
                            curr_inner["tamano"] = int(iline[7:].strip())
                        except ValueError:
                            curr_inner["tamano"] = 0
                    elif iline.startswith("Modi.:"):
                        curr_inner["fecha"] = iline[6:].strip()[:19]
                proc_inner.wait()
                if curr_inner and "nombre" in curr_inner:
                    elementos_anidados.append(curr_inner)

        except Exception as err:
            print(f"  [AVISO] Error al leer archivo anidado {nombre_comp}: {err}")

        finally:
            # Borrado inmediato del archivo extraído para liberar disco
            try:
                if archivo_temporal.exists():
                    if archivo_temporal.is_dir():
                        shutil.rmtree(archivo_temporal, ignore_errors=True)
                    else:
                        archivo_temporal.unlink()
                # Limpiar cualquier residuo en la carpeta temporal
                for item_temp in temp_dir.glob("*"):
                    try:
                        if item_temp.is_dir():
                            shutil.rmtree(item_temp, ignore_errors=True)
                        else:
                            item_temp.unlink()
                    except Exception:
                        pass
            except Exception:
                pass

    try:
        shutil.rmtree(temp_dir, ignore_errors=True)
    except Exception:
        pass

    print(f"[{time.strftime('%H:%M:%S')}] Documentos internos extraídos de paquetes: {len(elementos_anidados):,}")
    return elementos_anidados

def consolidar_elementos(items_directos, items_anidados):
    """
    Unifica los elementos directos y los anidados, calcula tipos amigables
    y genera colecciones de duplicados y rutas largas.
    """
    print(f"[{time.strftime('%H:%M:%S')}] Consolidando catálogo unificado de documentos...")
    todos = items_directos + items_anidados

    registros_finales = []
    vistos = set()

    for it in todos:
        ruta = it["ruta_completa"]
        if ruta in vistos:
            continue
        vistos.add(ruta)

        nom = it["nombre"]
        es_carp = it["es_carpeta"]
        ext = nom.split('.')[-1].lower() if (not es_carp and '.' in nom) else ""
        tipo_amigable = obtener_tipo_amigable(ext, es_carp)

        reg = {
            "nombre": nom,
            "extension": ext.upper() if ext else ("Carpeta" if es_carp else ""),
            "tipo_amigable": tipo_amigable,
            "es_carpeta": es_carp,
            "tamano": it.get("tamano", 0),
            "tamano_legible": "" if es_carp else formato_tamano(it.get("tamano", 0)),
            "fecha": it.get("fecha", ""),
            "carpeta_padre": it.get("carpeta_padre", ""),
            "origen": it.get("origen", "Archivo normal"),
            "contenedor_original": it.get("contenedor_original", ""),
            "ruta_completa": ruta
        }
        registros_finales.append(reg)

    # Identificar duplicados exactos y posibles duplicados (sólo archivos)
    archivos_solo = [r for r in registros_finales if not r["es_carpeta"]]
    
    grupo_nombre_tamano = defaultdict(list)
    grupo_nombre = defaultdict(list)

    for arch in archivos_solo:
        clave_exacta = (arch["nombre"].lower(), arch["tamano"])
        grupo_nombre_tamano[clave_exacta].append(arch)
        grupo_nombre[arch["nombre"].lower()].append(arch)

    duplicados_exactos = []
    for (nom_l, sz), lista in grupo_nombre_tamano.items():
        if len(lista) > 1:
            for item in lista:
                duplicados_exactos.append({
                    **item,
                    "total_coincidencias": len(lista)
                })

    posibles_duplicados = []
    for nom_l, lista in grupo_nombre.items():
        # Si tiene más de 1 pero no todos tienen el mismo tamaño
        if len(lista) > 1:
            tamanos_distintos = set(x["tamano"] for x in lista)
            if len(tamanos_distintos) > 1:
                for item in lista:
                    posibles_duplicados.append({
                        **item,
                        "total_mismo_nombre": len(lista)
                    })

    # Rutas largas
    rutas_largas = [
        r for r in registros_finales
        if len(r["ruta_completa"]) > LONG_PATH_LIMIT
    ]

    print(f"[{time.strftime('%H:%M:%S')}] Total consolidado: {len(registros_finales):,} elementos "
          f"({len(archivos_solo):,} archivos, {len(registros_finales)-len(archivos_solo):,} carpetas).")
    print(f"[{time.strftime('%H:%M:%S')}] Duplicados exactos: {len(duplicados_exactos):,} | "
          f"Posibles duplicados: {len(posibles_duplicados):,} | Rutas largas (>200 car.): {len(rutas_largas):,}")

    return registros_finales, duplicados_exactos, posibles_duplicados, rutas_largas

def construir_hoja_arbol(ws, registros):
    """
    Construye la hoja 'Índice' en formato de árbol jerárquico visual con sangría
    y niveles de esquema colapsables de Excel (outlineLevel).
    """
    ws.views.sheetView[0].showGridLines = True

    # Encabezados
    headers = [
        "Estructura Jerárquica",
        "Tipo de Elemento",
        "Tipo de Documento",
        "Origen / Ubicación",
        "Tamaño",
        "Fecha de Modificación",
        "Archivo Contenedor Original",
        "Ruta Relativa"
    ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = ALIGN_CENTER if col_idx in [2, 4, 5, 6] else ALIGN_LEFT
        cell.border = BORDER_HEADER
    ws.row_dimensions[1].height = 28

    # Construir árbol jerárquico
    tree = defaultdict(lambda: {'subfolders': set(), 'files': []})
    info_carpetas = {}

    for item in registros:
        ruta = item["ruta_completa"]
        parts = tuple(ruta.split('\\'))
        
        # Asegurar ancestros
        for i in range(1, len(parts)):
            anc = parts[:i]
            parent_anc = parts[:i-1] if i > 1 else ()
            tree[parent_anc]['subfolders'].add(parts[i-1])

        if item["es_carpeta"]:
            tree[parts[:-1]]['subfolders'].add(parts[-1])
            info_carpetas[parts] = item
        else:
            tree[parts[:-1]]['files'].append(item)

    curr_row = 2

    def traverse(current_node, is_last_stack, depth):
        nonlocal curr_row

        node_info = tree.get(current_node, {'subfolders': set(), 'files': []})
        subfolders = sorted(list(node_info['subfolders']), key=lambda s: str(s).lower())
        files = sorted(node_info['files'], key=lambda f: str(f['nombre']).lower())

        total_items = len(subfolders) + len(files)
        item_idx = 0
        outline_lvl = min(depth, 7)

        # 1. Procesar carpetas
        for sub_name in subfolders:
            item_idx += 1
            is_last = (item_idx == total_items)
            next_stack = is_last_stack + [is_last]
            sub_node = current_node + (sub_name,)
            c_info = info_carpetas.get(sub_node, {
                "tipo_amigable": "Carpeta",
                "origen": "Carpeta normal",
                "fecha": "",
                "contenedor_original": "",
                "ruta_completa": '\\'.join(sub_node)
            })

            branch = get_prefix(next_stack)
            display_text = f"{branch}📁 {sub_name}"

            is_nested_folder = "desempaquetada" in c_info.get("origen", "").lower()
            f_font = NESTED_FOLDER_FONT if is_nested_folder else FOLDER_FONT
            f_fill = NESTED_FOLDER_FILL if is_nested_folder else FOLDER_FILL

            # A: Jerarquía
            c1 = ws.cell(row=curr_row, column=1, value=display_text)
            c1.font = f_font; c1.fill = f_fill; c1.alignment = ALIGN_LEFT; c1.border = BORDER_SUBTLE
            
            # B: Tipo Elemento
            c2 = ws.cell(row=curr_row, column=2, value="Carpeta")
            c2.font = f_font; c2.fill = f_fill; c2.alignment = ALIGN_CENTER; c2.border = BORDER_SUBTLE

            # C: Tipo Documento
            c3 = ws.cell(row=curr_row, column=3, value=c_info.get("tipo_amigable", "Carpeta"))
            c3.font = f_font; c3.fill = f_fill; c3.alignment = ALIGN_LEFT; c3.border = BORDER_SUBTLE

            # D: Origen
            c4 = ws.cell(row=curr_row, column=4, value=c_info.get("origen", "Carpeta normal"))
            c4.font = f_font; c4.fill = f_fill; c4.alignment = ALIGN_CENTER; c4.border = BORDER_SUBTLE

            # E: Tamaño (vacío para carpeta)
            c5 = ws.cell(row=curr_row, column=5, value="")
            c5.fill = f_fill; c5.border = BORDER_SUBTLE

            # F: Fecha
            c6 = ws.cell(row=curr_row, column=6, value=c_info.get("fecha", ""))
            c6.font = f_font; c6.fill = f_fill; c6.alignment = ALIGN_CENTER; c6.border = BORDER_SUBTLE

            # G: Contenedor Original
            c7 = ws.cell(row=curr_row, column=7, value=c_info.get("contenedor_original", ""))
            c7.font = f_font; c7.fill = f_fill; c7.alignment = ALIGN_LEFT; c7.border = BORDER_SUBTLE

            # H: Ruta Relativa
            c8 = ws.cell(row=curr_row, column=8, value=c_info.get("ruta_completa", '\\'.join(sub_node)))
            c8.font = f_font; c8.fill = f_fill; c8.alignment = ALIGN_LEFT; c8.border = BORDER_SUBTLE

            ws.row_dimensions[curr_row].outlineLevel = outline_lvl
            ws.row_dimensions[curr_row].height = 20
            curr_row += 1

            traverse(sub_node, next_stack, depth + 1)

        # 2. Procesar archivos
        for f in files:
            item_idx += 1
            is_last = (item_idx == total_items)
            next_stack = is_last_stack + [is_last]

            branch = get_prefix(next_stack)
            file_name = f["nombre"]
            display_text = f"{branch}📄 {file_name}"

            is_nested_file = f.get("es_anidado", False)
            f_font = FILE_NESTED_FONT if is_nested_file else FILE_FONT

            # A: Jerarquía
            c1 = ws.cell(row=curr_row, column=1, value=display_text)
            c1.font = f_font; c1.alignment = ALIGN_LEFT; c1.border = BORDER_SUBTLE

            # B: Tipo Elemento
            c2 = ws.cell(row=curr_row, column=2, value="Archivo")
            c2.font = f_font; c2.alignment = ALIGN_CENTER; c2.border = BORDER_SUBTLE

            # C: Tipo Documento
            c3 = ws.cell(row=curr_row, column=3, value=f["tipo_amigable"])
            c3.font = f_font; c3.alignment = ALIGN_LEFT; c3.border = BORDER_SUBTLE

            # D: Origen
            c4 = ws.cell(row=curr_row, column=4, value=f["origen"])
            c4.font = f_font; c4.alignment = ALIGN_CENTER; c4.border = BORDER_SUBTLE

            # E: Tamaño Legible
            c5 = ws.cell(row=curr_row, column=5, value=f["tamano_legible"])
            c5.font = f_font; c5.alignment = ALIGN_RIGHT; c5.border = BORDER_SUBTLE

            # F: Fecha
            c6 = ws.cell(row=curr_row, column=6, value=f["fecha"])
            c6.font = f_font; c6.alignment = ALIGN_CENTER; c6.border = BORDER_SUBTLE

            # G: Contenedor Original
            c7 = ws.cell(row=curr_row, column=7, value=f["contenedor_original"])
            c7.font = f_font; c7.alignment = ALIGN_LEFT; c7.border = BORDER_SUBTLE

            # H: Ruta Relativa
            c8 = ws.cell(row=curr_row, column=8, value=f["ruta_completa"])
            c8.font = f_font; c8.alignment = ALIGN_LEFT; c8.border = BORDER_SUBTLE

            ws.row_dimensions[curr_row].outlineLevel = outline_lvl
            ws.row_dimensions[curr_row].height = 19
            curr_row += 1

    traverse((), [], 0)

    # Anchos de columna
    col_widths = {1: 65, 2: 16, 3: 32, 4: 25, 5: 14, 6: 22, 7: 30, 8: 85}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"

def construir_hoja_lista_archivos(ws, registros):
    """
    Construye la hoja 'Lista de Archivos' con todos los documentos en tabla plana,
    filtros automáticos y orden alfabético por ruta.
    """
    ws.views.sheetView[0].showGridLines = True
    archivos = [r for r in registros if not r["es_carpeta"]]
    archivos.sort(key=lambda x: x["ruta_completa"].lower())

    headers = [
        "Nombre del Archivo",
        "Extensión",
        "Tipo de Documento",
        "Tamaño (Bytes)",
        "Tamaño Legible",
        "Fecha de Modificación",
        "Carpeta / Ubicación Relativa",
        "Origen / Ubicación",
        "Archivo Contenedor Original",
        "Ruta Relativa Completa"
    ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = ALIGN_CENTER if col_idx in [2, 4, 5, 6, 8] else ALIGN_LEFT
        cell.border = BORDER_HEADER
    ws.row_dimensions[1].height = 28

    curr_row = 2
    for f in archivos:
        is_nested = f.get("es_anidado", False)
        f_font = FILE_NESTED_FONT if is_nested else FILE_FONT

        c1 = ws.cell(row=curr_row, column=1, value=f["nombre"])
        c1.font = f_font; c1.alignment = ALIGN_LEFT; c1.border = BORDER_SUBTLE

        c2 = ws.cell(row=curr_row, column=2, value=f["extension"])
        c2.font = f_font; c2.alignment = ALIGN_CENTER; c2.border = BORDER_SUBTLE

        c3 = ws.cell(row=curr_row, column=3, value=f["tipo_amigable"])
        c3.font = f_font; c3.alignment = ALIGN_LEFT; c3.border = BORDER_SUBTLE

        c4 = ws.cell(row=curr_row, column=4, value=f["tamano"])
        c4.font = f_font; c4.alignment = ALIGN_RIGHT; c4.border = BORDER_SUBTLE
        c4.number_format = "#,##0"

        c5 = ws.cell(row=curr_row, column=5, value=f["tamano_legible"])
        c5.font = f_font; c5.alignment = ALIGN_RIGHT; c5.border = BORDER_SUBTLE

        c6 = ws.cell(row=curr_row, column=6, value=f["fecha"])
        c6.font = f_font; c6.alignment = ALIGN_CENTER; c6.border = BORDER_SUBTLE

        c7 = ws.cell(row=curr_row, column=7, value=f["carpeta_padre"])
        c7.font = f_font; c7.alignment = ALIGN_LEFT; c7.border = BORDER_SUBTLE

        c8 = ws.cell(row=curr_row, column=8, value=f["origen"])
        c8.font = f_font; c8.alignment = ALIGN_CENTER; c8.border = BORDER_SUBTLE

        c9 = ws.cell(row=curr_row, column=9, value=f["contenedor_original"])
        c9.font = f_font; c9.alignment = ALIGN_LEFT; c9.border = BORDER_SUBTLE

        c10 = ws.cell(row=curr_row, column=10, value=f["ruta_completa"])
        c10.font = f_font; c10.alignment = ALIGN_LEFT; c10.border = BORDER_SUBTLE

        ws.row_dimensions[curr_row].height = 19
        curr_row += 1

    ws.auto_filter.ref = f"A1:J{curr_row-1}"
    col_widths = {1: 45, 2: 12, 3: 32, 4: 16, 5: 14, 6: 22, 7: 60, 8: 25, 9: 30, 10: 85}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"

def construir_hoja_duplicados(ws, duplicados):
    """
    Construye la hoja 'Duplicados' con coincidencias exactas (mismo nombre y mismo tamaño).
    """
    ws.views.sheetView[0].showGridLines = True
    duplicados.sort(key=lambda x: (x["nombre"].lower(), x["tamano"]))

    headers = [
        "Nombre del Archivo",
        "Tipo de Documento",
        "Tamaño (Bytes)",
        "Tamaño Legible",
        "Fecha de Modificación",
        "Ruta Relativa Completa",
        "Archivo Contenedor Original",
        "Total Coincidencias Exactas"
    ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = ALIGN_CENTER if col_idx in [3, 4, 5, 8] else ALIGN_LEFT
        cell.border = BORDER_HEADER
    ws.row_dimensions[1].height = 28

    curr_row = 2
    for d in duplicados:
        c1 = ws.cell(row=curr_row, column=1, value=d["nombre"])
        c1.font = FILE_FONT; c1.alignment = ALIGN_LEFT; c1.border = BORDER_SUBTLE

        c2 = ws.cell(row=curr_row, column=2, value=d["tipo_amigable"])
        c2.font = FILE_FONT; c2.alignment = ALIGN_LEFT; c2.border = BORDER_SUBTLE

        c3 = ws.cell(row=curr_row, column=3, value=d["tamano"])
        c3.font = FILE_FONT; c3.alignment = ALIGN_RIGHT; c3.border = BORDER_SUBTLE
        c3.number_format = "#,##0"

        c4 = ws.cell(row=curr_row, column=4, value=d["tamano_legible"])
        c4.font = FILE_FONT; c4.alignment = ALIGN_RIGHT; c4.border = BORDER_SUBTLE

        c5 = ws.cell(row=curr_row, column=5, value=d["fecha"])
        c5.font = FILE_FONT; c5.alignment = ALIGN_CENTER; c5.border = BORDER_SUBTLE

        c6 = ws.cell(row=curr_row, column=6, value=d["ruta_completa"])
        c6.font = FILE_FONT; c6.alignment = ALIGN_LEFT; c6.border = BORDER_SUBTLE

        c7 = ws.cell(row=curr_row, column=7, value=d["contenedor_original"])
        c7.font = FILE_FONT; c7.alignment = ALIGN_LEFT; c7.border = BORDER_SUBTLE

        c8 = ws.cell(row=curr_row, column=8, value=d.get("total_coincidencias", 2))
        c8.font = TOTAL_FONT; c8.alignment = ALIGN_CENTER; c8.border = BORDER_SUBTLE

        ws.row_dimensions[curr_row].height = 19
        curr_row += 1

    if curr_row > 2:
        ws.auto_filter.ref = f"A1:H{curr_row-1}"
    col_widths = {1: 45, 2: 30, 3: 16, 4: 14, 5: 22, 6: 80, 7: 30, 8: 25}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"

def construir_hoja_posibles_duplicados(ws, posibles):
    """
    Construye la hoja 'Posibles Duplicados' con archivos que comparten nombre pero difieren en tamaño/fecha.
    """
    ws.views.sheetView[0].showGridLines = True
    posibles.sort(key=lambda x: (x["nombre"].lower(), x["ruta_completa"].lower()))

    headers = [
        "Nombre del Archivo",
        "Tipo de Documento",
        "Tamaño Legible",
        "Tamaño (Bytes)",
        "Fecha de Modificación",
        "Ruta Relativa Completa",
        "Archivo Contenedor Original",
        "Total con Mismo Nombre"
    ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = ALIGN_CENTER if col_idx in [3, 4, 5, 8] else ALIGN_LEFT
        cell.border = BORDER_HEADER
    ws.row_dimensions[1].height = 28

    curr_row = 2
    for p in posibles:
        c1 = ws.cell(row=curr_row, column=1, value=p["nombre"])
        c1.font = FILE_FONT; c1.alignment = ALIGN_LEFT; c1.border = BORDER_SUBTLE

        c2 = ws.cell(row=curr_row, column=2, value=p["tipo_amigable"])
        c2.font = FILE_FONT; c2.alignment = ALIGN_LEFT; c2.border = BORDER_SUBTLE

        c3 = ws.cell(row=curr_row, column=3, value=p["tamano_legible"])
        c3.font = FILE_FONT; c3.alignment = ALIGN_RIGHT; c3.border = BORDER_SUBTLE

        c4 = ws.cell(row=curr_row, column=4, value=p["tamano"])
        c4.font = FILE_FONT; c4.alignment = ALIGN_RIGHT; c4.border = BORDER_SUBTLE
        c4.number_format = "#,##0"

        c5 = ws.cell(row=curr_row, column=5, value=p["fecha"])
        c5.font = FILE_FONT; c5.alignment = ALIGN_CENTER; c5.border = BORDER_SUBTLE

        c6 = ws.cell(row=curr_row, column=6, value=p["ruta_completa"])
        c6.font = FILE_FONT; c6.alignment = ALIGN_LEFT; c6.border = BORDER_SUBTLE

        c7 = ws.cell(row=curr_row, column=7, value=p["contenedor_original"])
        c7.font = FILE_FONT; c7.alignment = ALIGN_LEFT; c7.border = BORDER_SUBTLE

        c8 = ws.cell(row=curr_row, column=8, value=p.get("total_mismo_nombre", 2))
        c8.font = TOTAL_FONT; c8.alignment = ALIGN_CENTER; c8.border = BORDER_SUBTLE

        ws.row_dimensions[curr_row].height = 19
        curr_row += 1

    if curr_row > 2:
        ws.auto_filter.ref = f"A1:H{curr_row-1}"
    col_widths = {1: 45, 2: 30, 3: 14, 4: 16, 5: 22, 6: 80, 7: 30, 8: 25}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"

def construir_hoja_rutas_largas(ws, rutas_largas):
    """
    Construye la hoja 'Rutas Largas' con advertencia de rutas que superan el límite de caracteres.
    """
    ws.views.sheetView[0].showGridLines = True
    rutas_largas.sort(key=lambda x: len(x["ruta_completa"]), reverse=True)

    headers = [
        "Nombre",
        "Tipo de Elemento",
        "Tipo de Documento",
        "Longitud de Ruta (Caracteres)",
        "Ruta Relativa Completa",
        "Origen / Ubicación"
    ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = ALIGN_CENTER if col_idx in [2, 4, 6] else ALIGN_LEFT
        cell.border = BORDER_HEADER
    ws.row_dimensions[1].height = 28

    curr_row = 2
    for r in rutas_largas:
        c1 = ws.cell(row=curr_row, column=1, value=r["nombre"])
        c1.font = FILE_FONT; c1.alignment = ALIGN_LEFT; c1.border = BORDER_SUBTLE

        c2 = ws.cell(row=curr_row, column=2, value="Carpeta" if r["es_carpeta"] else "Archivo")
        c2.font = FILE_FONT; c2.alignment = ALIGN_CENTER; c2.border = BORDER_SUBTLE

        c3 = ws.cell(row=curr_row, column=3, value=r["tipo_amigable"])
        c3.font = FILE_FONT; c3.alignment = ALIGN_LEFT; c3.border = BORDER_SUBTLE

        c4 = ws.cell(row=curr_row, column=4, value=len(r["ruta_completa"]))
        c4.font = TOTAL_FONT; c4.alignment = ALIGN_RIGHT; c4.border = BORDER_SUBTLE

        c5 = ws.cell(row=curr_row, column=5, value=r["ruta_completa"])
        c5.font = FILE_FONT; c5.alignment = ALIGN_LEFT; c5.border = BORDER_SUBTLE

        c6 = ws.cell(row=curr_row, column=6, value=r["origen"])
        c6.font = FILE_FONT; c6.alignment = ALIGN_CENTER; c6.border = BORDER_SUBTLE

        ws.row_dimensions[curr_row].height = 19
        curr_row += 1

    if curr_row > 2:
        ws.auto_filter.ref = f"A1:F{curr_row-1}"
    col_widths = {1: 45, 2: 16, 3: 30, 4: 28, 5: 90, 6: 25}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"

def parse_arguments():
    import argparse
    parser = argparse.ArgumentParser(
        description="Generador de Índice Jerárquico y Catálogo de Documentos desde archivos comprimidos RAR."
    )
    parser.add_argument(
        "-a", "--archive",
        type=str,
        default=str(RAR_MAIN_ARCHIVE) if RAR_MAIN_ARCHIVE else None,
        help="Ruta al archivo RAR principal (o primer volumen .part01.rar)."
    )
    parser.add_argument(
        "-o", "--output",
        type=str,
        default=None,
        help="Ruta al archivo Excel de salida (.xlsx)."
    )
    parser.add_argument(
        "-u", "--unrar",
        type=str,
        default=str(UNRAR_EXE),
        help="Ruta al ejecutable UnRAR.exe."
    )
    parser.add_argument(
        "--max-path",
        type=int,
        default=LONG_PATH_LIMIT,
        help="Límite de caracteres para clasificación de ruta larga (defecto: 200)."
    )
    return parser.parse_args()


def main():
    args = parse_arguments()
    inicio_tiempo = time.time()

    rar_path = Path(args.archive) if args.archive else RAR_MAIN_ARCHIVE
    unrar_exe = args.unrar or UNRAR_EXE
    long_limit = args.max_path or LONG_PATH_LIMIT

    print("=" * 80)
    print("GENERADOR DEL ÍNDICE DE DOCUMENTOS")
    if rar_path:
        print(f"Archivo de origen: {rar_path.name}")
    print(f"Inicio: {time.strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 80)

    # 1. Validar que exista el ejecutable UnRAR y el archivo principal
    if not unrar_exe or not Path(unrar_exe).exists():
        print(f"[ERROR CRÍTICO] No se encontró el ejecutable UnRAR en: {unrar_exe}")
        print("Por favor especifique la ruta con --unrar o configure UNRAR_EXE en config.py.")
        sys.exit(1)

    if not rar_path or not Path(rar_path).exists():
        print(f"[ERROR CRÍTICO] No se encontró el archivo RAR en: {rar_path}")
        print("Coloque los archivos en la carpeta 'docs/' o indique la ruta con -a/--archive.")
        sys.exit(1)

    rar_path = Path(rar_path)
    RESULTADO_DIR.mkdir(parents=True, exist_ok=True)

    if args.output:
        target_workbook = Path(args.output)
    else:
        # Generar nombre limpio basado en el archivo analizado
        stem = rar_path.stem
        if ".part" in stem.lower():
            stem = re.sub(r'\.part\d+$', '', stem, flags=re.IGNORECASE)
        stem_clean = re.sub(r'[^\w\-_\.]', '_', stem).strip('_')
        target_workbook = RESULTADO_DIR / f"Indice_{stem_clean}.xlsx" if stem_clean else TARGET_WORKBOOK

    # 2. Leer metadatos del RAR multivolumen
    items_directos = parse_rar_vta_stream(rar_path, unrar_exe)

    # 3. Inspeccionar archivos comprimidos anidados (.zip, .7z, .rar) de forma aislada
    items_anidados = inspeccionar_comprimidos_anidados(
        items_directos, rar_path, unrar_exe, TEMP_INSPECT_DIR
    )

    # 4. Consolidar catálogo completo
    registros, duplicados, posibles, rutas_largas = consolidar_elementos(items_directos, items_anidados)

    # 5. Generar libro de Excel corporativo
    print(f"[{time.strftime('%H:%M:%S')}] Construyendo libro de Excel: {target_workbook}...")
    wb = openpyxl.Workbook()

    # Hoja 1: Índice (Árbol jerárquico)
    ws_indice = wb.active
    ws_indice.title = "Índice"
    construir_hoja_arbol(ws_indice, registros)

    # Hoja 2: Lista de Archivos (Tabla plana)
    ws_lista = wb.create_sheet(title="Lista de Archivos")
    construir_hoja_lista_archivos(ws_lista, registros)

    # Hoja 3: Duplicados
    ws_dups = wb.create_sheet(title="Duplicados")
    construir_hoja_duplicados(ws_dups, duplicados)

    # Hoja 4: Posibles Duplicados
    ws_posibles = wb.create_sheet(title="Posibles Duplicados")
    construir_hoja_posibles_duplicados(ws_posibles, posibles)

    # Hoja 5: Rutas Largas
    ws_largas = wb.create_sheet(title="Rutas Largas")
    construir_hoja_rutas_largas(ws_largas, rutas_largas)

    # Guardar libro
    print(f"[{time.strftime('%H:%M:%S')}] Guardando libro de Excel en disco...")
    wb.save(target_workbook)
    wb.close()

    duracion = time.time() - inicio_tiempo
    print("=" * 80)
    print(f"PROCESO FINALIZADO CON ÉXITO EN {duracion:.1f} SEGUNDOS ({duracion/60:.1f} minutos)")
    print(f"Archivo generado: {target_workbook}")
    print(f"Total elementos en el Índice: {len(registros):,}")
    print(f"Hojas creadas:")
    print(f" 1. Índice (Árbol con tipos amigables y niveles plegables)")
    print(f" 2. Lista de Archivos ({len([r for r in registros if not r['es_carpeta']]):,} documentos)")
    print(f" 3. Duplicados ({len(duplicados):,} filas)")
    print(f" 4. Posibles Duplicados ({len(posibles):,} filas)")
    print(f" 5. Rutas Largas ({len(rutas_largas):,} elementos)")
    print("=" * 80)

if __name__ == '__main__':
    main()
