import sys
import argparse
from pathlib import Path
import openpyxl

CURRENT_DIR = Path(__file__).resolve().parent
if str(CURRENT_DIR) not in sys.path:
    sys.path.insert(0, str(CURRENT_DIR))

from config import TARGET_WORKBOOK, RESULTADO_DIR

def buscar_ultimo_excel():
    if TARGET_WORKBOOK.exists():
        return TARGET_WORKBOOK
    archivos = list(RESULTADO_DIR.glob("*.xlsx"))
    if archivos:
        # Retorna el más reciente por fecha de modificación
        archivos.sort(key=lambda p: p.stat().st_mtime, reverse=True)
        return archivos[0]
    return TARGET_WORKBOOK

def verificar_libro(target_path=None):
    path = Path(target_path) if target_path else buscar_ultimo_excel()
    print("=" * 80)
    print("VERIFICACIÓN Y AUDITORÍA DEL ÍNDICE DE DOCUMENTOS")
    print(f"Archivo a verificar: {path}")
    print("=" * 80)

    if not path or not path.exists():
        print(f"[ERROR CRÍTICO] El archivo no existe: {path}")
        return False

    wb = openpyxl.load_workbook(path, read_only=True)
    sheets = wb.sheetnames
    print(f"Hojas encontradas ({len(sheets)}): {sheets}")

    hojas_esperadas = ["Índice", "Lista de Archivos", "Duplicados", "Posibles Duplicados", "Rutas Largas"]
    errores = []

    # 1. Validar que no exista la hoja Resumen
    if "Resumen" in sheets:
        errores.append("Se encontró la hoja 'Resumen', la cual debía ser excluida.")

    # 2. Validar que existan las 5 hojas esperadas
    for he in hojas_esperadas:
        if he not in sheets:
            errores.append(f"Falta la hoja requerida: '{he}'")

    # 3. Auditar cada hoja
    for sname in sheets:
        ws = wb[sname]
        row_count = ws.max_row
        print(f" - Hoja '{sname:22}': {row_count:,} filas")

        # Verificar encabezados en fila 1
        headers = []
        for r in ws.iter_rows(min_row=1, max_row=1, values_only=True):
            headers = [str(c) for c in r if c is not None]

        # Validar que no exista columna de 'Conteo PDFs'
        for h in headers:
            if "conteo pdf" in h.lower() or ("pdf" in h.lower() and "conteo" in h.lower()):
                errores.append(f"En hoja '{sname}' se detectó columna indeseada: '{h}'")

    wb.close()

    if not errores:
        print("\n>>> AUDITORÍA COMPLETADA EXITOSAMENTE: El libro cumple al 100% las especificaciones. <<<")
        print("=" * 80)
        return True
    else:
        print(f"\n[!] SE DETECTARON {len(errores)} INCONSISTENCIAS:")
        for err in errores:
            print(f" - {err}")
        print("=" * 80)
        return False

def main():
    parser = argparse.ArgumentParser(description="Verificador y auditor de integridad para libros de índice Excel.")
    parser.add_argument("target", nargs="?", default=None, help="Ruta al archivo Excel a auditar (opcional).")
    args = parser.parse_args()

    exito = verificar_libro(args.target)
    sys.exit(0 if exito else 1)

if __name__ == "__main__":
    main()
