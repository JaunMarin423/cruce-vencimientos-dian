import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re
import os


def construir_lookup_calendario(ruta_calendario):
    wb = load_workbook(ruta_calendario, data_only=True)
    ws = wb.active

    header_row = None
    col_rango = 1
    col_fecha = 2
    for row in range(1, ws.max_row + 1):
        a = str(ws.cell(row=row, column=1).value or '').strip()
        b = str(ws.cell(row=row, column=2).value or '').strip()
        if 'dígitos' in a.lower() or 'digitos' in a.lower():
            header_row = row
            break

    if header_row is None:
        header_row = 4

    digito_a_fecha = {}
    for row in range(header_row + 1, ws.max_row + 1):
        rango = str(ws.cell(row=row, column=col_rango).value or '').strip()
        fecha = str(ws.cell(row=row, column=col_fecha).value or '').strip()
        if not rango or not fecha:
            continue
        match = re.match(r'(\d{1,2})\s*[-–]\s*(\d{1,2})', rango)
        if match:
            d1, d2 = match.group(1).zfill(2), match.group(2).zfill(2)
            digito_a_fecha[d1] = fecha
            digito_a_fecha[d2] = fecha

    return digito_a_fecha


def encontrar_header_contribuyentes(ws):
    for row in range(1, min(ws.max_row + 1, 20)):
        valores = {}
        for c in range(1, ws.max_column + 1):
            v = str(ws.cell(row=row, column=c).value or '').strip().lower()
            if v:
                valores[c] = v
        texto_completo = ' '.join(valores.values())
        if 'cédula' in texto_completo or 'cedula' in texto_completo:
            col_nombre = None
            col_cedula = None
            col_digitos = None
            for c, v in valores.items():
                if 'nombre' in v:
                    col_nombre = c
                if 'cédula' in v or 'cedula' in v:
                    col_cedula = c
                if 'digitos' in v:
                    col_digitos = c
            if col_nombre and col_cedula:
                return row, col_nombre, col_cedula, col_digitos
    return None, None, None, None


def procesar(ruta_contribuyentes, ruta_calendario, ruta_salida=None):
    lookup = construir_lookup_calendario(ruta_calendario)

    wb_data = load_workbook(ruta_contribuyentes, data_only=True)
    ws_data = wb_data.active
    wb = load_workbook(ruta_contribuyentes)
    ws = wb.active

    header_row, col_nombre, col_cedula, col_digitos = encontrar_header_contribuyentes(ws)
    if header_row is None:
        raise ValueError("No se encontró la fila de encabezados (Nombre, Cédula) en el archivo de contribuyentes.")

    if col_digitos is None:
        col_digitos = col_cedula + 1

    for row in range(header_row + 1, ws.max_row + 1):
        val = ws_data.cell(row=row, column=col_digitos).value
        if val is not None:
            ws.cell(row=row, column=col_digitos).value = str(val).strip()

    col_fecha = col_digitos + 1
    ws.insert_cols(col_fecha)

    hc = ws.cell(row=header_row, column=col_fecha, value='Fecha declaración y pago')
    estilo_encabezado(hc)

    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    hc.border = thin_border

    fila_descartada = None
    for row in range(header_row + 1, ws.max_row + 1):
        val = str(ws.cell(row=row, column=col_nombre).value or '').strip()
        if not val:
            continue
        if 'sucesión' in val.lower() or 'representante' in val.lower() or 'causante' in val.lower():
            if fila_descartada is None:
                fila_descartada = row
                continue
        break

    inicio_datos = fila_descartada + 1 if fila_descartada else header_row + 1

    total = 0
    sin_fecha = []
    for row in range(inicio_datos, ws.max_row + 1):
        nombre = ws.cell(row=row, column=col_nombre).value
        if nombre is None or str(nombre).strip() == '':
            continue
        dig_val = ws.cell(row=row, column=col_digitos).value
        if dig_val is None:
            dig_val = ws_data.cell(row=row, column=col_digitos).value
        dig_str = str(dig_val).strip().zfill(2) if dig_val is not None else ''
        fecha = lookup.get(dig_str, '')

        cell = ws.cell(row=row, column=col_fecha, value=fecha if fecha else '')
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border
        cell.font = Font(size=10, color='FF0000' if not fecha else '000000')
        total += 1
        if not fecha:
            sin_fecha.append((row, str(nombre)[:40], dig_str))

    ws.column_dimensions[get_column_letter(col_fecha)].width = 24

    if ruta_salida is None:
        base, ext = os.path.splitext(ruta_contribuyentes)
        ruta_salida = f"{base}_con_fechas{ext}"

    wb.save(ruta_salida)

    return {
        'archivo_salida': ruta_salida,
        'total': total,
        'con_fecha': total - len(sin_fecha),
        'sin_fecha': sin_fecha
    }


def estilo_encabezado(celda):
    celda.font = Font(bold=True, color='FFFFFF', size=10)
    celda.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    celda.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


if __name__ == '__main__':
    import sys
    ruta_c = sys.argv[1] if len(sys.argv) > 1 else 'VENCIMIENTOS.xlsx'
    ruta_cal = sys.argv[2] if len(sys.argv) > 2 else 'Calendario Tributario 2026.xlsx'
    resultado = procesar(ruta_c, ruta_cal)
    print(f"Procesado: {resultado['total']} contribuyentes")
    print(f"Con fecha: {resultado['con_fecha']}")
    print(f"Sin fecha: {len(resultado['sin_fecha'])}")
    print(f"Archivo: {resultado['archivo_salida']}")