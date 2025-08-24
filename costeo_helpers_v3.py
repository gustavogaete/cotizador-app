# -*- coding: utf-8 -*-
"""
Helpers para dar formato a la hoja COSTEO:
- Layout equivalente a la plantilla (titulares, totales, fórmulas y formatos)
- K13 (ENVÍO) autollenado con el costo de despacho
- Protección: desbloqueadas J (precio unit. actual), L (proveedor actual) y K13/K14 (gastos)
- Deja únicamente las hojas CLIENTE y COSTEO

Mejoras:
- El costo de ENVÍO se muestra en la MISMA FILA de la línea DESPACHO/FLETE
  (texto "ENVÍO (costo)" en F{fila}, valor en G{fila}) y no en F4/G4 fijo.
- El bloque de “calculadora” se pinta de amarillo sólo en columnas J:L
  (la columna I queda fuera por ser parte de los datos de la cotización).
- Rótulo “COTIZACIÓN” en A1 y sombreado A1:H1.
"""
from typing import List, Dict


def _layout_costeo_sheet(xlsx_path: str, rows_costeo: List[Dict]):
    """Aplica el layout con openpyxl sobre la hoja COSTEO ya escrita con pandas."""
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Font, Alignment, PatternFill, Protection, Border, Side
        from openpyxl.utils import get_column_letter
    except Exception:
        return

    wb = load_workbook(xlsx_path)

    # Crear o limpiar hoja COSTEO
    if "COSTEO" in wb.sheetnames:
        ws = wb["COSTEO"]
        for row in ws["A1":"L200"]:
            for cell in row:
                cell.value = None
                cell.number_format = "General"
                cell.font = Font(bold=False)
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.protection = Protection(locked=True)
                cell.fill = PatternFill()  # limpiar relleno
    else:
        ws = wb.create_sheet("COSTEO", 0)

    grey = PatternFill("solid", fgColor="D9D9D9")
    money_fmt = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '

    # Encabezados superiores
    # Bloque izquierdo: COTIZACIÓN (A1:H1)
    ws["A1"].value = "COTIZACIÓN"
    ws["A1"].font = Font(bold=True)
    for col in range(1, 9):  # A..H
        c = ws.cell(1, col)
        c.fill = grey
        c.font = Font(bold=True)

    # Bloque derecho (encabezados): I1 y J1
    ws["I1"].value = "DATOS OFERTA"; ws["I1"].font = Font(bold=True)
    ws["J1"].value = "DATOS COMPRA ACTUAL"; ws["J1"].font = Font(bold=True)

    # Fila de títulos (r2)
    headers_left = ["ITEM","UNIDAD","TIPO","MODELO","PART_NUMBER",
                    "PRECIO_COMPRA_BRUTO","VALOR_OFERTA_BRUTO","%_MARGEN","PROVEEDOR"]
    for col, h in enumerate(headers_left, start=1):
        c = ws.cell(2, col); c.value = h
        c.font = Font(bold=True); c.alignment = Alignment(horizontal="center", vertical="center"); c.fill = grey
        c.protection = Protection(locked=True)

    headers_right = ["PRECIO UNT. ACTUAL","TOTAL","PROVEEDOR ACTUAL"]
    for i, h in enumerate(headers_right, start=10):  # J=10
        c = ws.cell(2, i); c.value = h
        c.font = Font(bold=True); c.alignment = Alignment(horizontal="center", vertical="center"); c.fill = grey
        c.protection = Protection(locked=True)

    # Datos desde fila 3
    cur = 3
    last_non_ship_row = None
    ship_value = 0
    ship_rows = []  # filas que correspondan a DESPACHO/FLETE
    for r in rows_costeo:
        is_ship = (str(r.get("TIPO","")).strip().upper() in {"FLETE","DESPACHO"}) or \
                  (str(r.get("ITEM","")).strip().upper()=="DESPACHO")

        ws.cell(cur, 1).value = r.get("ITEM","")
        ws.cell(cur, 2).value = int(r.get("UNIDAD",0) or 0)
        ws.cell(cur, 3).value = r.get("TIPO","")
        ws.cell(cur, 4).value = r.get("MODELO","")
        ws.cell(cur, 5).value = r.get("PART_NUMBER","")
        ws.cell(cur, 9).value  = r.get("PROVEEDOR","")

        # compra/venta y %margen
        ws.cell(cur, 6).value = int(r.get("PRECIO_COMPRA_BRUTO",0) or 0)
        ws.cell(cur, 6).number_format = money_fmt
        ws.cell(cur, 7).value = int(r.get("VALOR_OFERTA_BRUTO",0) or 0)
        ws.cell(cur, 7).number_format = money_fmt
        ws.cell(cur, 8).value = float(r.get("%_MARGEN",0) or 0)

        if not is_ship:
            ws.cell(cur, 10).number_format = money_fmt                # J (editable)
            ws.cell(cur, 11).value = f"=(J{cur})*B{cur}"              # K = J * B
            ws.cell(cur, 11).number_format = money_fmt
            last_non_ship_row = cur
        else:
            ship_value += int(r.get("PRECIO_COMPRA_BRUTO",0) or 0)
            ship_rows.append(cur)

        # Desbloqueo por celda (J y L)
        ws.cell(cur, 10).protection = Protection(locked=False)        # J
        ws.cell(cur, 12).protection = Protection(locked=False)        # L
        cur += 1

    last_row = cur - 1

    # Totales (fila 9)
    ws["F9"].value = "TOTAL OFERTA INICIAL"; ws["F9"].font = Font(bold=True); ws["F9"].fill = grey
    ws["G9"].value = f"=SUM(G3:G{last_row})"; ws["G9"].number_format = money_fmt; ws["G9"].fill = grey

    ws["L9"].value = "VALOR OFERTA FINAL"; ws["L9"].font = Font(bold=True); ws["L9"].fill = grey
    if last_non_ship_row and last_non_ship_row >= 3:
        ws["K9"].value = f"=SUM(K3:K{last_non_ship_row})"
        ws["K9"].number_format = money_fmt; ws["K9"].fill = grey

    # Gastos (autollenado K13 con costo de despacho)
    ws["L12"].value = "GASTOS"; ws["L12"].font = Font(bold=True)
    ws["L13"].value = "ENVÍO";  ws["K13"].value = ship_value; ws["K13"].number_format = money_fmt
    ws["L14"].value = "OTROS";  ws["K14"].number_format = money_fmt
    ws["K15"].value = "=SUM(K13:K14)"; ws["K15"].number_format = money_fmt

    # Margen final
    ws["L18"].value = "MARGEN"; ws["L18"].font = Font(bold=True)
    ws["K18"].value = "=(G9-K9)-K15"; ws["K18"].number_format = money_fmt

    # ---------- Mostrar ENVÍO en la MISMA fila de DESPACHO/FLETE ----------
    # Limpiamos valores numéricos en todas las filas de despacho, y escribimos
    # el texto/valor sólo en la PRIMERA que encontremos.
    for r in ship_rows:
        ws.cell(r, 6).value = None        # F: compra, limpiado (evita duplicación visual)
        ws.cell(r, 7).value = None        # G: oferta, limpiado por si venía algo
    if ship_value and ship_rows:
        first_ship = min(ship_rows)
        ws.cell(first_ship, 6).value = "ENVÍO (costo)"   # F{fila}
        ws.cell(first_ship, 7).value = ship_value        # G{fila}
        ws.cell(first_ship, 7).number_format = money_fmt

    # ---------- Resaltar bloque “calculadora” en J:L (columna I queda fuera) ----------
    calc_fill = PatternFill("solid", fgColor="FFF7D6")  # amarillo suave
    thick = Side(style="medium", color="000000")
    # Relleno a J2:L18 (sin pisar encabezado gris en fila 2)
    for r in range(2, 19):
        for c in range(10, 13):  # J..L
            cell = ws.cell(r, c)
            if r != 2:  # fila 2 ya tiene gris de títulos
                cell.fill = calc_fill

    # Marco alrededor de J1:L18 (deja I fuera)
    for r in range(1, 19):
        for c in range(10, 13):
            cell = ws.cell(r, c)
            cell.border = Border(
                left=thick if c == 10 else cell.border.left,
                right=thick if c == 12 else cell.border.right,
                top=thick if r == 1 else cell.border.top,
                bottom=thick if r == 18 else cell.border.bottom
            )

    # Anchos de columna
    widths = [10,10,12,40,18,18,18,10,22,16,16,22]
    for i,w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Protección de la hoja
    ws.protection.sheet = True
    ws["K13"].protection = Protection(locked=False)  # ENVÍO editable
    ws["K14"].protection = Protection(locked=False)  # OTROS editable

    wb.save(xlsx_path)


def _keep_only_cliente_costeo(xlsx_path: str):
    """Elimina cualquier hoja distinta a CLIENTE y COSTEO y asegura ese orden."""
    try:
        from openpyxl import load_workbook
    except Exception:
        return

    wb = load_workbook(xlsx_path)
    for name in list(wb.sheetnames):
        if name not in {"CLIENTE","COSTEO"}:
            wb.remove(wb[name])

    # Asegurar orden: CLIENTE primero, COSTEO después
    if "CLIENTE" in wb.sheetnames and "COSTEO" in wb.sheetnames:
        wb._sheets = [wb["CLIENTE"], wb["COSTEO"]]

    wb.save(xlsx_path)


# Wrappers "públicos" por si prefieres importarlos sin guion bajo
def apply_costeo_layout(xlsx_path: str, rows_costeo: List[Dict]):
    return _layout_costeo_sheet(xlsx_path, rows_costeo)

def keep_only_cliente_costeo(xlsx_path: str):
    return _keep_only_cliente_costeo(xlsx_path)
