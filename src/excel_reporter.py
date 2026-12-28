import os
from typing import Dict, List
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from src.conciliador import RegistroConciliacion


def generar_excel_conciliacion(
    registros: List[RegistroConciliacion],
    totales: Dict[str, float],
    ruta_salida: str,
) -> str:
    """Genera el reporte corporativo de integración de recibos en Excel sin cuadrícula."""
    os.makedirs(os.path.dirname(ruta_salida), exist_ok=True)
    wb = openpyxl.Workbook()

    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_ok = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_warn = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_err = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    font_title = Font(name="Calibri", size=13, bold=True, color="1F4E78")
    font_sub = Font(name="Calibri", size=10, italic=True, color="595959")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10)
    font_bold = Font(name="Calibri", size=10, bold=True)

    thin = Side(style="thin", color="D9D9D9")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    centro = Alignment(horizontal="center", vertical="center")
    derecha = Alignment(horizontal="right", vertical="center")

    encabezados = [
        "Recibo ID", "Fecha Pago", "Banco", "NIT", "Cliente",
        "Factura ID", "Monto Factura (Q)", "Monto Pagado (Q)", "Diferencia (Q)", "Estado Auditoría",
    ]
    anchos = [16, 13, 22, 13, 28, 16, 18, 18, 16, 23]

    def configurar_hoja(ws, titulo: str, filas: List[RegistroConciliacion]):
        ws.views.sheetView[0].showGridLines = False
        ws["A1"] = "GRUPO COMERCIAL MAYA S.A."
        ws["A1"].font = font_title
        ws["A2"] = titulo
        ws["A2"].font = font_sub

        for col_idx, texto in enumerate(encabezados, start=1):
            c = ws.cell(4, col_idx, texto)
            c.fill = fill_header
            c.font = font_header
            c.alignment = centro
            c.border = borde

        for r_idx, reg in enumerate(filas, start=5):
            valores = [
                reg.recibo_id, reg.fecha_pago, reg.banco, reg.nit, reg.cliente,
                reg.factura_id, reg.monto_factura, reg.monto_pagado, reg.diferencia, reg.estado,
            ]
            for c_idx, val in enumerate(valores, start=1):
                cell = ws.cell(r_idx, c_idx, val)
                cell.font = font_data
                cell.border = borde
                if c_idx in (1, 2, 4, 6, 10):
                    cell.alignment = centro
                elif c_idx in (7, 8, 9):
                    cell.alignment = derecha
                    cell.number_format = "#,##0.00"

                if c_idx == 10:
                    cell.font = font_bold
                    if reg.estado == "CONCILIADO":
                        cell.fill = fill_ok
                    elif reg.estado == "PAGO_PARCIAL":
                        cell.fill = fill_warn
                    else:
                        cell.fill = fill_err

        # Fila de totales
        fila_tot = 5 + len(filas)
        ws.cell(fila_tot, 6, "TOTALES").font = font_bold
        ws.cell(fila_tot, 6).alignment = derecha
        for col_idx, col_letra in ((7, "G"), (8, "H"), (9, "I")):
            c_tot = ws.cell(fila_tot, col_idx, f"=SUM({col_letra}5:{col_letra}{fila_tot - 1})")
            c_tot.font = font_bold
            c_tot.alignment = derecha
            c_tot.number_format = "#,##0.00"
            c_tot.border = borde

        for col_idx, ancho in enumerate(anchos, start=1):
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = ancho

    ws_main = wb.active
    ws_main.title = "Integracion_Recibos"
    configurar_hoja(ws_main, "INTEGRACIÓN DE RECIBOS Y CONCILIACIÓN CONTABLE", registros)

    excepciones = [r for r in registros if r.estado != "CONCILIADO"]
    ws_exc = wb.create_sheet(title="Excepciones_Auditoria")
    configurar_hoja(ws_exc, "EXCEPCIONES DETECTADAS (EXCEDENTES, PARCIALES Y NO ENCONTRADAS)", excepciones)

    wb.save(ruta_salida)
    return ruta_salida