import os
from typing import Dict, List
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from src.conciliador import RegistroConciliacion


def generar_pdf_ejecutivo(
    registros: List[RegistroConciliacion],
    totales: Dict[str, float],
    ruta_salida: str,
) -> str:
    """Genera un reporte ejecutivo en PDF con KPIs y alertas de auditoría."""
    os.makedirs(os.path.dirname(ruta_salida), exist_ok=True)
    doc = SimpleDocTemplate(ruta_salida, pagesize=letter, leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
    styles = getSampleStyleSheet()
    elementos = []

    elementos.append(Paragraph("<b>GRUPO COMERCIAL MAYA S.A.</b>", styles["Title"]))
    elementos.append(Paragraph("Reporte Ejecutivo de Conciliación de Recibos y Auditoría", styles["Heading2"]))
    elementos.append(Spacer(1, 12))

    # Tabla de KPIs
    datos_kpi = [
        ["Indicador", "Valor"],
        ["Total Operaciones Procesadas", str(totales["total_operaciones"])],
        ["Total Facturado ERP (GTQ)", f"Q {totales['total_facturado']:,.2f}"],
        ["Total Recibido en Bancos (GTQ)", f"Q {totales['total_pagado']:,.2f}"],
        ["Conciliados Exactos", str(totales["conciliados"])],
        ["Pagos Parciales (Saldo Pendiente)", f"{totales['parciales']} (Q {totales['total_saldo_pendiente']:,.2f})"],
        ["Excedentes / Sobrantes Detectados", f"{totales['excedentes']} (Q {totales['total_excedentes']:,.2f})"],
        ["Facturas No Encontradas en ERP", str(totales["no_encontradas"])],
    ]
    tabla_kpi = Table(datos_kpi, colWidths=[280, 220])
    tabla_kpi.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.whitesmoke, colors.white]),
                ("PADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    elementos.append(tabla_kpi)
    elementos.append(Spacer(1, 18))

    # Tabla de Excepciones
    elementos.append(Paragraph("Detalle de Excepciones para Revisión de Auditoría", styles["Heading3"]))
    elementos.append(Spacer(1, 6))

    excepciones = [r for r in registros if r.estado != "CONCILIADO"]
    datos_exc = [["Recibo", "Factura", "Cliente", "Pagado (Q)", "Dif. (Q)", "Estado"]]
    for r in excepciones:
        datos_exc.append(
            [
                r.recibo_id,
                r.factura_id,
                r.cliente[:24],
                f"{r.monto_pagado:,.2f}",
                f"{r.diferencia:,.2f}",
                r.estado,
            ]
        )

    tabla_exc = Table(datos_exc, colWidths=[85, 80, 125, 65, 60, 115])
    tabla_exc.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#C0504D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                ("PADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    elementos.append(tabla_exc)

    doc.build(elementos)
    return ruta_salida