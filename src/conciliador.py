from dataclasses import dataclass
from typing import Dict, List, Tuple
import openpyxl


@dataclass
class RegistroConciliacion:
    recibo_id: str
    fecha_pago: str
    banco: str
    nit: str
    cliente: str
    factura_id: str
    monto_factura: float
    monto_pagado: float
    diferencia: float
    estado: str


def conciliar_liquidacion(ruta_excel: str) -> Tuple[List[RegistroConciliacion], Dict[str, float]]:
    """Concilia recibos bancarios contra facturas del ERP y genera KPIs de auditoría."""
    wb = openpyxl.load_workbook(ruta_excel, data_only=True)
    ws_fac = wb["Facturas_ERP"]
    ws_rec = wb["Recibos_Banco"]

    # Cargar catálogo de facturas del ERP
    facturas_erp: Dict[str, Tuple[str, str, float]] = {}
    for row in ws_fac.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        fac_id, nit, cliente, _, monto = row
        facturas_erp[str(fac_id).strip()] = (str(nit).strip(), str(cliente).strip(), round(float(monto), 2))

    registros: List[RegistroConciliacion] = []
    totales = {
        "total_operaciones": 0,
        "total_facturado": 0.0,
        "total_pagado": 0.0,
        "total_excedentes": 0.0,
        "total_saldo_pendiente": 0.0,
        "conciliados": 0,
        "parciales": 0,
        "excedentes": 0,
        "no_encontradas": 0,
    }

    for row in ws_rec.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        rec_id, f_pago, banco, nit_rec, fac_id, monto_pagado = row
        fac_id = str(fac_id).strip()
        monto_pagado = round(float(monto_pagado), 2)

        if fac_id not in facturas_erp:
            estado = "FACTURA_NO_ENCONTRADA"
            cliente = "DESCONOCIDO (Revisar ERP)"
            monto_fac = 0.0
            diferencia = monto_pagado
            totales["no_encontradas"] += 1
            totales["total_excedentes"] += monto_pagado
        else:
            _, cliente, monto_fac = facturas_erp[fac_id]
            diferencia = round(monto_pagado - monto_fac, 2)
            if abs(diferencia) <= 0.01:
                estado = "CONCILIADO"
                diferencia = 0.0
                totales["conciliados"] += 1
            elif diferencia > 0.01:
                estado = "EXCEDENTE_SOBRANTE"
                totales["excedentes"] += 1
                totales["total_excedentes"] += diferencia
            else:
                estado = "PAGO_PARCIAL"
                totales["parciales"] += 1
                totales["total_saldo_pendiente"] += abs(diferencia)

        totales["total_operaciones"] += 1
        totales["total_facturado"] += monto_fac
        totales["total_pagado"] += monto_pagado

        registros.append(
            RegistroConciliacion(
                recibo_id=str(rec_id),
                fecha_pago=str(f_pago),
                banco=str(banco),
                nit=str(nit_rec),
                cliente=cliente,
                factura_id=fac_id,
                monto_factura=monto_fac,
                monto_pagado=monto_pagado,
                diferencia=diferencia,
                estado=estado,
            )
        )

    for k in ("total_facturado", "total_pagado", "total_excedentes", "total_saldo_pendiente"):
        totales[k] = round(totales[k], 2)

    return registros, totales