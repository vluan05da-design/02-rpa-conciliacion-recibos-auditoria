import os
import random
from datetime import date, timedelta
import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUTA_SALIDA_DEFAULT = os.path.join(BASE_DIR, "data_demo", "liquidacion_cruda_demo.xlsx")


def generar_liquidacion_demo(ruta_salida: str = RUTA_SALIDA_DEFAULT, seed: int = 42) -> str:
    """Genera un archivo Excel crudo de facturas ERP y recibos bancarios (Grupo Comercial Maya S.A.)."""
    random.seed(seed)
    os.makedirs(os.path.dirname(ruta_salida), exist_ok=True)

    clientes = [
        ("1045210-1", "Distribuidora Tikal S.A."),
        ("2089341-4", "Comercial Atitlán S.A."),
        ("3091822-7", "Industrias Quetzal S.A."),
        ("4012763-2", "Logística Pacaya S.A."),
        ("5078419-8", "Importadora Ceiba S.A."),
        ("6023984-5", "Servicios Izabal S.A."),
        ("7054120-9", "Alimentos del Valle S.A."),
        ("8091234-3", "Ferretería Occidente S.A."),
    ]
    bancos = ["Banco Industrial", "Banco G&T Continental", "Banrural", "BAC Credomatic"]

    wb = openpyxl.Workbook()

    # Hoja 1: Facturas emitidas en el ERP
    ws_fac = wb.active
    ws_fac.title = "Facturas_ERP"
    ws_fac.append(["Factura_ID", "NIT", "Cliente", "Fecha_Emision", "Monto_Factura_GTQ"])

    facturas = []
    fecha_base = date(2026, 11, 1)
    for i in range(1, 26):
        fac_id = f"FEL-2026-{i:04d}"
        nit, cliente = random.choice(clientes)
        f_emision = (fecha_base + timedelta(days=random.randint(0, 40))).isoformat()
        monto = round(random.uniform(2500.0, 28000.0), 2)
        facturas.append((fac_id, nit, cliente, f_emision, monto))
        ws_fac.append([fac_id, nit, cliente, f_emision, monto])

    # Hoja 2: Recibos crudos de liquidación bancaria
    ws_rec = wb.create_sheet(title="Recibos_Banco")
    ws_rec.append(["Recibo_ID", "Fecha_Pago", "Banco", "NIT", "Factura_Aplicada", "Monto_Pagado_GTQ"])

    recibo_num = 1
    idx = 0
    while idx < len(facturas):
        rec_id = f"REC-MAYA-{recibo_num:04d}"
        banco = random.choice(bancos)
        f_pago = (date(2026, 12, 15) + timedelta(days=random.randint(0, 10))).isoformat()

        # Caso 1: Recibo multi-factura (1 recibo liquida 2 facturas del lote)
        if recibo_num in (1, 4, 8) and idx + 1 < len(facturas):
            for offset in range(2):
                fac_id, nit, _, _, monto = facturas[idx + offset]
                ws_rec.append([rec_id, f_pago, banco, nit, fac_id, monto])
            idx += 2
        else:
            fac_id, nit, _, _, monto = facturas[idx]
            # Inyectar escenarios deterministas de auditoría
            if recibo_num in (3, 10, 15):
                # Excedente / sobrante
                monto_pagado = round(monto + random.uniform(150.0, 950.0), 2)
            elif recibo_num in (5, 11, 16):
                # Pago parcial
                monto_pagado = round(monto * random.uniform(0.45, 0.80), 2)
            else:
                # Conciliado exacto
                monto_pagado = monto

            ws_rec.append([rec_id, f_pago, banco, nit, fac_id, monto_pagado])
            idx += 1

        recibo_num += 1

    # Caso especial de auditoría: 2 recibos aplicados a facturas inexistentes en ERP
    ws_rec.append([f"REC-MAYA-{recibo_num:04d}", "2026-12-22", "Banco Industrial", "1045210-1", "FEL-2026-9991", 4250.00])
    ws_rec.append([f"REC-MAYA-{recibo_num + 1:04d}", "2026-12-23", "Banrural", "3091822-7", "FEL-2026-9992", 1890.50])

    wb.save(ruta_salida)
    print(f"[OK] Archivo crudo de liquidación generado: {ruta_salida}")
    return ruta_salida


if __name__ == "__main__":
    generar_liquidacion_demo()