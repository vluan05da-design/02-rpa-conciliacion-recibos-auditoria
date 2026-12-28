import logging
import os
from src.conciliador import conciliar_liquidacion
from src.excel_reporter import generar_excel_conciliacion
from src.pdf_reporter import generar_pdf_ejecutivo

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RUTA_ENTRADA = os.path.join(BASE_DIR, "data_demo", "liquidacion_cruda_demo.xlsx")
RUTA_EXCEL_OUT = os.path.join(BASE_DIR, "output_demo", "Integracion_Recibos_Maya.xlsx")
RUTA_PDF_OUT = os.path.join(BASE_DIR, "output_demo", "Reporte_Ejecutivo_Conciliacion.pdf")


def ejecutar() -> None:
    logger.info("Iniciando conciliación de recibos y auditoría...")
    registros, totales = conciliar_liquidacion(RUTA_ENTRADA)
    logger.info(
        "Procesadas %d operaciones | Conciliados: %d | Parciales: %d | Excedentes: %d | No encontradas: %d",
        totales["total_operaciones"],
        totales["conciliados"],
        totales["parciales"],
        totales["excedentes"],
        totales["no_encontradas"],
    )

    ruta_xlsx = generar_excel_conciliacion(registros, totales, RUTA_EXCEL_OUT)
    logger.info("Excel corporativo generado: %s", ruta_xlsx)

    ruta_pdf = generar_pdf_ejecutivo(registros, totales, RUTA_PDF_OUT)
    logger.info("Reporte Ejecutivo PDF generado: %s", ruta_pdf)


if __name__ == "__main__":
    ejecutar()