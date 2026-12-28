from generar_datos_demo import generar_liquidacion_demo
from src.conciliador import conciliar_liquidacion
from src.excel_reporter import generar_excel_conciliacion
from src.pdf_reporter import generar_pdf_ejecutivo


def test_conciliacion_detecta_todos_los_escenarios(tmp_path):
    entrada = tmp_path / "crudo.xlsx"
    generar_liquidacion_demo(str(entrada), seed=42)

    registros, totales = conciliar_liquidacion(str(entrada))
    assert totales["total_operaciones"] == 27
    assert totales["conciliados"] > 0
    assert totales["parciales"] == 3
    assert totales["excedentes"] == 3
    assert totales["no_encontradas"] == 2
    assert len(registros) == 27


def test_generacion_excel_y_pdf(tmp_path):
    entrada = tmp_path / "crudo.xlsx"
    xlsx_out = tmp_path / "integracion.xlsx"
    pdf_out = tmp_path / "reporte.pdf"

    generar_liquidacion_demo(str(entrada), seed=42)
    registros, totales = conciliar_liquidacion(str(entrada))

    generar_excel_conciliacion(registros, totales, str(xlsx_out))
    generar_pdf_ejecutivo(registros, totales, str(pdf_out))

    assert xlsx_out.exists()
    assert pdf_out.exists()
    assert pdf_out.stat().st_size > 1000