# 02 — RPA Conciliación de Recibos y Auditoría Contable

Motor de conciliación automatizada en Python que cruza reportes crudos de liquidación bancaria contra facturas del ERP para **Grupo Comercial Maya S.A.** (datos sintéticos `seed=42`), detecta excepciones contables y genera reportes corporativos en **Excel** y **PDF**.

## 1. Problema de negocio
Conciliar manualmente recibos multi-factura, pagos parciales y excedentes expone al área contable a descuadres y retrasa el cierre diario.

## 2. Arquitectura del flujo
```mermaid
flowchart LR
    A[Excel Crudo: ERP + Bancos] --> B[Motor de Conciliación Python]
    B --> C{Clasificación de Auditoría}
    C -->|Exacto| D[CONCILIADO]
    C -->|Menor| E[PAGO_PARCIAL]
    C -->|Mayor| F[EXCEDENTE_SOBRANTE]
    C -->|Inexistente| G[FACTURA_NO_ENCONTRADA]
    D & E & F & G --> H[Excel Corporativo sin Cuadrícula]
    D & E & F & G --> I[Reporte Ejecutivo PDF]