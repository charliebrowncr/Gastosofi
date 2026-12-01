# Facturas del correo → reporte diario

Rutina diaria (agente programado):

1. Busca en Gmail (cuenta conectada por OAuth, sin guardar contraseñas) los correos con
   facturas en PDF: `filename:pdf after:<última ejecución> -in:sent`.
2. Descarga el PDF y el XML de Hacienda de cada correo a `_staging/<thread_id>/` con un `meta.json`.
3. Ejecuta `python3 tools/procesar_facturas.py _staging --fecha AAAA-MM-DD`, que:
   - lee el XML (proveedor, fecha, total, moneda) o, si no hay XML, el texto del PDF;
   - evita duplicados con `data/facturas.json` (clave de Hacienda);
   - guarda los PDF en `facturas/AAAA-MM/`;
   - genera `reportes/Facturas_Gastos_<fecha>.xlsx` (una hoja por mes en el formato
     de "Gastos Diarios" de la plantilla + resumen por categoría) y
     `reportes/Reporte_Facturas_<fecha>.pdf` (resumen + PDFs de las facturas nuevas).
4. Envía ambos archivos por correo.

Los colones se convierten a ₡459 por $ (tipo usado en la plantilla) si la factura no trae otro.
Las categorías se asignan por palabras clave (`REGLAS` en el script); ajústelas ahí.
