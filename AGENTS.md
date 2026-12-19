# Catálogo de Palacio

La fuente editable del catálogo es `catalogo_productos.xlsx`, hoja `Productos`.
Los archivos `PRODUCTOS CATALOGO NUEVO*.xlsx` son referencias del listado original.

Para actualizar precios, consultar diferencias o resolver productos pendientes,
leer `ACTUALIZAR_PRECIOS.md` y usar `actualizar_precios.py` desde la raíz.
El procedimiento termina con el informe revisado y el Excel y PDF validados;
informar cantidades verificadas, cambios y pendientes, con enlaces a los resultados.

Conservar el orden, la selección, los textos, los estilos y los enlaces del Excel.
Actualizar solo precios finales publicados en la tienda oficial y verificados por
SKU exacto. Los pendientes conservan su precio y se informan al usuario.
Los felpudos personalizados mantienen la cotización a medida.
Cada ejecución guarda su evidencia y respaldos en una carpeta nueva de `salida`.
