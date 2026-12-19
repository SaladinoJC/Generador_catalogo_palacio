# Actualización semanal de precios

## Uso con doble clic

1. Cerrar `catalogo_productos.xlsx` y los cuatro PDF de `salida` si están abiertos.
2. Ejecutar `actualizar_precios.bat` con conexión a Internet.
3. Leer el resultado en la ventana. El proceso indica la ubicación de `resumen.md`.
4. Revisar los pendientes del informe y abrir `salida/catalogo.pdf` para compartirlo.

La ejecución es manual: hacer doble clic cada semana cuando se quiera actualizar.
Si faltan dependencias, instalar una sola vez desde esta carpeta:

```powershell
python -m pip install -r requirements.txt
```

## Uso desde terminal o por un agente

Actualizar el Excel y regenerar los cuatro catálogos:

```powershell
python actualizar_precios.py
```

Consultar precios y guardar el informe sin modificar el Excel ni el PDF:

```powershell
python actualizar_precios.py --solo-consultar
```

El script consulta hasta cuatro productos a la vez, reintenta errores transitorios
y busca por SKU cuando el enlace guardado falla o lleva al inicio. Verifica el SKU
de la ficha antes de aceptar el precio final; rechaza precios vacíos, cero o inválidos.
Incluye todos los productos con SKU, incluso los ocultos. Excluye personalizados.
Cada ejecución consulta la web nuevamente; las carpetas históricas son evidencia.

## Resultados y verificación

Cada ejecución crea `salida/precios_web_FECHA_HORA/` con:

- `resumen.md`: diferencias, estado de aplicación y pendientes.
- `consulta.json` y `precios_verificados.csv`: valores previos, precios web, fecha y fuente.
- `fila_N.html`: evidencia de las fichas aceptadas.
- Respaldos del Excel y del PDF anteriores cuando se aplica una actualización.

Antes de publicar, se genera una planilla temporal y se comprueba que solo cambien
las celdas Precio previstas, conservando valores, estilos y enlaces de las demás.
Se generan los cuatro PDF temporales y se verifican las páginas, los productos,
los precios digitales y el teléfono y destino de WhatsApp de cada versión.
Después de ejecutar, revisar el informe y comprobar visualmente una página con cambios.
Se respaldan los cuatro PDF anteriores; si falla su publicación, se restauran los
archivos ya reemplazados junto con el Excel.

Los archivos generados en `salida/` son:

- `catalogo.pdf`: digital con precios y WhatsApp del Palacio.
- `catalogo_impresion.pdf`: para imprimir, sin precios, con enlaces al WhatsApp del Palacio.
- `catalogo_flor.pdf`: digital con precios y WhatsApp de Florencia, 2236 71-0324.
- `catalogo_impresion_flor.pdf`: para imprimir, sin precios, con enlaces al WhatsApp de Florencia.

Ambas versiones de impresión incluyen un QR por producto con ficha individual,
que abre el enlace guardado en el Excel. Los productos sin enlace o que apuntan al
inicio de la tienda quedan sin QR. No se agregan QR a las versiones digitales.
También incluyen dos enlaces de WhatsApp por página de productos (cabecera y pie).

Para regenerarlos desde el Excel actual sin consultar ni actualizar precios:
`python generar_catalogo.py`. La opción `--imprimir` genera las dos versiones para
imprimir; `--flor` genera solo las de Florencia. Se pueden combinar ambas opciones.

`salida/ultima_actualizacion_precios.txt` apunta a la última actualización aplicada.
Los resultados parciales también se aplican: los productos pendientes conservan
su precio previo. Si ninguno pudo verificarse, el Excel y el PDF quedan intactos.
Los campos Oferta y PrecioAnterior conservan la configuración editorial existente.

Códigos de salida: `0` consulta completa; `2` hay pendientes; `1` error de ejecución.
En modo consulta, las diferencias del informe todavía no están aplicadas.

## Pendientes y recuperación

Si quedan pendientes, revisar el enlace y SKU en la tienda oficial y volver a
ejecutar. Si cambió la estructura de la web, adaptar los selectores de
`actualizar_precios.py` y ejecutar `python -m unittest test_actualizar_precios -v`.
Un precio pendiente requiere una ficha con SKU y precio verificables para actualizarse.

Si Excel o el visor de PDF bloquean la escritura, cerrar esos archivos y reintentar.
El error queda en el informe; los respaldos permiten recuperar los originales.
Para restaurar, copiar `catalogo_productos_antes_actualizacion.xlsx` a la raíz como
`catalogo_productos.xlsx` y `catalogo_antes_actualizacion.pdf` a `salida/catalogo.pdf`
desde la misma carpeta de respaldo, con ambos archivos cerrados.

El archivo `salida/.actualizacion_precios.lock` evita ejecuciones simultáneas.
Si el proceso se cerró abruptamente, comprobar que ya no esté ejecutándose y borrar
únicamente ese archivo antes de volver a intentar.
