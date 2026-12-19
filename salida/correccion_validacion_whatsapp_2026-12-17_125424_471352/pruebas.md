Causa: stage_pdf rechazaba todos los enlaces de las versiones para imprimir.
Correccion: admitir exactamente dos enlaces al WhatsApp del contacto de cada version por pagina de productos.
Regresion reproducida antes del cambio para Palacio y Florencia.
Verificacion: python -m unittest test_actualizar_precios test_catalogo; 13 pruebas correctas.
Se comprueban destinos correctos, numero ajeno, enlace web y enlaces ausentes.
