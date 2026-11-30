"""Generate fictional portfolio samples without changing the business workbook."""
from pathlib import Path
import importlib.util

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
spec = importlib.util.spec_from_file_location("catalog_demo", ROOT / "generar_catalogo.py")
catalog = importlib.util.module_from_spec(spec)
spec.loader.exec_module(catalog)
catalog.EXCEL = HERE / "sample-products.xlsx"
catalog.INCLUIR_PORTADA = False
catalog.NOMBRE_COMERCIO = "CATÁLOGO DE DEMOSTRACIÓN"
catalog.SUCURSALES = "Datos y precios ficticios"
catalog.HORARIOS = "Ejemplo de portfolio"
catalog.WEB_URL = "https://example.com"
catalog.WEB_DISPLAY = "example.com"
catalog.INSTAGRAM_URL = "https://example.com"
catalog.INSTAGRAM_USER = "Ejemplo"
catalog.WHATSAPP_NUMERO = ""
catalog.WHATSAPP_DISPLAY = "Ejemplo"
catalog.WHATSAPP_TEXTO_GENERAL = "Ejemplo"
catalog.generate(output=HERE / "digital-sample.pdf")
catalog.generate(print_version=True, output=HERE / "print-sample.pdf")
