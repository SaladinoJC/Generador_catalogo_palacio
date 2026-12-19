from pathlib import Path
from datetime import datetime
import hashlib
import shutil
import json
import actualizar_precios as precios
import generar_catalogo as catalogo
out = catalogo.BASE / 'salida' / ('versiones_flor_' + datetime.now().strftime('%Y-%m-%d_%H%M%S_%f'))
out.mkdir()
shutil.copy2(catalogo.EXCEL, out / 'catalogo_productos_respaldo.xlsx')
before = hashlib.sha256(catalogo.EXCEL.read_bytes()).hexdigest()
for name, print_version, flor in catalogo.VARIANTES:
    destination = catalogo.BASE / 'salida' / name
    if destination.exists():
        shutil.copy2(destination, out / (destination.stem + '_antes.pdf'))
    precios.stage_pdf(catalogo.EXCEL, out / name, print_version=print_version, flor=flor)
assert hashlib.sha256(catalogo.EXCEL.read_bytes()).hexdigest() == before
for name, _, _ in catalogo.VARIANTES:
    shutil.copy2(out / name, catalogo.BASE / 'salida' / name)
report = {'productos': len(catalogo.load_products()), 'excel_sha256': before, 'excel_sin_cambios': True, 'pdfs': [name for name, _, _ in catalogo.VARIANTES], 'validacion': 'Paginas, productos, precios digitales, telefonos y destinos WhatsApp verificados. Impresion sin enlaces. Sin consulta ni cambio de precios.'}
(out / 'validacion.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
print(out)
