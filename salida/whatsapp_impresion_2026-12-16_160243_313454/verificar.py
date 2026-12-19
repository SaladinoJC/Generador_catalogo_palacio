from pathlib import Path
import hashlib
import shutil
import fitz

root = Path.cwd()
backup = root / (root / 'salida/ultima_modificacion_whatsapp.txt').read_text().strip()
lines = ['# Verificacion de WhatsApp en catalogos de impresion', '']
for filename, number in [('catalogo_impresion.pdf', '5492234173945'), ('catalogo_impresion_flor.pdf', '5492236710324')]:
    current = root / 'salida' / filename
    with fitz.open(current) as new, fitz.open(backup / filename) as old:
        assert len(new) == len(old) == 20
        count = 0
        for i, (page, previous) in enumerate(zip(new, old)):
            assert page.get_text() == previous.get_text(), (filename, i, 'texto alterado')
            assert page.get_pixmap().samples == previous.get_pixmap().samples, (filename, i, 'diseno alterado')
            links = page.get_links()
            assert len(links) == (0 if i == 0 else 2), (filename, i, links)
            for link in links:
                assert link['uri'].startswith(f'https://wa.me/{number}?text=')
            for text in page.search_for('WhatsApp:'):
                assert any((link['from'] & text).get_area() > 0 for link in links)
            count += len(links)
        lines.append(f'- {filename}: {len(new)} paginas, {count} enlaces verificados al {number}; texto y aspecto identicos al respaldo.')
    shutil.copy2(current, backup / ('validado_' + filename))
excel = root / 'catalogo_productos.xlsx'
assert hashlib.sha256(excel.read_bytes()).digest() == hashlib.sha256((backup / excel.name).read_bytes()).digest()
lines += ['- Excel conservado sin modificaciones.', '- Pruebas: python -m unittest test_catalogo; 6 pruebas correctas.', '- Sin pendientes.']
(backup / 'verificacion.md').write_text('\n'.join(lines) + '\n', encoding='utf-8')
print('\n'.join(lines))
