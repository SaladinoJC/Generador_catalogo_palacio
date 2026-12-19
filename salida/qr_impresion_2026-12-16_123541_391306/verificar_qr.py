from pathlib import Path
from datetime import datetime
import hashlib
import shutil
import json
import pymupdf
import numpy as np
import zxingcpp
import generar_catalogo as c
from actualizar_precios import stage_pdf

out=c.BASE/'salida'/('qr_impresion_'+datetime.now().strftime('%Y-%m-%d_%H%M%S_%f'))
out.mkdir()
shutil.copy2(c.EXCEL,out/'catalogo_productos_respaldo.xlsx')
digest=hashlib.sha256(c.EXCEL.read_bytes()).hexdigest()
digital={name:hashlib.sha256((c.BASE/'salida'/name).read_bytes()).hexdigest() for name in ('catalogo.pdf','catalogo_flor.pdf')}
products=c.load_products()
batches=c.product_batches(products,6)
report={'productos':len(products),'sin_qr':[{'sku':p['sku'],'producto':p['name']} for p in products if not c.product_qr_url(p)],'pdfs':{}}

for name,flor in [('catalogo_impresion.pdf',False),('catalogo_impresion_flor.pdf',True)]:
    dest=c.BASE/'salida'/name
    if dest.exists(): shutil.copy2(dest,out/(dest.stem+'_antes.pdf'))
    stage_pdf(c.EXCEL,out/name,print_version=True,flor=flor)
    decoded=0
    with pymupdf.open(out/name) as doc:
        for page_index,batch in enumerate(batches,1):
            page=doc[page_index]
            assert page.get_text().count('Ver producto en la web')==sum(bool(c.product_qr_url(p)) for p in batch)
            if batch[0]['custom']: continue
            for i,p in enumerate(batch):
                if not c.product_qr_url(p): continue
                row,col=divmod(i,2)
                x=20+col*283+160.5
                y=c.H-108-(row+1)*222-row*12+17
                rect=pymupdf.Rect(x,c.H-y-72,x+72,c.H-y)
                pix=page.get_pixmap(matrix=pymupdf.Matrix(300/72,300/72),clip=rect,colorspace=pymupdf.csRGB)
                arr=np.frombuffer(pix.samples,dtype=np.uint8).reshape(pix.height,pix.width,3)
                barcode=zxingcpp.read_barcode(arr)
                result=barcode.text if barcode else ''
                if result != p['url']:
                    pix.save(str(out/('qr_error_'+p['sku']+'.png')))
                    raise ValueError('QR no legible o incorrecto: '+p['sku']+' '+repr(result))
                decoded+=1
        doc[1].get_pixmap(matrix=pymupdf.Matrix(1.4,1.4)).save(str(out/(Path(name).stem+'_revision.png')))
    report['pdfs'][name]={'paginas':20,'qr_decodificados':decoded}
    print(name,decoded,'QR verificados',flush=True)
assert hashlib.sha256(c.EXCEL.read_bytes()).hexdigest()==digest
for name,h in digital.items(): assert hashlib.sha256((c.BASE/'salida'/name).read_bytes()).hexdigest()==h
for name in report['pdfs']: shutil.copy2(out/name,c.BASE/'salida'/name)
report['excel_sin_cambios']=True
report['digitales_sin_cambios']=True
(out/'validacion.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
print(out,flush=True)
