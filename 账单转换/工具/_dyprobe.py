# -*- coding: utf-8 -*-
import sys, os, glob, traceback
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
log = []
try:
    import fitz
    log.append('fitz ok ' + str(fitz.__doc__)[:20])
    pdfs = sorted(glob.glob('dy_*.pdf'))
    log.append('pdfs ' + str(pdfs))
    for f in pdfs:
        d = fitz.open(f)
        log.append('%s pages=%d' % (f, d.page_count))
        for pno in range(d.page_count):
            pg = d[pno]
            pix = pg.get_pixmap(dpi=150)
            out = '清单/_dy_img/' + f[:-4] + ('_p%02d.png' % (pno + 1))
            pix.save(out)
            log.append('saved ' + out + ' ' + str(os.path.getsize(out)))
        d.close()
    log.append('OK')
except Exception:
    log.append(traceback.format_exc())
open('清单/_dy_img/_info.txt', 'w', encoding='utf-8').write('\n'.join(log) + '\n')
print('\n'.join(log))
