"""Converte as páginas exportadas diretamente pelo Excel para PNG."""
import pypdfium2 as pdf
from pathlib import Path
for f in ('painel','orc','critico'):
    if Path(f+'.pdf').exists():
        doc=pdf.PdfDocument(f+'.pdf')
        page=doc[0].render(scale=1.85, crop=(0, 161 if f!='orc' else 0, 0, 0)).to_pil()
        page.save(f+'.png')

