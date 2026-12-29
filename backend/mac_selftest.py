import json
import os
import sys
import traceback
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HINDI = 'राष्ट्रपति की शक्तियों का समालोचनात्मक परीक्षण कीजिए'

def _sample(path, hindi=False):
    from docx import Document
    d = Document()
    for n in range(1, 4):
        d.add_heading(f'विषय {n}: {HINDI}' if hindi else f'Topic {n}: Fiscal Federalism in India', 2)
        d.add_heading('संदर्भ' if hindi else 'Context', 3)
        for k in range(9):
            p = d.add_paragraph(style='List Bullet')
            p.add_run(f'बिंदु {n}.{k}: ' if hindi else f'Point {n}.{k}: ').bold = True
            p.add_run((HINDI + '। ' if hindi else 'The Finance Commission recommends devolution of taxes at ₹500 crore. ') * 3)
    d.save(path)

def _fonts(out):
    import fitz
    from . import fonts, mac
    print('  ' + fonts.summary())
    for name in ('times.ttf', 'timesbd.ttf', 'timesi.ttf', 'timesbi.ttf', 'cambriab.ttf', 'segoeuib.ttf', 'arialbd.ttf', 'ARIALNB.TTF'):
        path = mac.font_file(name)
        f = fitz.Font(fontfile=path)
        print(f"  {name:13} {path}{('' if f.has_glyph(8377) else '   (no rupee sign)')}")
    for name in ('Nirmala.ttc', 'nirmala.ttf'):
        print(f'  {name:13} {mac.font_file(name)} exists={os.path.exists(mac.font_file(name))}')

def _story(out):
    from .pipeline import weekly_mains as wm
    for hindi in (False, True):
        token = wm._HINDI.set(hindi)
        try:
            text = HINDI if hindi else 'Examine the federal structure critically. ₹500 crore'
            doc, _ = wm._story_page(f'<p><b>{text}</b></p><p>{text}</p>', 400, 300)
            doc.save(os.path.join(out, f"story_{('hi' if hindi else 'en')}.pdf"))
            assert doc[0].get_text().strip(), 'no text came out'
            print('  fonts:', sorted({f[3] for f in doc[0].get_fonts()}))
        finally:
            wm._HINDI.reset(token)

def _engine(out):
    from docx import Document
    from .pipeline import docx_tools, engine
    print('  engine:', engine.label())
    path = os.path.join(out, 'pages.docx')
    d = Document()
    for n in range(1, 4):
        d.add_paragraph(f'First line of page {n}')
        d.add_paragraph(f'Last line of page {n}')
        if n < 3:
            d.paragraphs[-1].paragraph_format.keep_with_next = False
            d.add_page_break()
    d.save(path)
    pages, total = docx_tools.pages_of_paragraphs(path, [0, 3, 6], pdf_path=os.path.join(out, 'pages.pdf'))
    assert (pages, total) == ({0: 1, 3: 2, 6: 3}, 3), f'wrong pages: {pages}, {total}'
    found, _ = docx_tools.locate_pages(path, [2, 3])
    print('  pages:', pages, 'first paragraphs:', found)

def _job(out, category, hindi):
    from . import jobs
    folder = os.path.join(out, category)
    os.makedirs(folder, exist_ok=True)
    src = os.path.join(folder, 'sample.docx')
    _sample(src, hindi)
    mod = jobs._pipeline(category)
    result = mod.process(src, folder, variant='Hindi' if hindi else 'English', progress=lambda s, p: None, cancelled=lambda: False)
    pdf = result[0] if isinstance(result, tuple) else result
    import fitz
    with fitz.open(pdf) as doc:
        assert len(doc) >= 2, 'too few pages'
        print(f'  {os.path.basename(pdf)}: {len(doc)} pages')

def _artwork(out):
    if not os.path.isfile(os.path.join(ROOT, 'assets', 'private.json')):
        print('  build without the PW artwork (added by tools/package_mac.py)')
        return
    with open(os.path.join(ROOT, 'assets', 'private.json'), encoding='utf-8') as fh:
        missing = [f for f in json.load(fh)['files'] if not os.path.isfile(os.path.join(ROOT, 'assets', f))]
    assert not missing, f'missing artwork: {missing}'

def run(args):
    out = os.path.abspath(os.path.expanduser(args[0] if args else 'docpilot_selftest'))
    os.makedirs(out, exist_ok=True)
    failed = []
    for label, fn in (('Fonts', _fonts), ('Artwork', _artwork), ('Own typesetting (weekly)', _story), ('Word file layout', _engine), ('Daily CA English', lambda o: _job(o, 'daily_ca', False)), ('Daily CA Hindi', lambda o: _job(o, 'daily_ca_hindi', True))):
        print(label, flush=True)
        try:
            fn(out)
            print('  OK', flush=True)
        except Exception:
            traceback.print_exc(file=sys.stdout)
            failed.append(label)
    print('SELFTEST', 'FAILED: ' + ', '.join(failed) if failed else 'PASSED', flush=True)
    return 1 if failed else 0
