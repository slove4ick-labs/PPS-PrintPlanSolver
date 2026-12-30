"""v3.9.6: витягає шрифти Noto з вбудованого набору MuPDF у templates/fonts.

Запуск (потрібен лише тут): ``pip install pymupdf fonttools`` → ``python tools/extract_noto_fonts.py``.
* Noto Serif Devanagari / Bengali / Tamil / Telugu / Thai — як є (OTF/CFF; для HarfBuzz-шейпінгу, engine/shaping.py).
* Noto Naskh Arabic — переводиться з OTF/CFF у TrueType (ReportLab не читає CFF): templates/fonts/NotoNaskhArabic-Regular.ttf
  (потрібен для урду: у DejaVu Sans немає ہ ۂ ے ۔ та їхніх форм представлення).
Ліцензія — SIL OFL 1.1 (NotoSerifIndicThai-LICENSE.txt). PyMuPDF НЕ входить до requirements.txt.
"""
from io import BytesIO
from pathlib import Path

SCRIPTS = {9: 'NotoSerifDevanagari', 10: 'NotoSerifBengali', 14: 'NotoSerifTamil', 15: 'NotoSerifTelugu', 19: 'NotoSerifThai'}
PROBE = {9: 'मराठी', 10: 'বাংলা', 14: 'தமிழ்', 15: 'తెలుగు', 19: 'ไทย', 6: 'اردو ہے'}


def otf_to_ttf(data):
    from fontTools.ttLib import TTFont, newTable
    from fontTools.pens.cu2quPen import Cu2QuPen
    from fontTools.pens.ttGlyphPen import TTGlyphPen
    font = TTFont(BytesIO(data))
    gs = font.getGlyphSet()
    order = font.getGlyphOrder()
    glyf = newTable('glyf')
    glyf.glyphOrder = order
    glyf.glyphs = {}
    for name in order:
        pen = TTGlyphPen(gs)
        gs[name].draw(Cu2QuPen(pen, 1.0, reverse_direction=True))
        glyf.glyphs[name] = pen.glyph()
    font['loca'] = newTable('loca')
    font['glyf'] = glyf
    del font['CFF ']
    if 'VORG' in font:
        del font['VORG']
    font['maxp'] = maxp = newTable('maxp')
    maxp.tableVersion = 0x00010000
    for attr in ('maxZones', 'maxTwilightPoints', 'maxStorage', 'maxFunctionDefs', 'maxInstructionDefs', 'maxStackElements',
                 'maxSizeOfInstructions', 'maxComponentElements'):
        setattr(maxp, attr, 0)
    maxp.maxZones = 1
    maxp.numGlyphs = len(order)
    font['head'].glyphDataFormat = 0
    font['post'].formatType = 2.0
    font['post'].extraNames = []
    font['post'].mapping = {}
    font['post'].glyphOrder = order
    font.sfntVersion = '\x00\x01\x00\x00'
    out = BytesIO()
    font.save(out)
    return out.getvalue()


def main():
    import pymupdf
    out = Path(__file__).resolve().parents[1] / 'templates' / 'fonts'
    for script, name in SCRIPTS.items():
        font = pymupdf.Font(script=script)
        if not all(font.has_glyph(ord(c)) for c in PROBE[script]):
            raise SystemExit(f'{name}: шрифт MuPDF не покриває {PROBE[script]}')
        (out / f'{name}-Regular.otf').write_bytes(font.buffer)
        print(f'{name}-Regular.otf', len(font.buffer), 'байт —', font.name)
    naskh = pymupdf.Font(script=6)
    if not all(naskh.has_glyph(ord(c)) for c in PROBE[6] if c != ' '):
        raise SystemExit('Noto Naskh Arabic: немає гліфів урду')
    ttf = otf_to_ttf(naskh.buffer)
    (out / 'NotoNaskhArabic-Regular.ttf').write_bytes(ttf)
    print('NotoNaskhArabic-Regular.ttf', len(ttf), 'байт —', naskh.name)


if __name__ == '__main__':
    main()
