"""v3.9.6: шейпінг комплексних писемностей для PDF (деванагарі, бенгалі, телугу, тамільська, тайська).

ReportLab малює текст посимвольно й не виконує OpenType-шейпінг (лігатури/кон'юнкти, переставлення матр, GPOS-позиціювання
знаків), тому для таких писемностей текст спершу шейпиться HarfBuzz (пакет uharfbuzz), а результат — послідовність
(glyph id, advance, x/y-зсув) — переноситься в похідний TrueType-шрифт: кожна унікальна четвірка стає окремим гліфом із
контуром базового гліфа, зміщеним на (x, y), і advance із HarfBuzz; гліфи відображаються на кодові точки Private Use Area.
ReportLab просто підставляє ці символи один за одним — візуально результат збігається з виходом HarfBuzz.

Обмеження: текст у PDF «візуальний» (копіювання/пошук дають символи PUA), жирне накреслення відсутнє (використовується
звичайне). Шрифти — Noto Serif (SIL OFL 1.1), лежать у templates/fonts; базові OTF (CFF) ReportLab напряму не читає,
тому похідний шрифт будується в пам'яті під час експорту.
"""
from io import BytesIO
from pathlib import Path

PUA_START = 0xE000
PUA_END = 0xF8FF


class ShapingUnavailable(RuntimeError):
    """Немає uharfbuzz/fontTools або базового шрифту — PDF створюється англійськими підписами."""


def _import_deps():
    try:
        import uharfbuzz as hb
        from fontTools.ttLib import TTFont
        from fontTools.fontBuilder import FontBuilder
        from fontTools.pens.cu2quPen import Cu2QuPen
        from fontTools.pens.transformPen import TransformPen
        from fontTools.pens.ttGlyphPen import TTGlyphPen
    except ImportError as exc:
        raise ShapingUnavailable(f"PDF shaping needs the packages uharfbuzz and fonttools: {exc}") from exc
    return hb, TTFont, FontBuilder, Cu2QuPen, TransformPen, TTGlyphPen


class ShapedFont:
    """Базовий OpenType-шрифт + HarfBuzz-шейпер; накопичує потрібні гліфи й будує похідний TTF (``build_ttf``)."""

    def __init__(self, path, language=None):
        hb, TTFont, *_ = _import_deps()
        self.path = Path(path)
        if not self.path.is_file():
            raise ShapingUnavailable(f"PDF shaping font is missing: {self.path}")
        self._hb = hb
        data = self.path.read_bytes()
        self._tt = TTFont(BytesIO(data), lazy=False)
        self.upem = int(self._tt['head'].unitsPerEm)
        self.cmap = set(self._tt.getBestCmap())
        self.order = self._tt.getGlyphOrder()
        self._face = hb.Face(hb.Blob(data))
        self._font = hb.Font(self._face)
        self.language = language
        hhea = self._tt['hhea']
        self.ascent, self.descent = int(hhea.ascent), int(hhea.descent)
        space = self._tt.getBestCmap().get(0x20)
        self.space_advance = self._tt['hmtx'][space][0] if space else self.upem // 4
        self._variants = {}            # (gid, advance, x_offset, y_offset) → код PUA
        self._codes = []

    def covers(self, char):
        return ord(char) in self.cmap

    def shape_word(self, word):
        """Слово (без пробілів) → рядок із символів PUA похідного шрифту (по одному на гліф)."""
        hb = self._hb
        buf = hb.Buffer()
        buf.add_str(word)
        buf.guess_segment_properties()
        if self.language:
            buf.language = self.language
        hb.shape(self._font, buf, {})
        out = []
        for info, pos in zip(buf.glyph_infos, buf.glyph_positions):
            key = (int(info.codepoint), int(pos.x_advance), int(pos.x_offset), int(pos.y_offset))
            code = self._variants.get(key)
            if code is None:
                code = PUA_START + len(self._codes)
                if code > PUA_END:
                    raise ValueError("PDF fonts for shaping does not cover: too many distinct glyph variants")
                self._variants[key] = code
                self._codes.append(key)
            out.append(chr(code))
        return ''.join(out)

    def shape(self, text):
        """Текст із пробілами → рядок PUA + звичайні пробіли (перенос рядків лишається за пробілами)."""
        return ' '.join(self.shape_word(w) if w else '' for w in text.split(' '))

    def build_ttf(self, family='PPSShaped'):
        """Похідний TrueType-шрифт (bytes) з усіма накопиченими гліфами. ``family`` має бути унікальним у процесі
        (ReportLab кешує вбудовані шрифти за іменем гарнітури)."""
        _, _, FontBuilder, Cu2QuPen, TransformPen, TTGlyphPen = _import_deps()
        glyph_set = self._tt.getGlyphSet()
        names = ['.notdef', 'space']
        cmap = {0x20: 'space'}
        glyphs, metrics = {}, {}
        empty = TTGlyphPen(None).glyph()
        glyphs['.notdef'] = empty
        metrics['.notdef'] = (self.upem // 2, 0)
        glyphs['space'] = empty
        metrics['space'] = (int(self.space_advance), 0)
        for i, (gid, adv, xoff, yoff) in enumerate(self._codes):
            name = f'u{PUA_START + i:04X}'
            gname = self.order[gid]
            tt_pen = TTGlyphPen(None)
            glyph_set[gname].draw(TransformPen(Cu2QuPen(tt_pen, 1.0, reverse_direction=True), (1, 0, 0, 1, xoff, yoff)))
            glyph = tt_pen.glyph()
            lsb = 0
            if glyph.numberOfContours:
                glyph.recalcBounds(None)
                lsb = int(glyph.xMin)
            names.append(name)
            cmap[PUA_START + i] = name
            glyphs[name] = glyph
            metrics[name] = (max(int(adv), 0), lsb)
        fb = FontBuilder(self.upem, isTTF=True)
        fb.setupGlyphOrder(names)
        fb.setupCharacterMap(cmap)
        fb.setupGlyf(glyphs)
        fb.setupHorizontalMetrics(metrics)
        fb.setupHorizontalHeader(ascent=self.ascent, descent=self.descent)
        fb.setupNameTable({'familyName': family, 'styleName': 'Regular'})
        fb.setupOS2(sTypoAscender=self.ascent, sTypoDescender=self.descent, usWinAscent=max(self.ascent, 1),
                    usWinDescent=abs(self.descent))
        fb.setupPost()
        buf = BytesIO()
        fb.save(buf)
        return buf.getvalue()


SELF_TEST_TEXT = {
    'NotoSerifDevanagari-Regular.otf': ('hi', 'फ़ॉइल क्षत्रिय'),
    'NotoSerifBengali-Regular.otf': ('bn', 'ফয়েল ক্ষত্রিয়'),
    'NotoSerifTelugu-Regular.otf': ('te', 'ఫాయిల్ క్షత్రియ'),
    'NotoSerifTamil-Regular.otf': ('ta', 'ஃபாயில் ஸ்ரீ'),
    'NotoSerifThai-Regular.otf': ('th', 'ฟอยล์ น้ำ'),
}


def self_test(fonts_dir):
    """(ok, текст): шейпінг + побудова похідного TTF для кожного шрифту; працює і в зібраному EXE (--check-pdf-shaping)."""
    from io import BytesIO
    from reportlab.pdfbase.ttfonts import TTFont as RLFont
    lines, ok = [], True
    for i, (name, (lang, text)) in enumerate(SELF_TEST_TEXT.items()):
        try:
            sf = ShapedFont(Path(fonts_dir) / name, language=lang)
            shaped = sf.shape(text)
            data = sf.build_ttf(f'PPSSelfTest{i}')
            RLFont(f'PPS-selftest-{i}', BytesIO(data))
            lines.append(f'OK   {name}: {len(text)} символів → {len(shaped)} гліфів, TTF {len(data)} байт')
        except Exception as exc:  # noqa: BLE001
            ok = False
            lines.append(f'FAIL {name}: {type(exc).__name__}: {exc}')
    return ok, '\n'.join(lines)
