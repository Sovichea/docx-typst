from struct import pack_into
from types import SimpleNamespace

from docx_typst import font_embedding, text_bounds


class _Face:
    def __init__(self, legacy, typographic, *, asc, desc, gap, style=0):
        self.names = {1: legacy, 16: typographic}
        self.data = bytearray(54)
        pack_into(">H", self.data, 18, 1000)
        pack_into(">H", self.data, 44, style)
        self.tables = {
            "name": SimpleNamespace(getDebugName=self.names.get),
            "OS/2": SimpleNamespace(usWinAscent=asc, usWinDescent=desc),
            "hhea": SimpleNamespace(ascent=asc, descent=-desc, lineGap=gap),
        }

    def __enter__(self):
        return self

    def __exit__(self, *_):
        return False

    def __contains__(self, k):
        return k in self.tables

    def __getitem__(self, k):
        return self.tables[k]

    def getTableData(self, k):
        assert k == "head"
        return self.data


def test_resolved_face_precedes_shared_typographic_family(monkeypatch, tmp_path):
    from fontTools import ttLib

    sources = {
        tmp_path / "regular.ttf": _Face("Test Sans", "Test Sans", asc=900, desc=210, gap=35),
        tmp_path / "narrow.ttf": _Face("Test Sans Narrow", "Test Sans", asc=940, desc=210, gap=21),
        tmp_path / "other.ttf": _Face("Named Regular", "Alias Only", asc=850, desc=200, gap=15),
    }
    monkeypatch.setattr(font_embedding, "_system_font_paths", lambda: iter(sources))
    monkeypatch.setattr(ttLib, "TTFont", lambda path, **_: sources[path])
    text_bounds._installed_line_metrics.cache_clear()
    try:
        assert text_bounds.word_table_line_metrics("Test Sans") == (0.9, 0.21)
        assert text_bounds.word_table_line_gap("Test Sans") == 0.035
        assert text_bounds.word_table_line_metrics("Test Sans Narrow") == (0.94, 0.21)
        assert text_bounds.word_table_line_metrics("Alias Only") == (0.85, 0.2)
    finally:
        text_bounds._installed_line_metrics.cache_clear()
