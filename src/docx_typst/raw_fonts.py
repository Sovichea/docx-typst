"""Select a Word font for editable Typst raw content."""

from functools import lru_cache

from fontTools.ttLib import TTCollection, TTFont, TTLibError

from .font_embedding import _system_font_paths


@lru_cache(maxsize=1)
def installed_font_names() -> frozenset[str]:
    """Read installed face names, not Typst-only bundled font names."""
    names = set()

    def collect(font: TTFont) -> None:
        if "name" in font:
            names.update(value.casefold() for index in (1, 4, 16, 21)
                         if (value := font["name"].getDebugName(index)))

    for path in _system_font_paths(include_collections=True):
        try:
            if path.suffix.lower() in {".ttc", ".otc"}:
                collection = TTCollection(path, lazy=True)
                try:
                    for font in collection.fonts:
                        collect(font)
                finally:
                    collection.close()
            else:
                with TTFont(path, lazy=True) as font:
                    collect(font)
        except (OSError, TTLibError, KeyError, ValueError):
            continue
    return frozenset(names)


def resolve_raw_font(candidates: tuple[str, ...]) -> str:
    if candidates:
        installed = installed_font_names()
        for name in candidates:
            if name.casefold() in installed:
                return name
    return "Consolas"
