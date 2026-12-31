"""Optional syntax tokenization for code blocks via `fastpylight`.

When `fastpylight` is absent or the language is unknown, `segments` returns `None` so callers fall back to plain runs. Colors live in the reference document's `Hl*` character styles (`mdhtml2docx.styles.theme_styles`).
"""
# - order: 3
# - title: Syntax tokenization

# theme_colors is probed too: a fastpylight missing either is treated as absent, not half-working
try: from fastpylight import segments as _segments, theme_colors  # chkstyle: ignore
except ImportError: _segments = None

__all__ = ['segments']

def segments(
    code: str,      # Source code text to tokenize
    lang: str | None, # Language identifier (e.g. `'python'`, `'rust'`)
) -> list[tuple[str, str | None]] | None: # `(text, scope)` pairs, or `None` when `fastpylight` or `lang` is unavailable
    """Split `code` into `(text, scope)` pairs using `fastpylight`, or `None` when unavailable.

    ```{python}
    segs = segments('x = 1', 'python')
    assert segs is None or ''.join(t for t, _ in segs) == 'x = 1'
    ```
    """
    if _segments is None or not lang: return None
    try: return _segments(code, lang)
    except ValueError: return None
