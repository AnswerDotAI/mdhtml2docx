"""Optional syntax tokenization for code blocks via `fastpylight`.

When `fastpylight` is absent or the language is unknown, `segments` returns `None` so callers fall back to plain runs. Colors live in the reference document's `Hl*` character styles (`mdhtml2docx.styles.theme_styles`).
"""
# - order: 3
# - title: Syntax tokenization

# theme_colors is probed too: a pre-theme_colors fastpylight is treated as absent, not half-working
try: from fastpylight import tokenize, theme_colors  # chkstyle: ignore
except ImportError: tokenize = None

__all__ = ['segments']

def segments(
    code: str,      # Source code text to tokenize
    lang: str | None, # Language identifier (e.g. `'python'`, `'rust'`)
) -> list[tuple[str, str | None]] | None: # `(text, scope)` pairs, or `None` when `fastpylight` or `lang` is unavailable
    """Split `code` into `(text, scope)` pairs using `fastpylight` byte-offset tokens, or `None` when unavailable.

    ```{python}
    segs = segments('x = 1', 'python')
    assert segs is None or ''.join(t for t, _ in segs) == 'x = 1'
    ```
    """
    if tokenize is None or not lang: return None
    try: toks = tokenize(code, lang)
    except ValueError: return None
    b = code.encode()
    out, pos = [], 0
    def emit(s, e, scope=None):
        if e > s: out.append((b[s:e].decode(), scope))
    for s, e, scope in toks:
        emit(pos, s)
        emit(s, e, scope)
        pos = e
    emit(pos, len(b))
    return out
