"""Style names, bundled reference template, and `fastpylight` syntax theme builders for `mdhtml2docx`.

`STYLE_MAP` is the single source of truth for converter-emitted styles: the bundled template defines them all and the converter emits those exact names. Use `theme_ref` to write a `fastpylight` syntax theme as a standalone `.docx` for inspection or editing in Word, or `theme_styles` to build `w:style` elements directly.

```python
theme_ref("dracula", "dracula.docx")
```
"""
# - order: 2
# - title: Reference styles and themes

from importlib.resources import files
from pathlib import Path

__all__ = ['STYLE_MAP', 'style_id', 'ref_path', 'theme_styles', 'theme_ref']

STYLE_MAP = dict(  # chkstyle: ignore-node
    body='Body Text', firstpara='First Paragraph', blockquote='Quote', codeblock='Source Code', codeinline='Verbatim Char',
    h1='Title', h2='heading 1', h3='heading 2', h4='heading 3', h5='heading 4', h6='heading 5',
    compact='Compact', hyperlink='Hyperlink', list='List Paragraph', dt='Definition Term', dd='Definition',
    caption='caption', footnotetext='footnote text', footnoteref='footnote reference', table='Table Grid')

def style_id(
    name: str, # Word style display name (e.g. `'Body Text'`, `'heading 1'`)
) -> str:      # Word style ID (`'BodyText'`, `'Heading1'`)
    """Return the Word style ID for display `name` (title-cased with spaces removed).

    ```{python}
    assert style_id('Body Text') == 'BodyText' and style_id('heading 1') == 'Heading1'
    ```
    """
    return name.title().replace(' ', '')

def ref_path(): # Traversable path to the bundled default `reference.docx` template
    "Return the bundled default `reference.docx` template path."
    return files('mdhtml2docx')/'templates'/'reference.docx' 



# Word underline values for fastpylight/Lumis underline styles
_ULINE = dict(solid='single', wavy='wave', double='double', dotted='dotted', dashed='dash')

def _hx(c): return c.lstrip('#').upper()

def theme_styles(
    theme: str, # `fastpylight` theme name (e.g. `'github_light'`, `'dracula'`)
) -> list:      # `w:style` elements (`Source Code` plus one `Hl*` character style per syntax scope)
    "Build `w:style` elements for `fastpylight` `theme`, including `Source Code` and one `Hl*` character style per scope."
    from fastpylight import theme_colors
    from .wml import e
    tc = theme_colors(theme)
    nrm = tc.pop('normal', {})
    def rpr(st):
        return e.rPr(e.b() if st['bold'] else None, e.i() if st['italic'] else None,  # chkstyle: ignore-node
            e.strike() if st['strikethrough'] else None,
            e.color(val=_hx(st['fg'])) if st['fg'] else None,
            e.u(val=_ULINE[st['underline']]) if st['underline'] else None,
            e.shd(val='clear', color='auto', fill=_hx(st['bg'])) if st['bg'] else None)
    def sty(scope, st):
        name = ('hl ' + scope.replace('.', ' ')).title()
        return e.style(e.name(val=name), e.basedOn(val='DefaultParagraphFont'),
            rpr(st), type='character', customStyle=1, styleId=style_id(name))
    sc = e.style(
        e.name(val='Source Code'), e.basedOn(val='Normal'),
        e.next(val='FirstParagraph'), e.uiPriority(val=1), e.qFormat(),
        e.pPr(e.keepLines(),
            e.shd(val='clear', color='auto', fill=_hx(nrm.get('bg') or '#F5F5F5')),
            e.spacing(before=120, after=120)),
        e.rPr(e.rFonts(ascii='Consolas', hAnsi='Consolas', cs='Consolas'),
            e.color(val=_hx(nrm['fg'])) if nrm.get('fg') else None,
            e.sz(val=20), e.szCs(val=20)), type='paragraph', styleId='SourceCode')
    return [sc] + [sty(s, st) for s, st in sorted(tc.items())]

def theme_ref(
    theme: str,       # `fastpylight` theme name (e.g. `'dracula'`, `'github_light'`)
    dest: str | Path, # Destination `.docx` path
):                    # `dest` path after saving
    "Write a minimal, Word-openable reference `.docx` at `dest` carrying only `theme`'s syntax styles."
    from oxml import Document
    from .wml import e
    document = Document.new()
    document.main.replace(e.document(e.body(e.p())).bytes())
    document.part('StyleDefinitionsPart', create=True).replace(e.styles(*theme_styles(theme)).bytes())
    document.save(dest)
    return dest
