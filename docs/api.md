---
title: API
description: Convert MDHTML documents to styled Word docx files with live cross-references
module: mdhtml2docx
---

`mdhtml2docx` converts `mdhtml` semantic `Document` objects or symbolic MDHTML strings into styled `.docx` files backed by `oxml`. Headings, body text, quotes, code, captions, tables, and footnotes use named Word styles rather than inline formatting, and cross-references emit live Word `REF` and `SEQ` fields.

Examples below also import `parse_md` from `mdhtml` to parse Markdown input, and `theme_ref` from the `mdhtml2docx.styles` submodule (not re-exported at the top level):

```python
from mdhtml import parse_md
from mdhtml2docx.styles import theme_ref
```

## Converting documents

Pass a parsed `mdhtml.Document` (or raw MDHTML string) and a destination path to `mdhtml2docx`. The function returns a list of conversion warning strings.

```python
doc = parse_md("# Overview\n\nSee [@sec-details].\n\n## Details {#sec-details}\n\nReady.")
warnings = mdhtml2docx(doc, "out.docx")
```

Pass `reference` as a `.docx` path, a `fastpylight` theme name, or a list of both: the first entry supplies page setup, fonts, and base styles, and later entries overlay matching styles. The default is the built-in template layered with `'github_light'`.

{{< doc mdhtml2docx >}}

## Reference styles and themes

Use `theme_ref` to write a `fastpylight` syntax theme as a standalone `.docx` for inspection or editing in Word, or `theme_styles` to construct the `w:style` elements directly.

```python
theme_ref("dracula", "dracula.docx")
```

{{< doc mdhtml2docx.styles.theme_ref >}}

{{< doc mdhtml2docx.styles.theme_styles >}}

{{< doc mdhtml2docx.styles.ref_path >}}

{{< doc mdhtml2docx.styles.style_id >}}

## Helpers

Low-level tokenization and WordprocessingML helpers used by the converter.

{{< doc mdhtml2docx.hilite.segments >}}

{{< doc mdhtml2docx.wml.E >}}

{{< doc mdhtml2docx.wml.e >}}

{{< doc mdhtml2docx.wml.twips >}}

{{< doc mdhtml2docx.wml.parse_tracks >}}
