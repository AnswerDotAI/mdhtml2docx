# Development

## Input and output trees

`mdhtml2docx` consumes the native mdhtml `Document` API. `import_mdhtml` accepts a document or imports symbolic MDHTML through the shared HTML5 importer. `Document.prepare()` returns a prepared document and a `ReferenceIndex`. The converter reads `index.blocks(document)` and `index.footnotes(document)` with validated target kinds, variants, prefixes and group separators for live Word fields. It performs no HTML grouping, raw-data decoding, target discovery or reference-token parsing.

Use `oxml.e` for WordprocessingML and configured `oxml.E` factories for math and custom namespaces. Generated blocks remain detached `oxml.XML` expressions until assembly. Table cells end with paragraphs, and footnote blocks include their reference marks. Parsed raw payloads and reference elements become namespace-preserving snapshots when inserted into expressions.

Reference styles, numbering, and settings stay in the package's cached live trees; `Document.save()` flushes their edits. Only generated parts are replaced with new bytes. `oxml.Document` owns content types, relationships, and atomic saving. Keeping the semantic input and XML output types distinct prevents XML rules from leaking into mdhtml handling.

Construction uses keyword attributes: `e.tcW(type='dxa', w=width)` qualifies both names with `w`. Cross-prefix attributes use `r__id` or `xml__space`; copied literal attribute mappings use `attrs_`. Namespace bindings belong to factories, not parent expressions. Run properties are built incrementally by calling a detached expression, such as `props(e.b(), e.bCs())`; an empty properties container is omitted. Calling a live parent, such as `root(e.num(...))`, attaches an expression in schema order and returns its live child. Word-specific content rules remain in the exporter: table cells end with paragraphs and footnotes receive reference marks. Explicit text positions use `parent(expression, index=n)`, counting all XML child nodes, including comments and whitespace. No lxml-compatible tree facade is used.

Generated document and footnote roots explicitly declare the `NS` vocabulary through `_partxml`. Pandoc drops images when their drawing namespaces are declared only on the nested drawing, even though that XML is namespace-valid. Preserve these root declarations when changing construction.

Resolve existing styles, numbering, settings, and footnotes through their relationships. Add internal targets before their relationships and use returned IDs, scoped to the main document or footnotes. New part names must avoid reference names case-insensitively. Style/numbering ID remapping, layout, fields, and all conversion policy remain here rather than in `oxml`. Theme reference generation uses the same package API.

`doc.numbering.insert` assigns a fresh identifier in the document's numbering part and inserts entries in schema order. IDs compare numerically: 01 and 1 are the same list. Each XML contributor maps its original abstract IDs to the new ones before inserting its instances, then maps its original instance IDs before adopting its styles. The exporter creates bullet, ordered and heading definitions only when used. A new list shares the relevant definition but has its own start override, independent of earlier lists. In a list item, `plain` is the text beside the marker. Each item starts with a list paragraph carrying its number or bullet and any checkbox. Leading prose shares that paragraph. A leading equation, table or nested list follows the marker on a separate line. Continuation paragraphs are indented.

Bound controls retain the exporter's fixed datastore ID for reproducible builds. The converter supplies the field inventory to `Document.set_custom_xml()`; `oxml` owns the datastore properties, part names, and relationships. When a generated reference already contains that datastore, replace its field inventory rather than creating a second store with the same ID; unrelated custom XML stores are preserved.

The shared importer groups body-level phrasing runs into paragraphs. Explicit and implicit prose share first-paragraph styling and quote indentation. Definition descriptions and table cells use the same block walker. Ordered table entries preserve rows and operations without a second marker inventory. Field construction marks the document for field updates on open. Operation arguments remain inert. The converter parses already-decoded raw docx text as WordprocessingML.

## Tests

The `dev` extra includes lxml and pytest. The suite also uses Pandoc, fastcore, Pillow, and fastpylight from the development environment. Install the workspace after dependency or package-name changes, then run:

```bash
pytest -q
```

The default suite exercises a rich publication, numbered agreements and captions, semantic HTML/raw recovery, reference composition and reuse, and template lifecycles. These stories need only installed dependencies, not the sibling `mdhtml` sample checkout. Each conversion checks archive CRCs, `oxml.Document.validate()` (including the ECMA/MS-DOCX XSD checks now owned by `oxml`), and referenced styles. Pandoc's independent docx reader checks recovered content. Direct XML checks retain numbering bindings and restarts, footnote structure, renamed reference parts, relationship scopes, media collisions, and untouched reference content. Keep schema validation and independent Pandoc round trips. Input MDHTML fixtures should use ordinary HTML serialization rather than XHTML spellings.

The no-lxml test checks only the dependency boundary: a minimal conversion in a fresh interpreter with lxml imports blocked. Feature behavior belongs in the normal converter tests, not a second suite embedded in a subprocess. `tools/createref.py` remains a development-only lxml user and requires the dev extra; it is not part of conversion.

Regenerate the bundled reference with `python tools/createref.py` using `_data/empty.docx` as the seed. The generator sorts the seed's style and section-property children into schema order with oxml's `reorder()` and validates the resulting styles as well as the main document. Authored and theme styles emit their properties in schema order directly; conversion does not repair reference styles.


Prefer `doc.styles[id]`, `doc.numbering[id]`, typed `elements(...)` traversal, and attribute properties for test lookups. Use unpacking to assert exactly one match and `tree.count(cls)` for general counts. Keep independent XML checks where the assertion is about exact structure, ordering, or preservation rather than a scalar value.

## Live Word checks

`tools/check_docx.py` is a development-only tool, not part of the installed converter. It requires a separately installed `macscript` checkout and Microsoft Word on macOS; neither is a dependency of this package.

From this checkout, with the file in a folder Word can access:

```python
from tools.check_docx import check_docx

status, details = check_docx('_data/example.docx')
```

The checker runs `oxml.Document.validate()` before opening the file in Word. It returns `invalid` with validation errors, `clean` with body text, `recovered` with the repaired copy's text, or `corrupt` with dialog messages. It closes the document it opened. Word helpers and the bundled scripting dictionary now live in `macscript.word`; generic vocabulary exploration lives in `macscript.asvocab`.

## Table pagination

Table rows stay on one page by default. A row that does not fit in the remaining space moves to the next page. Tables can span pages. Rows taller than a page can still split.

Add `{: keep-rows=false}` directly below a Markdown table to allow its rows to split. `{: keep-rows=true}` explicitly selects the default. The converter writes Word's `cantSplit` setting on each row. The false override disables that setting even when a table style enables it.

`cantSplit` uses `on`/`off`, the spellings accepted by the SDK's `OnOffOnlyValues` type. The reference generator also normalizes numeric `bidiVisual` values in the seed's header and footer to these spellings.
