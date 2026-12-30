r"""Convert `mdhtml` semantic `Document` objects or symbolic MDHTML strings to styled Word `.docx` files.

Headings, body text, quotes, code, captions, tables, and footnotes use named Word styles backed by `oxml`, and cross-references emit live Word `REF` and `SEQ` fields. Pass `reference` as a `.docx` path, a `fastpylight` theme name, or a list of both: the first entry supplies page setup, fonts, and base styles, and later entries overlay matching styles (defaulting to the built-in template layered with `'github_light'`).

```python
from mdhtml import parse_md

doc = parse_md("# Overview\n\nSee [@sec-details].\n\n## Details {#sec-details}\n\nReady.")
warnings = mdhtml2docx(doc, "out.docx")
```
"""
# - order: 1
# - title: Converting documents
import re
from pathlib import Path
from mdhtml.export import BlockRenderer, import_mdhtml, image_source
from oxml import Document, Tree, bookmark_name, emu, field, w
from .styles import STYLE_MAP, theme_styles
from .styles import ref_path as _refpath
from .wml import *
from .hilite import segments, tokenize

__all__ = ['mdhtml2docx', 'mustache_fields']

m = E('m', attr_ns='m')
# Pandoc reads drawing prefixes from part roots, not just their local XML scope.
_partxml = E('w', attr_ns='w', ns=NS)

def _classes(node): return node['attrs'].get('class', '').split()

_paragraphs = 'paragraph', 'image_block', 'plain'


def _reference(reference):
    "Return the base document (`None` for the bundled template) and the style contributors in merge order."
    if isinstance(reference, (list, tuple)): return reference[0], reference[1:]
    if reference is None: return None, ['github_light'] if tokenize else []
    if isinstance(reference, str) and tokenize:
        from fastpylight import themes
        if reference in themes(): return None, [reference]
    return reference, []


class Converter(BlockRenderer):
    def __init__(self, reference, base, tmpl):
        self.tmpl = tmpl
        template, contributors = _reference(reference)
        self.doc = Document.open(template or _refpath())
        self._source = self.doc.main
        self.base = Path(base or '.')
        self.warnings = []
        self.bq = 0          # blockquote nesting depth
        self._bkid = 0       # bookmark id counter
        self.numbering, self.list_defs = self.doc.numbering, {}
        self.fnids = {}      # footnote label -> Footnote
        self.stubs = {}      # undefined custom-style name -> (kind, styleId)
        self.first = True    # next body paragraph is a 'First Paragraph' (doc start; reset after FIRST_AFTER blocks)
        self._bknames = {}   # (target id, part) -> Word-legal bookmark name
        self.has_fields = False
        self.has_controls = False
        self.bound = {}      # distinct bound-control names, in first-appearance order
        self.figure_alt = None
        self.sectpr = self._source.xml.root.child(w.Body).child(w.SectionProperties)
        pg, mar = self.sectpr.child(w.PageSize), self.sectpr.child(w.PageMargin)
        self.content_w = int(pg.width) - int(mar.left) - int(mar.right)
        self._load_styles(contributors)

    def _load_styles(self, contributors):
        "Merge contributors in order before looking up style IDs. A contributor can replace a style from the base document."
        styles = self.doc.part('StyleDefinitionsPart')
        if styles is None: raise ValueError('reference doc lacks a styles relationship')
        self.styles = styles.xml
        for ref in contributors: self._merge_styles(ref)
        self.refstyles = {s.child(w.StyleName).val.lower(): s.style_id for s in self.styles.elements(w.Style)}
        if missing := [n for n in STYLE_MAP.values() if n.lower() not in self.refstyles]:
            raise ValueError(f'reference doc lacks dialect styles (map/template drift?): {missing}')
        self.style_ids = {key:self.refstyles[name.lower()] for key,name in STYLE_MAP.items()}
        self.hlstyles = {n.removeprefix('hl ').replace(' ', '.'): sid for n, sid in self.refstyles.items() if n.startswith('hl ')}

    def _merge_styles(self, ref):
        "Merge a contributor's w:style elements, later-wins on style id or name"
        def keys(e):
            nm = e.child(w.StyleName)
            return {(e.style_id or '').lower(), '' if nm is None else nm.val.lower()} - {''}
        if str(ref).endswith('.docx'):
            styles = Document.open(ref).part('StyleDefinitionsPart')
            if styles is None: raise ValueError(f'style contributor lacks a styles relationship: {ref}')
            tree = styles.xml
        elif str(ref).endswith('.xml'): tree = self._xml_contrib(ref)
        else: tree = Tree(e.styles(theme_styles(ref)))
        existing = {key: s for s in self.styles.elements(w.Style) for key in keys(s)}
        for s in tree.elements(w.Style):
            ks = keys(s)
            old_styles = {existing[k].node_id: existing[k] for k in ks if k in existing}
            for old in old_styles.values():
                for key in keys(old): existing.pop(key, None)
                old.delete()
            copied = s.copy_to(self.styles.root)
            for key in ks: existing[key] = copied

    def _xml_contrib(self, ref):
        "Insert this contributor's definitions first, then remap its list and style references."
        tree = Tree(Path(ref).read_bytes())
        entries = tree.root.children
        for tag in ('abstractNum', 'num'):
            attr = f'{tag}Id'
            mapping = {int(n.attribute(W, attr)): str(self.numbering.insert(n)) for n in entries if n.qname == (W, tag)}
            for n in tree.elements():
                if n.qname == (W, attr) and (val := int(n.attribute(W, 'val'))) in mapping: n.set_attribute(W, 'val', mapping[val])
        return tree

    def hlsid(self, scope):
        "Hl* style id for a dotted scope: exact, else progressively shorter prefixes (tree-sitter resolution)"
        while scope:
            if sid := self.hlstyles.get(scope): return sid
            scope = scope.rpartition('.')[0]

    def warn(self, msg): self.warnings.append(msg)

    # ---- inline level -------------------------------------------------------
    def rpr(self, fmt):
        "w:rPr for a formatting context dict, in CT_RPr child order; None if empty"
        props = e.rPr()
        if s := fmt.get('rstyle'): props(e.rStyle(val=s))
        if fmt.get('b'): props(e.b(), e.bCs())
        if fmt.get('i'): props(e.i(), e.iCs())
        if fmt.get('strike'): props(e.strike())
        if fmt.get('mark'): props(e.highlight(val='yellow'))
        if fmt.get('u'): props(e.u(val='single'))
        if v := fmt.get('vert'): props(e.vertAlign(val=v))
        return props if props.children else None

    def text_runs(self, text, fmt):
        "Runs for a text node; newlines collapse to spaces (pre-context text never comes here)"
        text = re.sub(r'\s+', ' ', text)
        if not text: return []
        t = e.t(text, xml__space='preserve' if text != text.strip() else None)
        return [e.r(self.rpr(fmt), t)]

    def field(self, instr, text, fmt):
        "A simple Word field with cached text; every field requests an update on open."
        self.has_fields = True
        return field(instr, text, self.rpr(fmt))

    def link(self, href, label, fmt):
        fmt = fmt | {'rstyle': self.style_ids['hyperlink']}
        runs = self.text_runs(label, fmt) if isinstance(label, str) else self.runs(label, fmt)
        if href.startswith('#'): return [e.hyperlink(runs, anchor=self.bkname(href[1:]))]
        return [self.doc.hyperlinks.link(href, runs, part_uri=self._source.uri)]

    REFSWITCH = dict(full=r'\w', rel=r'\r', leaf=r'\n', text='')

    def bkname(self, id, part=''):
        "Reserve a target or generated part name, including before its definition."
        key = id, part
        if key in self._bknames: return self._bknames[key]
        stem = self.bkname(id) if part else bookmark_name(id)
        suffix = {'number':'_n', 'text':'_t', '':''}[part]
        i = 0
        while (nm := stem[:40-len(suffix)] + suffix) in self._bknames.values():
            suffix = f'_{i}' if i else '_'
            i += 1
        self._bknames[key] = nm
        return nm

    def ref_fld(self, part, fmt):
        "Map a shared reference plan to a live Word REF or PAGEREF field."
        target, kind, variant = part['target'], part['kind'], part['variant']
        if variant == 'page': return [self.field(rf'PAGEREF {self.bkname(target)} \h', '#', fmt)]
        if kind == 'equation' and variant == 'text': raise ValueError('DOCX does not support ref=text to equation source')
        if kind in ('figure', 'table', 'equation'):
            ref = self.bkname(target, 'text' if variant == 'text' else 'number')
        else:
            ref = self.bkname(target)
            if kind != 'text' and (switch := self.REFSWITCH[variant]): ref += f' {switch}'
        cached = part['text'] if kind == 'text' or variant == 'text' else '#'
        return [self.field(rf'REF {ref} \h', cached, fmt)]


    def custom_style(self, el, kind):
        "Style id for an explicit custom-style attr (stubbed + warned if undefined), else a class matching a reference style name"
        if cs := el['attrs'].get('custom-style'):
            if cs.lower() in self.refstyles: return self.refstyles[cs.lower()]
            if cs not in self.stubs:
                self.stubs[cs] = (kind, re.sub(r'\W', '', cs) or f'Custom{len(self.stubs)}')
                self.warn(f'custom style {cs!r} not in reference doc; stub injected')
            return self.stubs[cs][1]
        return next((self.refstyles[c.lower()] for c in _classes(el) if c.lower() in self.refstyles), None)

    def omath(self, tex): return m.oMath(m.r(m.t(tex, xml__space='preserve')))

    def fnref(self, key):
        if key not in self.fnids:
            if (blocks := self.fndefs.pop(key, None)) is None:
                self.warn(f'footnote reference #{key} has no definition; dropped')
                return []
            self.fnids[key] = self.doc.footnotes.create(self.fn_blocks(blocks))
        return [self.fnids[key].reference()]

    def fn_blocks(self, blocks):
        saved = self._source, self.first
        self._source = self.doc.part('FootnotesPart', create=True)
        try: return self.block_nodes(blocks, 'footnotetext')
        finally: self._source, self.first = saved


    def image(self, el, fmt):
        "Embed a local image (dimensions sniffed, width/height px attrs override); remote srcs degrade to a link"
        src = el['url']
        alt = el['alt'] or self.figure_alt or src
        path,link = image_source(src)
        if link:
            self.warn(f'remote image not embedded: {src}')
            return self.link(link, alt, fmt)
        if not path:
            self.warn('unsupported image URL; alt text emitted')
            return self.text_runs(alt, fmt)
        try: data = (self.base/path).read_bytes()
        except OSError:
            self.warn(f'image not found: {src}; alt text emitted')
            return self.text_runs(alt, fmt)
        w_, h_ = el['attrs'].get('width'), el['attrs'].get('height')
        try:
            drawing = self._source.add_image(data, width=emu(px=float(w_)) if w_ else None,
                height=emu(px=float(h_)) if h_ else None, description=alt)
        except ValueError as ex:
            self.warn(f'{src}: {ex}; alt text emitted')
            return self.text_runs(alt, fmt)
        return [e.r(drawing)]

    INLINE_FMT = dict(emph={'i': True}, strong={'b': True}, strike={'strike': True}, highlight={'mark': True},
        superscript={'vert': 'superscript'}, subscript={'vert': 'subscript'}, u={'u': True})

    def inline(self, node, fmt):
        kind = node['type']
        if kind == 'text': return self.text_runs(node['text'], fmt)
        if kind == 'soft_break': return self.text_runs(' ', fmt)
        if kind == 'reference_field': return self.text_runs(node['prefix'], fmt) + self.ref_fld(node, fmt)
        tag = node.get('tag', kind)
        if tag in self.INLINE_FMT: out = self.runs(node['children'], fmt | self.INLINE_FMT[tag])
        elif kind == 'code': out = self.text_runs(node['text'], fmt | {'rstyle': self.style_ids['codeinline']})
        elif kind == 'link': out = self.link(node['url'], node['children'], fmt)
        elif kind == 'reference': out = self.runs(self._reference_parts(node), fmt)
        elif kind == 'footnote_ref': out = self.fnref(node['label'])
        elif kind == 'span':
            sid = self.custom_style(node, 'character')
            out = self.runs(node['children'], fmt | {'rstyle': sid} if sid else fmt)
        elif kind == 'math_inline': out = [self.omath(node['tex'])]
        elif kind == 'image': out = self.image(node, fmt)
        elif kind == 'hard_break' or tag == 'br': out = [e.r(self.rpr(fmt), e.br(type='page' if node['attrs'].get('type') == 'page' else None))]
        elif tag == 'input':
            if (typ := node['attrs'].get('type')) != 'checkbox':
                self.warn(f'unhandled inline <input type={typ!r}>; dropped')
                return []
            out = self.text_runs('☒ ' if 'checked' in node['attrs'] else '☐ ', fmt)
        elif kind == 'raw_inline': out = self.rawxml(node)
        elif kind == 'operation': out = self.tmpl_runs(node, fmt)
        else: out = self.runs(node.get('children', []), fmt)
        return self.bookmark(node, out)

    def runs(self, nodes, fmt): return [run for node in nodes for run in self.inline(node, fmt)]

    def _bookmarked_runs(self, node, **fmt): return self.bookmark(node, self.runs(node['children'], fmt))

    # ---- block level --------------------------------------------------------
    def para(self, runs, style='body', extra=None, sid=None):
        "A w:p with `style` (STYLE_MAP key, or `sid` style-id override) and optional extra pPr children (schema order!)"
        ppr = e.pPr(e.pStyle(val=sid or self.style_ids[style]), extra)
        return e.p(ppr, runs)

    def _heading_num(self, sid): return next(self.doc.styles[sid].element.elements(w.NumberingProperties), None)
    def heading(self, node, style):
        "Unlisted headings keep the heading style's numbering on a bold paragraph outside the outline."
        runs = self._bookmarked_runs(node, b=self.unlisted)
        key = f'h{node["level"]}'
        extra = None
        if self.unnumbered: extra = e.numPr(e.numId(val=0))
        elif self.unlisted: extra = self._heading_num(self.style_ids[key])
        return self.para(runs, style if self.unlisted else key, extra)

    def prose(self, node, style, sid):
        "Explicit and implicit prose share first-paragraph styling and nested-quote indentation."
        runs = self._bookmarked_runs(node)
        sid = self.custom_style(node, 'paragraph') or sid
        extra = [e.ind(left=720 * self.bq)] if style == 'blockquote' and self.bq > 1 else None
        use = 'firstpara' if self.first and style == 'body' and not sid else style
        self.first = False
        return self.para(runs, use, extra, sid)

    def bookmark(self, el, runs, part=''):
        "Wrap `runs` in a bookmark when `el` carries an id (target for internal links)"
        if not (i := el['attrs'].get('id')): return runs
        self._bkid += 1
        return [e.bookmarkStart(id=self._bkid, name=self.bkname(i, part)), *runs, e.bookmarkEnd(id=self._bkid)]

    def code_runs(self, node):
        "Emit code runs and line breaks, preserving whitespace and syntax colors."
        text, lang = node['text'].rstrip('\n'), node['lang']
        segs = (segments(text, lang) if self.hlstyles else None) or [(text, None)]
        for text, scope in segs:
            sid = self.hlsid(scope)
            for i, part in enumerate(text.split('\n')):
                if i: yield e.r(e.br())
                if part: yield e.r(e.rPr(e.rStyle(val=sid)) if sid else None, e.t(part, xml__space='preserve'))


    # ---- lists --------------------------------------------------------------
    def list_el(self, node, ilvl=0):
        "Allocate a live Word list instance; ordered lists retain their start."
        ordered,level = node['ordered'], min(ilvl, 8)
        if ordered not in self.list_defs:
            levels = (self._list_level(i, ordered) for i in range(9))
            self.list_defs[ordered] = self.numbering.insert(e.abstractNum(e.multiLevelType(val='hybridMultilevel'), levels))
        override = e.lvlOverride(e.startOverride(val=node['start']), ilvl=level)
        nid = self.numbering.insert(e.num(e.abstractNumId(val=self.list_defs[ordered]), override))
        return [block for item in node['items'] for block in self.with_classes(item, self.li, nid, level)]

    def li(self, item, nid, ilvl):
        numpr, cont = [e.numPr(e.ilvl(val=ilvl), e.numId(val=nid))], [e.ind(left=720 * (ilvl + 1))]
        blocks, runs = item['blocks'], []
        if item['checked'] is not None: runs = self.text_runs('☒ ' if item['checked'] else '☐ ', {})
        if blocks and blocks[0]['type'] in _paragraphs:
            lead, *blocks = blocks
            runs += self._bookmarked_runs(lead)
        out = [self.para(runs, 'list', numpr)]
        for node in blocks:
            if node['type'] == 'list': out += self.with_classes(node, self.list_el, ilvl + 1)
            elif node['type'] in _paragraphs: out.append(self.para(self._bookmarked_runs(node), 'list', cont))
            else: out += self.block(node, 'list')
        return out


    # ---- tables -------------------------------------------------------------
    def _table_entries(self, node):
        blocks = (b for row in node['head'] for c in row.get('cells', ()) for b in c['content'])
        empty = all(b['type'] in _paragraphs and not b['children'] for b in blocks)
        for row in node['head']:
            if row['type'] == 'operation': yield False, row
            elif not empty: yield True, row
        for row in node['rows'] + node['foot']: yield False, row

    def _table_cells(self, row, spans, tc):
        cells = {cell['column']: cell for cell in row['cells']}
        end = 0
        for col in sorted(cells.keys() | spans.keys()):
            if col > end: yield tc(end, col-end, e.p())
            if span := spans.pop(col, None):
                width,height = span
                yield tc(col, width, e.p(), e.vMerge())
            else:
                cell = cells[col]
                width,height = cell['colspan'],cell['rowspan']
                yield tc(col, width, self.cell_blocks(cell), e.vMerge(val='restart') if height > 1 else None)
            if height > 1: spans[col] = width, height-1
            end = col+width

    def col_widths(self, el, ncols):
        "colwidths tracks -> (dxa list, all_fr?) or (None, False) when absent"
        s = el['attrs'].get('colwidths', el['attrs'].get('data-colwidths'))
        if s is None: return None, False
        tracks = parse_tracks(s, ncols)
        fixed = sum(v for k, v in tracks if k == 'dxa')
        frs = sum(v for k, v in tracks if k == 'fr')
        rem = max(self.content_w - fixed, 0)
        dxa = [round(v) if k == 'dxa' else round(v / frs * rem) for k, v in tracks]
        return dxa, fixed == 0

    def cell_blocks(self, cell):
        "Render cell blocks; Word requires a final paragraph."
        blocks = []
        for node in cell['content']:
            if node['type'] in _paragraphs:
                jc = e.jc(val=cell['align']) if cell['align'] else None
                runs = self._bookmarked_runs(node, b=cell['header'])
                blocks.append(self.para(runs, 'compact', jc, self.custom_style(node, 'paragraph')))
            else: blocks.extend(self.block(node))
        if not blocks or blocks[-1].qname != (W, 'p'): blocks.append(e.p())
        return blocks

    def table(self, node):
        ncols = node['columns']
        if ncols > self.content_w: raise ValueError(f'Table has {ncols} columns but only {self.content_w} twips of usable page width')
        dxa, all_fr = self.col_widths(node, ncols)
        def tc(col, span, blocks, merge=None):
            size = None
            if dxa:
                width = sum(dxa[col:col + span])
                size = e.tcW(type='pct', w=round(width / self.content_w * 5000)) if all_fr else e.tcW(type='dxa', w=width)
            return e.tc(e.tcPr(size, e.gridSpan(val=span) if span > 1 else None, merge), blocks)
        tblw = e.tblW(type='auto', w=0) if not dxa else e.tblW(type='pct' if all_fr else 'dxa', w=5000 if all_fr else sum(dxa))
        tblpr = e.tblPr(e.tblStyle(val=self.custom_style(node, 'table') or self.style_ids['table']), tblw,
            e.tblLayout(type='fixed') if dxa and not all_fr else None,
            e.tblLook(val='04A0', firstRow=1, lastRow=0, firstColumn=0, lastColumn=0, noHBand=0, noVBand=1))
        widths = dxa or [self.content_w // ncols] * ncols
        grid = e.tblGrid(e.gridCol(w=width) for width in widths)
        spans, trs = {}, []
        keep = 'off' if node['attrs'].get('keep-rows') == 'false' else 'on'
        for header, row in self._table_entries(node):
            trpr = e.trPr(e.cantSplit(val=keep), e.tblHeader() if header else None)
            if row['type'] == 'operation': cells = [tc(0, ncols, self.para(self.tmpl_runs(row, {})))]
            else: cells = self._table_cells(row, spans, tc)
            trs.append(e.tr(trpr, cells))
        return self.caption_para(node, 'tbl', node['caption']) + [e.tbl(tblpr, grid, trs), e.p()]


    def caption_para(self, node, typ, caption):
        "A live SEQ caption with label and number-only bookmarks."
        if not caption and not node['attrs'].get('id'): return []
        label = self.index.reftypes[typ][0]
        sequence = dict(fig='Figure', tbl='Table', eq='Equation')[typ]
        seq = self.bookmark(node, [self.field(rf'SEQ {sequence} \* ARABIC', '#', {})], 'number')
        runs = self.bookmark(node, self.text_runs(label + ' ', {}) + seq)
        if caption: runs += self.text_runs(': ', {})
        if typ != 'eq': runs += self.bookmark(node, self.runs(caption, {}), 'text')
        return [self.para(runs, 'caption')]


    def figure(self, node):
        saved, self.figure_alt = self.figure_alt, node['caption_text']
        try: body = self.block_nodes(node['body'])
        finally: self.figure_alt = saved
        return body + self.caption_para(node, 'fig', node['caption'])


    # Paragraphs directly after these blocks (or at document start) take First Paragraph rather
    # than Body Text, matching pandoc's docx writer exactly, so the two agree on which is "first".
    FIRST_AFTER = {'heading', 'block_quote', 'code_block', 'list', 'table', 'definition_list', 'thematic_break', 'math_block'}

    def block(self, node, style='body', sid=None):
        out = super().block(node, style, sid)
        if node['type'] in self.FIRST_AFTER: self.first = True
        return out

    def _block(self, node, style, sid):
        kind = node['type']
        if kind in _paragraphs: return [self.prose(node, style, sid)]
        if kind == 'heading': return [self.heading(node, style)]
        if kind == 'block_quote':
            self.bq += 1
            try: return self.block_nodes(node['children'], 'blockquote')
            finally: self.bq -= 1
        if kind == 'code_block': return [self.para(self.code_runs(node), 'codeblock')]
        if kind == 'list': return self.list_el(node)
        if kind == 'table': return self.table(node)
        if kind == 'thematic_break': return [e.p(e.pPr(e.pBdr(e.bottom(val='single', sz=6, space=1, color='auto'))))]
        if kind == 'definition_list': return self.dl(node)
        if kind == 'raw_block': return self.rawxml(node)
        if kind == 'figure': return self.figure(node)
        if kind == 'operation': return [self.para(runs)] if (runs := self.tmpl_runs(node, {})) else []
        if kind == 'panel':
            title = node['title']
            runs = self._bookmarked_runs(title, b=True) if title else self.text_runs(node['label'], {'b': True})
            return ([self.para(runs, style)] if runs else []) + self.block_nodes(node['body'], style, sid)
        if kind == 'math_block': return [e.p(m.oMathPara(self.omath(node['tex'])))] + self.caption_para(node, 'eq', [])
        if kind in ('div', 'element'): return self.block_nodes(node['children'], style, self.custom_style(node, 'paragraph') or sid)
        return []


    RAWNS = ' '.join(f'xmlns:{k}="{v}"' for k, v in NS.items() if k != 'xml')

    BIND_NS = 'urn:mdhtml:fields'
    BIND_ID = '{8E2C9A44-7D31-4E5B-9C0D-1A6F2B3C4D5E}'   # fixed datastore id, so builds are reproducible

    def tmpl_runs(self, node, fmt):
        "Render a structured operation as text, a field, or a content control."
        if node['syntax'] == 'mustache' and node['action'] in ('section', 'inverted', 'end'):
            marker = dict(section='#', inverted='^', end='/')[node['action']]
            return self.text_runs(f'«{marker}{node["name"]}»', fmt)
        if self.tmpl is None or (res := self.tmpl(node)) is None: return []
        if isinstance(res, str): return self.text_runs(res, fmt)
        kind, val = res
        if kind == 'field': return [self.field(val, f'«{node["name"]}»', fmt)]
        if kind in ('control', 'bound'):
            self.has_controls = True
            binding = None
            if kind == 'bound':
                self.bound[val] = None
                binding = e.dataBinding(prefixMappings=f"xmlns:ns0='{self.BIND_NS}'",
                    xpath=f'/ns0:fields[1]/ns0:{val}[1]', storeItemID=self.BIND_ID)
            sdtpr = e.sdtPr(e.alias(val=val), e.tag(val=val), e.showingPlcHdr(), binding, e.text())
            return [e.sdt(sdtpr, e.sdtContent(e.r(self.rpr(fmt | {'rstyle': 'PlaceholderText'}), e.t(val))))]
        raise ValueError(f'unknown template rendering {res!r}')



    def rawxml(self, node):
        "Parse a decoded raw docx payload as WordprocessingML."
        if node['format'] != 'docx': return []
        try: return Tree(f'<m2d {self.RAWNS}>{node["text"]}</m2d>'.encode()).root.children
        except ValueError as ex:
            self.warn(f'malformed docx raw payload: {ex}')
            return []

    def dl(self, node):
        out = []
        for item in node['items']:
            for term in item['terms']: out.append(self.para(self._bookmarked_runs(term), 'dt'))
            for definition in item['definitions']: out += self.block_nodes(definition, 'dd')
        return out

    def block_nodes(self, nodes, style='body', sid=None): return [block for node in nodes for block in self.block(node, style, sid)]


    # ---- assembly -----------------------------------------------------------
    BULLETS = ['•', '◦', '▪']
    NUMFMTS = ['decimal', 'lowerLetter', 'lowerRoman']

    def _list_level(self, i, ordered):
        fmt, txt = (self.NUMFMTS[i % 3], f'%{i+1}.') if ordered else ('bullet', self.BULLETS[i % 3])
        return e.lvl(e.start(val=1), e.numFmt(val=fmt), e.lvlText(val=txt), e.lvlJc(val='left'),
            e.pPr(e.ind(left=720 * (i + 1), hanging=360)), ilvl=i)

    def bind_item_xml(self):
        "One empty element per bound variable; every same-name control is a live view of it"
        fields = E('ns0', ns={'ns0': self.BIND_NS})
        return fields.fields(fields(name) for name in self.bound).bytes()

    def _number_heading_styles(self, scheme):
        "Bind only the heading styles covered by the scheme. A reference document's numbering takes precedence."
        ids = [self.style_ids[f'h{i}'] for i in range(1, 7)]
        self.external_numbering = any(self._heading_num(sid) is not None for sid in ids)
        if self.external_numbering: return
        ids = ids[:len(scheme)]
        def level(i, sid):
            txt, fmt = scheme[i]
            return e.lvl(e.start(val=1), e.numFmt(val=fmt), e.pStyle(val=sid),
                e.suff(val='nothing') if not txt else None, e.lvlText(val=txt), e.lvlJc(val='left'), ilvl=i)

        levels = (level(i, sid) for i, sid in enumerate(ids))
        aid = self.numbering.insert(e.abstractNum(e.multiLevelType(val='multilevel'), levels))
        nid = self.numbering.insert(e.num(e.abstractNumId(val=aid)))
        for i, sid in enumerate(ids):
            st = self.doc.styles[sid].element
            ppr = st.child(w.StyleParagraphProperties)
            if ppr is None: ppr = st(e.pPr())
            ppr(e.numPr(e.ilvl(val=i), e.numId(val=nid)))

    def _update_styles(self):
        "Complete the live styles part with custom-style stubs and control placeholders."
        root = self.styles.root
        for name, (kind, sid) in self.stubs.items():
            root(e.style(  # chkstyle: ignore-node
                e.name(val=name), e.basedOn(val=self.style_ids['body'] if kind == 'paragraph' else 'DefaultParagraphFont'),
                e.qFormat(), type=kind, customStyle=1, styleId=sid))
        if self.has_controls and 'placeholder text' not in self.refstyles:
            root(e.style(  # chkstyle: ignore-node
                e.name(val='Placeholder Text'), e.basedOn(val='DefaultParagraphFont'), e.semiHidden(),
                e.rPr(e.color(val='808080')), type='character', styleId='PlaceholderText'))

    def to_docx(self, document, index, dest):
        self.index = index
        if scheme := index.number_headings: self._number_heading_styles(scheme)
        self.warnings.extend(document.warnings)
        self.fndefs = document.footnotes
        for note in list(self.doc.footnotes): note.delete()
        blocks = self.block_nodes(document.blocks)
        self.doc.main.replace(_partxml.document(e.body(blocks, self.sectpr)).bytes())
        if self.bound: self.doc.set_custom_xml(self.BIND_ID, self.bind_item_xml(), schema_uri=self.BIND_NS)
        self._update_styles()
        if self.has_fields: self.doc.settings['updateFields'] = True
        self.doc.save(dest)
        return self.warnings


def mdhtml2docx(
    mdhtml,                 # Parsed `mdhtml.Document` or symbolic MDHTML string
    dest: str | Path,       # Output `.docx` path
    reference=None,         # Reference `.docx`, `fastpylight` theme name, or list of contributors (defaults to built-in template + `'github_light'`)
    base: str | Path | None = None, # Base directory for resolving relative local image paths
    reftypes=None,          # Additional singular/plural cross-reference labels
    number_headings=None,   # Heading numbering scheme (`None` inherits document policy; `False` disables)
    tmpl=None,              # Structured operation renderer returning text, a field/control/bound tuple, or `None`
    cite_style: str | None = None, # Citation style (`None` inherits document metadata)
) -> list[str]:             # Conversion warning strings
    "Write a semantic MDHTML document as a styled `.docx` file with live Word fields and return conversion warnings."
    document, index = import_mdhtml(mdhtml).prepare(reftypes=reftypes, number_headings=number_headings, cite_style=cite_style)
    return Converter(reference, base, tmpl).to_docx(document, index, dest)


def mustache_fields(
    node: dict,             # Structured template operation node containing `'name'`
) -> tuple[str, str]:       # `('field', 'MERGEFIELD <name>')` tuple for `mdhtml2docx(tmpl=...)`
    """Render a template variable operation as a live Word `MERGEFIELD`.

    ```{python}
    assert mustache_fields({'name': 'author'}) == ('field', 'MERGEFIELD author')
    ```
    """
    return 'field', f'MERGEFIELD {node["name"]}' 
