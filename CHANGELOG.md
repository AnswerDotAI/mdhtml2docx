<!-- do not remove -->

## 0.1.16

### Bug Fixes

- Export Word cross-references and footnotes with mdhtml 0.3.3 ([#32](https://github.com/AnswerDotAI/mdhtml2docx/pull/32)), thanks to [@jph00](https://github.com/jph00)


## 0.1.15

### Breaking Changes

- Preserve merged tables and list markers in Word and reject invalid column widths ([#31](https://github.com/AnswerDotAI/mdhtml2docx/pull/31)), thanks to [@jph00](https://github.com/jph00)


## 0.1.14

### New Features

- Consume resolved heading numbering schemes from mdhtml 0.2.5 ([#30](https://github.com/AnswerDotAI/mdhtml2docx/pull/30)), thanks to [@jph00](https://github.com/jph00)


## 0.1.13

### Bug Fixes

- Prevent recursive footnote references from interrupting DOCX export ([#29](https://github.com/AnswerDotAI/mdhtml2docx/pull/29)), thanks to [@jph00](https://github.com/jph00)


## 0.1.12

### Bug Fixes

- Preserve long bookmark targets and reject oversized table grids ([#28](https://github.com/AnswerDotAI/mdhtml2docx/pull/28)), thanks to [@jph00](https://github.com/jph00)


## 0.1.11

### Bug Fixes

- Honor unnumbered and unlisted headings inside Word lists ([#27](https://github.com/AnswerDotAI/mdhtml2docx/pull/27)), thanks to [@jph00](https://github.com/jph00)


## 0.1.10

### Bug Fixes

- Match Word list IDs with leading zeros and resolve image URLs correctly ([#26](https://github.com/AnswerDotAI/mdhtml2docx/pull/26)), thanks to [@jph00](https://github.com/jph00)


## 0.1.9

### Bug Fixes

- Preserve nested numbering and reference styles ([#25](https://github.com/AnswerDotAI/mdhtml2docx/pull/25)), thanks to [@jph00](https://github.com/jph00)


## 0.1.8

### New Features

- Support .unnumbered and .unlisted headings ([#23](https://github.com/AnswerDotAI/mdhtml2docx/pull/23)), thanks to [@jph00](https://github.com/jph00)


## 0.1.7

### New Features

- Support mdhtml plain block nodes inside HTML containers ([#22](https://github.com/AnswerDotAI/mdhtml2docx/pull/22)), thanks to [@jph00](https://github.com/jph00)


## 0.1.6

### New Features

- Add bibliography and citation support with `cite_style` option, using mdhtml prepare for static citations and live Word REF fields ([#20](https://github.com/AnswerDotAI/mdhtml2docx/issues/20))


## 0.1.5

### New Features

- Delegate OOXML packaging, validation, images, fields, footnotes, and Word scripting to oxml and macscript ([#19](https://github.com/AnswerDotAI/mdhtml2docx/issues/19))


## 0.1.4

### New Features

- Replace lxml with oxml for WordprocessingML construction, reference editing, and docx packaging ([#18](https://github.com/AnswerDotAI/mdhtml2docx/issues/18))
- Adopt mdhtml `panel_parts` and fast5ever element helpers, giving panels a shared contract and adjacent lists independent numbering ([#16](https://github.com/AnswerDotAI/mdhtml2docx/issues/16))
- Treat h1 as Title, restyle the default reference, add span ref targets ([#9](https://github.com/AnswerDotAI/mdhtml2docx/pull/9)), thanks to [@ncoop57](https://github.com/ncoop57)


## 0.1.3


## 0.1.2

### New Features

- Support cross-references to text targets (spans, definition terms) via shared mdhtml Resolver; bookmark span and dt elements ([#10](https://github.com/AnswerDotAI/mdhtml2docx/issues/10))


## 0.1.1

### New Features

- Move template marker rendering into converter as literal «body» runs; tmpl callable now takes token node dict ([#8](https://github.com/AnswerDotAI/mdhtml2docx/issues/8))
- Move `jinja_literal` to mdhtml.jinja and import `mustache_kind` from mdhtml.mustache ([#7](https://github.com/AnswerDotAI/mdhtml2docx/issues/7))
- Add details-div degradation to bold label and switch dash handling to explicit replacements callback ([#6](https://github.com/AnswerDotAI/mdhtml2docx/issues/6))


## 0.1.0

### New Features

- Migrate from JustHTML to fast5ever, using isinstance node checks and direct attrs access ([#5](https://github.com/AnswerDotAI/mdhtml2docx/issues/5))
- Rename to mdhtml2docx and switch input from xhtmlmd XHTML to mdhtml JustHTML DOM with support for raw-data encodings, reference tokens/groups, HTML5 repair, inert templates, and figcaption alt text ([#2](https://github.com/AnswerDotAI/mdhtml2docx/issues/2))
- Add xhtml2docx conversion engine, WML helpers, style management, validation, Word scripting, and syntax highlighting modules ([#1](https://github.com/AnswerDotAI/mdhtml2docx/issues/1))
- Support MDHTML raw-data encodings, reference tokens and groups, HTML5 body repair, inert templates, and figure accessibility text from `figcaption`.
