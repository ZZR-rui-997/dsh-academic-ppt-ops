# Third-party material and licensing

## Short version

This package ships **no third-party template, master, theme file, image or font**.
Everything under `skills/academic-ppt-ops/` was written for this package: the layout
code, the page types, the QA scripts, and the four colour themes (plain JSON palettes
that hold colour values, a type scale and decoration flags — nothing else). One exception: the Apache-2.0 material under
`absorbed/`, described at the end of this file.

## On the layout references

Some general layout conventions documented in
`skills/academic-ppt-ops/references/design_rules.md` (where a headline sits, how much a
page should carry, how a chart is framed) were distilled from publicly released
academic presentation decks. One of those decks — a university-branded template that is
**not** included here in any form — is distributed by its author under
**CC BY-NC-SA 4.0**.

That licence is why this package distributes none of it:

- no `.pptx`, `.potx`, master, layout or slide image from that deck is included;
- no renamed or lightly modified copy of it is included;
- no school name, logo, wordmark or identity element is reproduced anywhere in this
  package, including in theme names and documentation.

Only uncopyrightable ideas were carried over (a palette direction, a type scale ratio, a
decoration on/off decision), re-expressed as numbers in `themes/violet_academic.json`
and prose in `design_rules.md`. Ideas as such are not copyrightable, so no share-alike
obligation attaches to this package; the MIT licence below applies to all of it.

## Trademarks

Any university, product, journal or organisation named in example material is the
property of its owner. This package is a community plugin, not an official product of
any institution, and is not endorsed by one. Example outlines under
`skills/academic-ppt-ops/examples/` use invented topics, invented numbers and invented
conclusions.

## If you want the original template

Ask its author for it under their own terms. Do not copy it into this package: the test
suite (`tests/smoke.test.js`) fails the build when a deck, archive or third-party theme
file appears in the tree.

## Absorbed assets (Apache-2.0)

`skills/academic-ppt-ops/absorbed/anthropic-pptx/` carries a copy of part of Anthropic's
official **pptx** skill, distributed under the **Apache-2.0** licence.

- **What was absorbed:** the XSD schema set (`schemas/`, 38 `.xsd` files) used for
  OOXML structural validation, plus the validator / render / thumbnail tooling and the
  reference implementations around it (`scripts/`, including `apply_theme.js`).
- **Where it lives:** `skills/academic-ppt-ops/absorbed/anthropic-pptx/`.
- **What we changed:** nothing. The package carries the files as absorbed; the only
  omission is the Python bytecode cache (`__pycache__/*.pyc`) that had been generated
  locally, which is build output rather than source.
- **Licence and attribution:** the upstream licence text is kept verbatim at
  `skills/academic-ppt-ops/absorbed/anthropic-pptx/LICENSE.txt` and ships with the
  package, as Apache-2.0 requires. A local registry of what was absorbed and why is at
  `skills/academic-ppt-ops/absorbed-registry.yaml`.
- **Scope:** this is tooling, schema and reference code only. It is not a template, a
  theme file, an image or a font, so the statements above about third-party *template*
  material still hold. In particular the university-branded deck used as a design
  reference and its theme renders are still **not** in this package; they remain in the
  maintainer's local skill copy only, and the `thu_v2_flat` template and its page images
  are likewise still absent even though upstream made them available under MIT.

## ppt-master (partial stdlib extraction: scripts/ppt_offline_precheck.py)
- Upstream: https://github.com/hugohe3/ppt-master @ 10418bdd618ac3258cf21e7986b2564490aec17e (v8.6.0)
- License: MIT, Copyright (c) 2025-2026 Hugo He (full license text in skills/academic-ppt-ops/scripts/LICENSE-ppt-master.txt)
- Scope: offline Python/package precheck helpers and CJK line-break/orphan rules; excludes attribution guard, network font downloads and calibration cache writes.
