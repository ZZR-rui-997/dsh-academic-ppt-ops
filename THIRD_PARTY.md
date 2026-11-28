# Third-party material and licensing

## Short version

This package ships **no third-party template, master, theme file, image or font**.
Everything under `skills/academic-ppt-ops/` was written for this package: the layout
code, the page types, the QA scripts, and the four colour themes (plain JSON palettes
that hold colour values, a type scale and decoration flags — nothing else).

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