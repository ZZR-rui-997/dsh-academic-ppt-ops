# examples

Two runnable outlines. Both are **synthetic**: the topics, numbers and conclusions are
invented, only the page types and field spelling are meant to be copied.

## Run one

```bash
# python needs python-pptx (+ Pillow for contact sheets)
python skills/academic-ppt-ops/scripts/build_deck.py \
       skills/academic-ppt-ops/examples/outline_demo.md -o demo.pptx
```

`outline_demo.md` is a 13-page group-meeting deck (cover / overview / section /
background / method / framework / result_chart / table_page / statement / blockers /
plan / 2 backup pages) that exercises the most-used page types, including a native
editable chart built from inline data — no external files required.

`formula_example.md` is the minimal single-page formula sample.

## Check the result

```bash
python skills/academic-ppt-ops/scripts/qa_content.py demo.pptx   # placeholders, sourcing, wording
python skills/academic-ppt-ops/scripts/qa_layout.py  demo.pptx   # geometry guards R01-R16
```

Both printers should end with `0 error`. Warnings are advisory: read them, they name the
page and the field that fell back to a default.

## Adapting it

- Keep `## <page_type>` headings — the heading *is* the layout selector (see
  `references/page_types.md` for the 31 types and their field contracts).
- Anything after the second `---` must be page headings and their fields; put prose notes
  in `notes: |` blocks, not as stray comments outside the front matter.
- Swap `theme:` in the front matter for `gray_white`, `blue_gray` or `violet_academic`,
  or copy a `themes/*.json` and edit the palette.