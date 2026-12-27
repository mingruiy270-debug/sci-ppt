# Optional JSON authoring interface

`build_deck.py spec.json --output output/talk.pptx` accepts a UTF-8 JSON document. All paths resolve relative to that JSON file. Coordinates are `[left, top, width, height]` in inches; sizes are points. Images are embedded with aspect ratio preserved and no cropping.

Top-level keys include `title`, optional `author`, `size` (default 13.333333 × 7.5), `theme`, optional `paper` and `slides`. Use an installed font such as Microsoft YaHei for Chinese. The frame follows landscape sizes including 16:9 and 4:3. Manual coordinates always use inches.

Each slide has `title`, `section`, `source`, `notes`, optional `footer` (short displayed source; full source remains in notes), `takeaway`, `images`, `texts`, and `shapes`. Images specify `path`, `box` and optional stable `id`. Texts specify `text`, `box`, `size`, `bold`, `color`, `id`. Shapes specify `kind` (`arrow` or rectangle), `box`, `fill`. Text and schematic elements remain native PowerPoint objects. See `examples/synthetic_deck.json` for a runnable complete example.

Body content should usually stay between y=1.55 and y=6.4. Header/title/source/page slots and optional takeaway occupy the other areas. Add more slides when text or source figures do not fit. `render_deck.ps1` checks actual PowerPoint text geometry; its PNGs must also be visually inspected.

## Manuscript locations and automatic layouts

Read a local document with `python scripts/read_paper.py paper.docx`. Use `--find 'Fig|Table|Results'` to locate relevant passages and `--at P24 P25` to inspect specific paragraphs. Markdown/text uses physical lines L1, L2, DOCX uses XML body paragraphs P1, P2 including tables, and PDF uses physical pages p1, p2. PDF text needs optional PyMuPDF. Inspect figures and tables separately. No OCR is implied.

For example, an author can supply the following JSON after checking the cited locations and figures. Replace the illustrative paths, claims and references with the actual manuscript content.

```json
{
  "paper": "paper.docx",
  "theme": {"font": "Microsoft YaHei", "accent": "235486"},
  "slides": [{
    "title": "两种测量方法显示相同的变化方向",
    "section": "研究结果",
    "layout": "auto",
    "anchors": ["P24", "P25"],
    "source": "Fig. 2a–b",
    "images": [{"path": "a.png", "trim_white": true}, {"path": "b.png"}],
    "insights": [
      {"heading": "比较组间差异", "body": "两幅图使用相同的分组颜色。"},
      {"heading": "独立测量", "body": "第二项测量也显示相同的变化方向。"}
    ],
    "notes": "先解释分组，再对照两张图中的变化。"
  }]
}
```

For 1–3 images, `layout` can be `auto`, `side` or `bottom`. Auto compares actual fitted image areas and the smallest panel, with room for up to three short `insights` (strings or heading/body objects). Use `body_size` for custom points. Optional `trim_white` measures exact white or fully transparent outer margins, uses reversible PowerPoint cropping, and keeps a padding allowance. Use it only after inspecting the original on a white background. For hand-positioned content, omit layout and insights and provide boxes. More complex grids can use the existing manual interface.

When `paper` is set, each illustrated page needs manuscript anchors or a source. Anchors are checked against the file and retained in notes. Their existence cannot establish that an interpretation is correct. Keep figure labels, units, treatment direction and sample counts tied to the primary material. Recheck after edits that move paragraphs.

Use `check_delivery.py --pptx deck.pptx --layout --details` for optional projection warnings. Small-text and sparse-area thresholds are review prompts. Top-level object boxes do not measure text inside images, grouped content, slide masters, irregular outlines or animations. Inspect actual previews. Exit 0 means no findings in the selected checks, 1 structural failure, 2 review needed.

## Working with submission packages

```bash
python scripts/read_paper.py manuscript.docx --figure 2
python scripts/read_paper.py supplement.xlsx --sheet Results --header-row 4 --limit 5
python scripts/check_delivery.py --pptx talk.pptx --panel-edges --details
```

Figure lookup returns explicit mentions and a following panel paragraph when detected. It cannot expand every implicit reference or range. Check the source for shared legends and references to supplementary figures. Simple Office Math powers, subscripts and fractions are converted to plain text. More complex formulas may need manual review against the typeset copy. Use `anchor_checks` on a slide to pair an anchor with a short literal excerpt, for example `"anchors":["P34"], "anchor_checks":{"P34":"12 samples"}`. A changed excerpt stops the build for review. It does not test the scientific meaning.

For Excel, `table_rows(path, sheet, header_row)` in `read_paper.py` yields one-based physical row numbers with dictionaries keyed by column name. It requires optional openpyxl. Use a unique header row. Formulas are read as cached results only. Missing caches and blank cells may be empty and must not be treated as zero. Check each selected row against its identifier and units.

An image may include `"panel":[0.05,0.22,0.51,0.86]`. These are left, top, right and bottom **edges** relative to the upright original, between 0 and 1. The separate manual `box` remains x, y, width and height in inches. Automatic layouts use the visible region's aspect ratio. Choose the viewport after inspecting the input image and legend. Do not combine it with `trim_white`. Both methods keep the full source inside the PPTX. A cropped presentation is unsuitable for redaction.

`--panel-edges` includes layout checks and inspects adjacent pixels across internal crop boundaries. It can flag intentional cuts through photos and miss pale text, fully omitted labels, or graphics inside groups. Inspect the four edges of each rendered panel, check legends and scale bars, then fix the viewport or change layouts. Do not move or repaint the underlying data.
