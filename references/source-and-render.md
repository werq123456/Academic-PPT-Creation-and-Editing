# Source preparation and rendering

## Extract and map paper evidence

```bash
python scripts/paper.py extract paper.pdf --report extracted-pages.json
python scripts/paper.py crop paper.pdf figure.png --page 5 \
  --rect 62 120 523 406 --dpi 240 --report figure-crop.json
```

The page index starts at one and is distinct from the printed page label. Crop coordinates are PDF points from the top-left of the rendered page. View the PDF page and check the figure panel, axes, units, sample conditions, legend and caption before attaching a citation. Use actual data files when rebuilding a chart. Retain the original figure for complex published encodings when a redraw would lose evidence. In that case keep the slide text and its figure placement editable, and identify the crop as a source image. Verify math signs, italic symbols, intervals and equation numbering against the paper. Scans and encrypted files require the existing OCR tools or an authorized readable copy, respectively.

Write one short presenter cue per idea, with a transition or qualifying point. Time the slides against the audience and the allowed slot. If an item is only for Q&A, use the notes or a permitted appendix while honoring slide count. The rendered slide should include enough source identification to distinguish the paper's results from context or other authors.

## Export and verify a native PPTX

```bash
python scripts/preview.py talk.pptx rendered --dpi 144 \
  --expect "3=Temperature drop" --report rendering.json
```

`--backend libreoffice` or `--backend powerpoint` selects an installed native renderer. If one renderer changes fonts or a plot, use the specified version or try the native editor and pass its actual exported file using `--existing-pdf path/to/export.pdf --renderer "Actual renderer and version"`. The helper compares PDF pages and physical dimensions with the PPTX and makes one RGB PNG per page. It reports chart/table/text objects and native notes, renders the pages to check, and can test selected text on specific pages. Open all PNGs and the final native deck. Compare edits with the actual starting slides and check template fonts, logos, recurring footers, geometry, reading order, overlap and crop. Visual review is required to verify presentation quality and scientific meaning.

Use the case's requested naming and paths. Include the editable PPTX, the rendered exports, the slide evidence map, and notes/presenter script when requested. Include versions, uncertainty and the change record in the case's own `result.json` schema.
