# Color & Tonality · The Film List

**Visual Reference Series, Vol. II — a two-volume working set on cinematic color**

English ｜ [中文](README.md)

Two volumes designed to be read against each other: one states a color principle, the other hands you the film that pushed it furthest. Both are one entry per page, so you can hold a principle in one hand and a case in the other.

| Volume | Pages | What it is | File |
|---|---|---|---|
| **Color & Tonality** | 156 | 128 principles of palette, tone and grading — one per page, six-swatch card plus four-part commentary | `ct-v1.0-A4.pdf` |
| **The Film List** | 158 | The 128 feature films matching those entries one-to-one, each with a frame from the film and an introduction, plus 256 kindred references | `fl-v1.0-A4.pdf` |

Finished PDFs and editable docx live in [Releases](../../releases); this repository holds sources, data and covers only.

---

## Layout

Each volume keeps the original book's folder shape (`00_数据` data / `03_图版` plates) so the typesetter's paths work unmodified on a fresh clone:

```
books/color/00_数据/   Color volume: entries (128 rows), swatches (768 values), 13 commentary sets, plate recipes, pagemap
books/color/03_图版/   Color volume covers (A4 / 2:3 / 1:1), plate criteria
books/film/00_数据/    Film volume: 13 group datasets, group intros, frame ledger, pagemap, 128 opening frames (画面/)
books/film/03_图版/    Film volume covers (A4 / 2:3)
scripts/               Typesetting, pagination, bookmarks, covers, frame cropping
```

## Data

- **Entries**: 128, in 13 groups. Group ranges are defined in `GROUPS` inside `scripts/typeset-film.py` (palette structure 001–012, tone 013–020, color temperature and white balance 021–028, grading 029–044, classic palettes 045–058, season and hour 059–066, color psychology 067–076, special treatments 077–084, color theory 085–096, regional color 097–104, period color 105–112, proportion and templates 113–120, skin and reproduction 121–128).
- **Swatches**: 128 entries × 6 colors = 768 real values (`books/color/00_数据/色卡.tsv`). The cover wall and the in-page swatch bars draw from the same file — no decorative colors invented for the cover.
- **Frames**: 128 frames from the films themselves, all cropped to 3.15:1 banners; effective print resolution 118–284 dpi. Every source URL is recorded in `books/film/00_数据/画面_清单.json`.
- **Pagemaps**: built by reading back the rendered PDF (`pagemap-*.py`). Two build passes close the loop with zero drift; bookmarks are attached from that map.

## Typography

- A4 (210 × 297 mm), full-bleed cover, 20 mm / 19 mm body margins.
- Body 9.3 pt Source Han Serif, 1.72 leading; color-coordinate table at 15.2 pt leading; notes and references at 8.7 pt.
- One entry per page, no entry split across a page break, no blank pages.
- Bookmarks: 150 in the color volume, 149 in the film volume (group / entry / appendix).

## Covers

Both volumes share one cover skeleton: a full-bleed data wall above, a black typographic band below, the wall occupying 56.8% of the height in both.

- The color volume's wall is a 48-column (hue) × 16-row (lightness) grid of 768 cells, each cell taken from a real swatch in the book.
- The film volume's wall is the 128 opening frames tiled 8 × 16, in book order.

No generative model is used: the wall *is* the book's data, and a reader can check it against the pages. Re-run `scripts/cover-series.py` after changing a title or a footer to regenerate all six images.

## Building

Python 3 (python-docx, Pillow, PyMuPDF) + LibreOffice; Noto Serif/Sans CJK and LXGW WenKai fonts required. If the fonts live somewhere non-standard, point `CTA_FONT_DIR` at them.

No script hardcodes a local path: they read `books/color` and `books/film` inside the repo by default, and can be redirected with `CTA_BOOK` (single-volume scripts) or `CTA_BOOK_COLOR` / `CTA_BOOK_FILM` (cover script).

```bash
python scripts/typeset-color.py           # → books/color/画册_色彩与影调.docx
soffice --headless --convert-to pdf --outdir out books/color/画册_色彩与影调.docx
python scripts/pagemap-color.py out/画册_色彩与影调.pdf   # reads pages back → books/color/00_数据/页码.json
python scripts/bookmarks-color.py         # attaches bookmarks from the pagemap
```

The film volume follows the same sequence with `film` in place of `color`. The two passes are deliberate: the first produces page numbers, the second bakes them into the table of contents.

What each volume needs to be rebuilt, stated plainly:

- **The film volume rebuilds from this repository alone.** All 128 frames are committed; `scripts/frame-index.py` reports 128/128 present, 0 outstanding.
- **The color volume's interior plates are not committed** (generated images, large), but their recipes are complete: `books/color/00_数据/提示词与参数.tsv` gives prompt, seed, mode, denoise, cfg and output size per entry. Generate `03_图版/书的图/<no>.jpg` and `03_图版/色条/<no>.png` from those recipes, and the typesetter runs.
- Pagination and bookmarks need a rendered PDF: take `ct-v1.0-A4.pdf` / `fl-v1.0-A4.pdf` from [Releases](../../releases), drop them into the matching `books/*/` folder, then run `pagemap-*.py` and `bookmarks-*.py`.

## Copyright and third-party material

- The **text, arrangement, swatches and cover design** are written and compiled by the editorial group and licensed CC BY-NC-SA 4.0.
- The 128 images in `books/film/00_数据/画面/` are **frame captures from motion pictures**; copyright remains with the respective rights holders. They are used here for study, criticism and color analysis only, are **not covered by this repository's license**, and may not be used commercially or redistributed. Public distribution or print publication requires clearance from the rights holders.
- Titles, directors and years are factual information and are not subject to copyright.

## License

Content CC BY-NC-SA 4.0, code MIT — see [LICENSE.md](LICENSE.md).
