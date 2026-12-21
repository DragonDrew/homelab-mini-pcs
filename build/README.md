# Building the table

The image and spreadsheet are generated from the data in `build.py`, so edit that
file rather than the outputs.

## Requirements

- Python 3.10 or newer, with `pip install "openpyxl>=3.1" pillow` (3.1 added the
  rich text the spreadsheet uses)
- Chrome or Edge (only for the PNG)

## Rebuild

From the repo root:

```
python build/build.py     # writes homelab-mini-pcs.xlsx, build/table.html and build/table-dark.html
python build/render.py    # writes homelab-mini-pcs.png (dark) and homelab-mini-pcs-light.png
```

Both take an optional output folder for the spreadsheet or PNGs, so you can check
them in a test folder first. The two HTML files are always rewritten in place,
because `render.py` reads them from there.
If `render.py` can't find a browser, set `BROWSER` to its path.

## Where things live

- **Models and specs:** the `office` and `cons` lists in `build.py`. Each `R(...)`
  call is one row: CPU generation or iGPU key, name, year, CPU, RAM, iGPU,
  network, storage, then idle power and its source if known.
- **Consumer model headings:** `SECTION` in `build.py` sets the heading each
  consumer model goes under in the images. The build stops if one is missing.
- **Models sold with several CPU generations:** `SOLD` in `build.py`. It adds the
  ‡ in the spreadsheet and the "Sold with" line in the images.
- **Recommendations:** `PICKS` (spreadsheet) and `WANTS` (images) in `build.py`.
  Change both together.
- **Spreadsheet notes, sources and colour rules:** `NOTES`, `UNC` and the `rows`
  list for the Sources tab, all in `build.py`. `C` holds the cell colours.
- **Image layout, notes and colours:** `page.py`. `DARK` is the main image and
  `LIGHT` the light copy. Its notes are shorter versions of the spreadsheet's, so
  update both. The images give each model its own row, and an idle figure stays
  only with the model that was measured.
- **Dates:** `STREAM_DATE` and `SPECS_DATE` in `page.py`, used in the images and
  the spreadsheet.
- **Page data tab:** the last tab of the spreadsheet, one row per model in plain
  text. The [homelab.place page](https://homelab.place/embed/minipc/) is built from
  it and the Sources tab, so keep the column names.
- **Image font:** Inter, in `fonts/` (SIL Open Font License).
- **QSV streams:** `igpu.py` maps each benchmarked chip to its iGPU and takes the
  median of the i5 / Ultra 5 results. It also counts testers per figure (ignoring
  case), and a figure from only one tester gets the `*` mark.

## Benchmark data

`data/quicksync-benchmarks-2026-12-02.json` is a snapshot of the public results
behind [quicksync.ktz.me](https://quicksync.ktz.me/), kept so the published
numbers can be rebuilt exactly. It comes from
[ironicbadger/quicksync_calc](https://github.com/ironicbadger/quicksync_calc)
under the MIT licence; see `data/quicksync-LICENSE.txt`.

To use newer results, download
`https://pub-c66d7559b64a430ca682a4bd624f04d8.r2.dev/benchmarks.json` (the file
the site loads) into `data/`, point `DATA` in `build.py` at it, and update
`STREAM_DATE` in `page.py`.
