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
python build/build.py     # writes homelab-mini-pcs.xlsx and build/table.html
python build/render.py    # writes homelab-mini-pcs.png from build/table.html
```

Both take an optional output folder for the spreadsheet or PNG, so you can check
them in a test folder first. `build/table.html` is always rewritten in place,
because `render.py` reads it from there.
If `render.py` can't find a browser, set `BROWSER` to its path.

## Where things live

- **Models and specs:** the `office` and `cons` lists in `build.py`. Each `R(...)`
  call is one row: CPU generation or iGPU key, name, year, CPU, RAM, iGPU,
  network, storage, then idle power and its source if known.
- **Notes, sources and colour rules:** `NOTES`, `UNC` and the `rows` list for the
  Sources tab, all in `build.py`.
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
the site loads) into `data/`, point `DATA` in `build.py` at it, and update the
dates in the footer.
