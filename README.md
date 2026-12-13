# Homelab mini PCs

A one-page comparison of mini PCs commonly used in homelabs: used Lenovo Tiny,
HP Mini and Dell Micro (7th gen to Core Ultra), N100/N150/N305 boxes, the
Minisforum MS-01 and ASUS NUCs.

![Homelab mini PC comparison](homelab-mini-pcs.png)

**Spreadsheet with full sources:** [homelab-mini-pcs.xlsx](homelab-mini-pcs.xlsx)
(the Sources tab lists where each figure came from)

## How to read it

- **QSV streams** are the median number of simultaneous real-time transcodes
  per iGPU, from the community results at [quicksync.ktz.me](https://quicksync.ktz.me/).
  They re-encode at the same resolution, so they compare machines fairly but are
  not a 4K-to-1080p Plex or Jellyfin limit.
- **Idle power** is from published wall-socket measurements. "No test" means no
  reliable figure was found.
- **Specs** are from Lenovo PSREF, HP QuickSpecs and Dell manuals where possible.
  Anything not from an official sheet is listed in the notes.

## Corrections

Found a mistake, or own a "No test" model and can measure its idle power?
[Open an issue](../../issues) with the model, the figure and a source or how you
measured it.

## Credits

Stream data from [quicksync.ktz.me](https://quicksync.ktz.me/) by ironicbadger.
Made by DragonDrew.

## Licence

[CC BY 4.0](LICENSE): share and adapt it freely, with credit.
