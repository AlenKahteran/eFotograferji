# Photographer Locations

Static map app for the Excel workbook in `data/`. It loads the spreadsheet in the browser, shows each photographer address as a map dot, and keeps municipality as a filter.

## Run locally

```bash
python3 -m http.server 8000
```

Then open `http://localhost:8000`.

## Deploy on GitHub Pages

1. Push this folder to a GitHub repository.
2. In the repository settings, open **Pages**.
3. Set the source to the branch that contains these files and the root folder `/`.
4. Save. GitHub Pages will serve `index.html` directly.

No build step is required.

## Data notes

- `data/eFotograf-objava-seznama-na-spletu_11.6.26.xlsx` is the source workbook.
- `data/location-coordinates.json` is the static coordinate cache for exact photographer addresses.
- `data/municipality-coordinates.json` is retained as a fallback source for addresses that cannot be geocoded exactly.
- Multiple photographers at the same coordinate are shown as one marker with a count.

## Rebuild Coordinates

If the Excel workbook changes, rebuild the address cache with:

```bash
python3 scripts/build-location-cache.py
```

The script uses Nominatim/OpenStreetMap at build time. The deployed site only reads the static JSON files.
