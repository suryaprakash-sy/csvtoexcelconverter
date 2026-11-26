# SheetConvert – plain HTML / CSS / JavaScript version

Convert CSV files to Excel (XLSX or XLS) entirely in your browser. No build step, no Node.js, no backend.

## Run it

Double-click `index.html`. That's it – it works straight from your disk, even offline.
(Optional local server: `npx serve .` or `python -m http.server 8000`, then open http://localhost:8000.)

## Files

```
index.html            page structure
css/styles.css        design system, responsive layout, light + dark themes
js/helpers.js         constants, formatting, worksheet / file name rules
js/fileValidator.js   CSV validation (extension, empty, size, duplicates)
js/csvParser.js       chunked PapaParse in a Web Worker (main-thread fallback)
js/excelConverter.js  XLSX / XLS building, single / multi-file / ZIP downloads
js/app.js             state, rendering, events, theme switch
js/icons.js           inline SVG icons
vendor/               PapaParse, SheetJS (xlsx-js-style), fflate – bundled locally, no CDN
```

## Features

- Drag-and-drop or browse, multiple CSV files, clear errors for invalid / empty / malformed / duplicate files
- Per-file worksheet names (validated: 31 chars, no `\ / ? * [ ] :`)
- Output XLSX or XLS (BIFF8) with limit checks (XLS: 65,536 rows / 256 columns)
- Header styling, auto column width
- **Convert & Download**: one Excel file per CSV (named after the CSV)
- **Convert & Download as ZIP**: all Excel files in one ZIP
- Download button on every file row
- System / light / night theme switch
- Files never leave your device; only the theme choice is stored in localStorage

## Host it

It is a static site: upload the whole folder to GitHub Pages, Netlify, Vercel, Cloudflare Pages or any web host.
For GitHub Pages: push the folder to a repo, then Settings → Pages → Deploy from a branch → `main` / root.
