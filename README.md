# Market Return Screener

Load any number of raw MOC Excel files, pick the division (DETS / FOODS / PP), search by retailer code, name, SAT no or bill no, and download the market return PDF. The PDF file name is the header text you type.

Everything runs in the browser. The Excel files are never uploaded anywhere.

## Files (keep all three in the same folder)

- `index.html` - the page
- `style.css` - the styling
- `script.js` - the logic

## Publish on GitHub Pages

1. Create a new repository on GitHub (for example `market-return`). A free account needs it to be **Public**.
2. Click **Add file > Upload files**, drag in `index.html`, `style.css`, `script.js` and `README.md`, then **Commit changes**.
3. Open **Settings > Pages**.
4. Under **Build and deployment**, set **Source** to **Deploy from a branch**, choose branch **main** and folder **/ (root)**, then **Save**.
5. Wait one to two minutes. The site is then at `https://YOUR-USERNAME.github.io/market-return/`.

## Update later

Replace the changed file in the repository (pencil icon, or upload over it) and commit. If a change does not show, refresh with Ctrl+F5.

## Notes

- The page loads the Excel reader (SheetJS) and the PDF library (jsPDF) from cdnjs, so it needs an internet connection.
- If the same SAT no appears in more than one loaded file, only the first copy is kept.
- No data is stored in the repository. Only the page code is public.
