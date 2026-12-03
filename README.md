# Damage MOC Tool

Upload the raw MOC Excel file, pick the division (DETS / FOODS / PP), search by retailer code, name or SAT no, and download the damage claim PDF.

Everything runs in the browser. The Excel file is never uploaded anywhere.

## Publish on GitHub Pages

1. Create a new repository on GitHub (for example `damage-moc-tool`). A free account needs it to be **Public**.
2. Click **Add file > Upload files**, drag in `index.html` and `README.md`, then **Commit changes**.
3. Open **Settings > Pages**.
4. Under **Build and deployment**, set **Source** to **Deploy from a branch**, choose branch **main** and folder **/ (root)**, then **Save**.
5. Wait one to two minutes. The site is then at `https://YOUR-USERNAME.github.io/damage-moc-tool/`.

## Update later

Open `index.html` in the repository, click the pencil icon (or upload a new `index.html` over it) and commit. The site refreshes in a minute or two.

## Notes

- The page loads the Excel reader (SheetJS) and the PDF library (jsPDF) from cdnjs, so it needs an internet connection.
- No data is stored in the repository. Only the page code is public.
