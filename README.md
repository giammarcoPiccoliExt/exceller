# Excel Row Editor (GitHub Pages)

Simple front-end app that:

- accepts an `.xlsx` file
- reads all **written (non-empty)** rows
- displays data in an **editable** table
- adds one **numeric value** field per row
- exports edited data as a **new `.xlsx`**

## Run locally

Because this is a static app, you can open `index.html` directly, or use VS Code Live Server.

## Deploy to GitHub Pages

1. Create a GitHub repo and push these files.
2. In GitHub, open **Settings → Pages**.
3. Under **Build and deployment**, choose:
   - **Source**: `Deploy from a branch`
   - **Branch**: `main` (or your default branch), folder `/ (root)`
4. Save, then open the provided Pages URL.

## Notes

- Parsing is done fully in the browser using SheetJS from CDN.
- No backend required.
- Export creates `<original-name>_edited.xlsx`.
- Existing formulas are preserved when formula cells are not edited.
