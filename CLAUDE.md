# Feijó Lab website: notes for Claude

The site owner is not a programmer. Use plain language, give click-by-click steps, and avoid jargon.

## How it works
- Content lives in a Google Sheet (address in `.github/workflows/publish.yml`), edited by the lab. Its "Start here" tab explains each kind of update.
- `build.py` turns the sheet into pages. `assets/` holds the design, `photos/` the pictures from the old site.
- `.github/workflows/publish.yml` publishes to GitHub Pages daily, on every push to `main`, and from the "Run workflow" button.
- The address is www.feijolab.com: a `www` CNAME record pointing to `andefeijo.github.io`. The site used to be on Google Sites.

## Working on it
- Content changes belong in the Google Sheet, not here. `content/backup/` is written automatically as a history; do not edit it. `content/lab-content.xlsx` is the original import and is used only when `SHEET_URL` is empty.
- Design, layout and menu changes go in `assets/` and `build.py`. Test with `pip install -r requirements.txt` and `python build.py`, then look at `_site/` on desktop and phone.
- Pushing to `main` updates the public website. Show the owner design changes before pushing.
- The look the owner chose: the pale "Mist" colors at the top of `assets/style.css`, EB Garamond headlines, Lato text, and the front page title on top of the photo. The site is light only.
- Front page opening sentence: the `Opening sentence` row in the Settings tab; `build.py` has a default for when the row is missing.
- Latin names in paper titles go italic from the `GENERA` list in `build.py`, or with `*asterisks*` in the sheet.
- `python build.py --preview` makes a one-page preview in `_preview/`.
- If the sheet is not shared as "Anyone with the link, Viewer", publishing stops and the current site stays up.

## Not yet tried with live data
- Adding a paper from only its DOI (Crossref lookup).
- Adding a photo from a Google Drive share link.
