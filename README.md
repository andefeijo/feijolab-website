# Feijó Lab website

All content lives in one spreadsheet. A small script turns it into the website, once a day or whenever you press a button.

## Everyday updates

Edit the Google Sheet. Its first tab, **Start here**, explains every kind of update.

- **New paper:** add a row to Publications and paste only the DOI.
- **News, outreach or press:** add a row to News.
- **People:** add a row to People, or change someone's group to Alumni.
- **Photos:** paste a Google Drive share link into the photo cell.

The site updates every morning. To update it now: GitHub > Actions > Publish website > Run workflow. Each run also lists things to check, such as missing links, repeated links and broken photos.

## One-time setup

1. Put this folder in a GitHub repository whose main branch is called `main`. Free GitHub accounts need the repository to be public for Pages.
2. In the repository, open Settings > Pages and set Source to **GitHub Actions**.
3. Upload `content/lab-content.xlsx` to Google Drive and open it. Choose File > **Save as Google Sheets**.
4. In the new sheet, choose Share > General access > Anyone with the link > Viewer. Give edit access only to lab members who should update the site.
5. In the repository, open Settings > Secrets and variables > Actions > Variables. Add `SHEET_URL` with the sheet's address.
6. Open Actions > Publish website > Run workflow, and check the site at the address it shows.
7. When you are happy with it, open Settings > Pages and enter `www.feijolab.com` as the custom domain. Then, where the domain is registered, point the `www` CNAME record to `YOUR-GITHUB-NAME.github.io`. The Google Site stays online until you change that record, and pointing it back undoes the move.

The addresses `/team`, `/projects`, `/publications`, `/news`, `/media` and `/home` all keep working.

Without a `SHEET_URL`, the site is built from `content/lab-content.xlsx` in this folder.

## For whoever looks after the code

    pip install -r requirements.txt
    python build.py
    python -m http.server -d _site

`build.py` makes the pages, `assets/` holds the design, and `photos/` holds the pictures brought over from the old site.
