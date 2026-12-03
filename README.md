# Robin Chung — Resume Website

A static personal resume site (Product / Test Engineer, automotive semiconductors), plus the
downloadable Word resume, PowerPoint deck and LinkedIn profile text, all generated from one file:
**`data/resume.json`**.

The site is plain HTML/CSS/JS with no build framework, so it works on GitHub Pages and also when
`index.html` is opened directly from disk.

## Updating the content

1. Edit `data/resume.json` (the single source of truth).
2. Rebuild everything from the repo root:

   ```bash
   pip install python-docx python-pptx   # first time only, for the Word/PowerPoint builders
   ./tools/build_all.sh
   ```

3. Check `index.html` in a browser, then commit and push.

Never edit the generated files (`data/resume.js`, `data/linkedin.js`, `downloads/*`) by hand;
they are overwritten on every build.

## Publishing with GitHub Pages

1. Push the repo to GitHub.
2. Go to **Settings → Pages**.
3. Under **Build and deployment**, choose **Source: Deploy from a branch**, then
   **Branch: `main`** and folder **`/ (root)`**, and save.
4. The site appears at `https://<username>.github.io/<repo>/` after a minute or two.

The empty `.nojekyll` file tells GitHub Pages to serve the files as-is (no Jekyll processing).

## File map

| Path | What it is |
| --- | --- |
| `index.html` | The website |
| `assets/` | Site styles, scripts and images |
| `data/resume.json` | **Source of truth** — edit this |
| `data/resume.js` | Generated: `window.RESUME = …` so the site works from `file://` |
| `data/linkedin.js` | Generated: `window.LINKEDIN = …` (LinkedIn content shown on the site) |
| `downloads/` | Generated: Word resume, PowerPoint deck, `Robin_Chung_LinkedIn_Profile.txt` |
| `tools/build_all.sh` | Runs every builder below |
| `tools/build_site_data.py` | Writes `data/resume.js` |
| `tools/build_linkedin.py` | Writes the LinkedIn text and `data/linkedin.js` (checks LinkedIn length limits) |
| `tools/build_docx.py` | Writes the Word resume |
| `tools/build_pptx.py` | Writes the PowerPoint deck |

## Confidentiality

**This is a public repository.** Keep internal product codenames, factory/subcontractor names,
test-program IDs, ticket numbers and unvalidated cost figures out of `data/resume.json` and every
other file. The rules recorded in `resume.json` (`confidentialityRule`):

- Use "automotive radar SoC" instead of internal product codes.
- Use "global test factories" instead of specific subcontractor/factory names.
- Use "business line and Quality" instead of internal organization names.
- Use "test-program release" instead of internal test-program version numbers.
- Validate product-lifetime savings, forecast savings, and ongoing/planned results internally before
  external use.

`tools/build_linkedin.py` also fails the build if the LinkedIn text contains any number that does not
already appear in `resume.json`.
