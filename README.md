# Math Shortcode Editor — Word Add-in

Turns your MathJax shortcode lab into a small modal inside Word (Online or
Desktop), reached from a ribbon button, with the same live preview, that
inserts the equation as an image at your cursor.

## What's in here

```
manifest.xml              Add-in manifest — registers the ribbon button
functions/functions.html   Invisible "function file" that Word loads
functions/functions.js     Opens the dialog; inserts the result into the doc
dialog/mathdialog.html     The modal itself — your full shortcode engine +
                           live preview + Insert/Cancel
assets/icon-*.png          Ribbon icons
```

## How it works

1. You click **Insert Equation** on the Home ribbon tab.
2. A modal dialog pops up (Office's `Dialog API`) — same layout/engine as
   your original "CB Output" mode: type shortcodes, see it render live.
3. Click **Insert**. The dialog measures the rendered equation's true visual
   bounds (same technique as your existing "Save as SVG" button) and hands
   the SVG markup back to the add-in.
4. The add-in tries to insert that as a native vector picture. Word Online's
   support for SVG through the Add-in API has historically been inconsistent,
   so if that's rejected, it automatically rasterizes the same SVG to a
   high-resolution (4x) PNG on an offscreen canvas and inserts that instead —
   crisp at normal reading zoom either way, and this path always works.

## 1. Host the files

You said you already have somewhere to host static files (GitHub Pages, your
own server, etc.) — put the whole folder up preserving the structure above,
over HTTPS. Example for GitHub Pages:

```bash
# from inside this folder
git init
git add .
git commit -m "math word add-in"
git branch -M main
git remote add origin https://github.com/YOUR-USER/math-word-addin.git
git push -u origin main
# then in the repo settings, enable Pages for the main branch
```

You'll end up with a base URL like:
`https://YOUR-USER.github.io/math-word-addin/`

## 2. Point the manifest at your real URL

Open `manifest.xml` and replace every occurrence of `https://YOUR-DOMAIN`
with your actual hosted base URL (from step 1). There are 7 occurrences:
`IconUrl`, `HighResolutionIconUrl`, `SupportUrl`, `AppDomain`,
`SourceLocation`, the three `bt:Image` resources, and `Functions.Url`.

Also open `functions/functions.js` and replace the one occurrence of
`https://YOUR-DOMAIN/dialog/mathdialog.html` with your real dialog URL.

Also replace the placeholder `<Id>` GUID in `manifest.xml` with a fresh one
of your own (any UUID v4 generator works) — this uniquely identifies your
add-in so it doesn't collide with anyone else's.

Re-upload the changed files to your host.

## 3. Sideload it into Word Online

1. Open a document at word.office.com (or new.office.com/word).
2. **Insert** tab → **Add-ins** → **More Add-ins**.
3. In the dialog, go to **My Add-ins** → **Upload My Add-in**.
4. Browse to your local `manifest.xml` and upload it.
5. A new **Home** tab group called **Math** appears with an
   **Insert Equation** button.

For Word Desktop, the same manifest works via **Insert → Add-ins → Upload My
Add-in**, or for org-wide deployment, publish it through the Microsoft 365
admin center's integrated apps (so everyone on your tenant gets it without
individually uploading).

## Notes / things you may want to tweak

- The modal currently exposes the single "CB Output" shortcode engine (the
  one that handles fractions, roots, matrices, `cases[...]`, `longdiv()[...]`,
  etc.) since that's the one built from your specific shortcodes. The other
  two modes from the original lab (the row-based proof table, and the
  freeform LaTeX box) weren't ported — say the word if you want either added
  as additional tabs inside the modal.
- Preview updates live as you type (250ms debounce), with a manual re-render
  happening automatically whenever MathJax finishes typesetting.
- Multi-line input (systems of equations, aligned steps) works the same as
  in your original tool — one line per equation, `|` to add an explanation
  column, blank `hline` / `---` lines for rules.
- If you'd rather the equation always insert as a raster image (skip the
  native-SVG attempt entirely), delete the `try { ... } catch` block in
  `insertEquation()` in `functions.js` and just call `svgToPngBase64`
  directly — one less round trip if you find the SVG attempt never succeeds
  in your environment anyway.
