# PSE Press on GitHub Pages and Apache

## Publish to GitHub Pages

Set **Settings → Pages → Source** to **GitHub Actions** once. Every push to `main` builds the Vite site and runs the browser tests. If they pass, the workflow publishes `web/dist/` to [GitHub Pages](https://byu-prism.github.io/psepress/). Check the [workflow runs](https://github.com/BYU-PRISM/psepress/actions/workflows/static-site.yml) for the deployment result. Manual runs produce the Apache ZIP without publishing.

## Recommendation

Keep the existing Streamlit URL as the author entry point during ESCAPE 37 testing. Try this site under a separate path such as `/psepress-test/`. When the publisher accepts the Word output, choose one production URL for authors and update the conference links together.

The static site uses JavaScript and Vite for the interface. The converter still runs Python, through [Pyodide in a Web Worker](https://pyodide.org/en/stable/usage/webworker.html). Apache serves files only. There is no Python or Node service, database, application login, or upload endpoint. The ZIP is opened in the browser. Closing the tab or cancelling conversion discards the worker.

This keeps the same conversion code in both apps, including equations, references, figures, Word styles and editable tables. A native JavaScript port would have to reproduce that behavior. Consider one only if cold-load time or device memory still causes problems after a pilot. Start by comparing generated Word XML and rendered PDFs against the current fixtures, then port one feature at a time.

## Install the prebuilt site

1. Extract the site ZIP into a new directory under the Apache document root. Keep `index.html`, `templates/`, `assets/` and `runtime/` together. Publish only these build outputs and their notices. Leave the source checkout outside the document root.
2. Open the directory URL over HTTPS with a trailing slash. Opening the HTML file from disk will block module loading. Relative URLs support a subdirectory without rewrite rules.
3. Check that Apache serves `.mjs` as JavaScript and `.wasm` as WebAssembly. If needed, use these [mod_mime settings](https://httpd.apache.org/docs/2.4/mod/mod_mime.html#addtype) in the directory configuration or in an allowed `.htaccess` file.

```apache
AddType text/javascript .mjs
AddType application/wasm .wasm
```

4. Check that the site can fetch its own ZIP, JSON and DOCX files. A restrictive content security policy must allow same-origin module workers and WebAssembly compilation. Keep the existing security policy in place and ask the host to scope any needed settings to this directory.
5. Download the ESCAPE template, choose the unchanged ZIP in the converter, convert `main.tex`, then open the result in desktop Word. Check the first-page header, 9 pt body and captions, floating table and exported PDF. Repeat with a real paper containing equations and figures before changing conference links. Keep the previous build for rollback.

## Update a conference

Edit the source checkout and rebuild. The shared [catalog](../conferences.json) contains each display label, name, location and exact Word file. Keep the keys stable. Replace the appropriate DOCX with the approved copy. Check the sample paragraphs and text box before using a new layout. Change the root [keyword list](../PSEkeywords.txt) once. The interface and all four ZIPs will pick it up. Never edit generated copies under `public/` or `dist/`.

**With GitHub** — Choose **Actions → Build PSE Press website → Run workflow**. Select the branch to test. Download the **psepress-apache** artifact from the completed run and extract it to the test directory.

**With Node** — Run in `web/` using Node 22.18 or compatible and npm.

```sh
npm ci
npm run build
npm run preview
```

Use the local URL printed by Vite. For interface development use `npm run dev`. Restart it after changing the catalog or template files. Run `npx playwright install chromium` once, then `npm test` after building. Deploy the contents of [Vite's dist folder](https://vite.dev/guide/static-deploy.html), replacing the previous version as a unit.

## Tradeoffs and pilot checks

- The build occupies about 44 MB. Template downloads work without loading the conversion engine. First conversion fetches about 14 MB of runtime files plus a 3.8–9.5 MB Word template before HTTP compression. The browser can cache these files. Check cold and repeat loads on the intended network.
- Conversion runs off the main thread. An author can cancel or change conferences without waiting for conversion to finish. Large projects consume memory on the author's device. Test on a typical laptop and phone. Extracted archives are limited to 256 MB.
- Use PNG/JPEG figures or provide a same-name raster file for EPS. The browser build has no Ghostscript service. Wide text boxes cannot flow across pages. Split very tall tables and check pagination in Word.
- The ZIPs include the source project's existing fonts. Confirm the publisher's distribution arrangements before publishing on a new host.
- Local tests cover all four round trips in Chrome and mobile layout. The target Apache configuration, actual network speed and hosted GitHub Actions workflow still need a pilot.
