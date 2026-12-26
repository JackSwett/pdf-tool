# pdf.swett.org

Merges PDFs in the browser. Add files, put them in order, turn pages, choose a
page size if you want one, and save. Files are never uploaded: all the work
happens on the visitor's device.

It's a static page with no build step and nothing to install.

## Files

- `public/index.html`, `style.css` and `app.js` are the page: the file list, the
  options and the preview.
- `public/merge.js` does everything to do with PDFs: opening, merging, turning
  and resizing.
- `public/vendor/` has the two libraries, unchanged from npm.
- `tests/` has the tests, which use the PDFs in `test-pdfs/`.

## How it works

**The preview** is the real merged file, rebuilt after every change, so what you
see is what gets saved.

**Turning** adds to any rotation a page already has.

**Page sizes** scale each page to fit and centre it. Text and lines stay sharp.

**Links, comments, filled-in forms and hidden layers** are kept. If two files use
the same form field name, the second gets a number. Bookmarks are not kept, and
merging breaks digital signatures, as any change to a signed file does.

**Files it can't use** are named with the reason: they need a password, or they're
damaged or incomplete.

**Privacy** is also enforced by the browser: the `Content-Security-Policy` in
`index.html` stops the page's code from contacting any other site.

## Libraries

| Library | Version | License | Used for |
| --- | --- | --- | --- |
| [@cantoo/pdf-lib](https://github.com/cantoo-scribe/pdf-lib) | 2.11.1 | MIT | Merging. A maintained fork of pdf-lib, whose last release was in 2021. |
| [PDF.js](https://github.com/mozilla/pdf.js) (`pdfjs-dist`) | 6.5.438 | Apache 2.0 | Preview. This is the `legacy` build, for older phones. |

PDF.js opens files from strangers, so update it when a security fix comes out. To
update either one, copy the same files from the new npm package and run the tests.

PDF.js's character maps are left out to keep the repository small. Some Chinese,
Japanese and Korean PDFs may be missing text in the preview, but still save
correctly.

## Test and preview

The tests need [Node.js](https://nodejs.org) 22.7 or newer:

    node --test

Any local web server can show the page, for example at http://localhost:8790:

    python -m http.server 8790 --bind 127.0.0.1 --directory public

## Deploy

In the Cloudflare dashboard, create a Worker by importing this repository. Name
it `pdf` to match `wrangler.jsonc`, and use these commands:

- **Build:** `node --test`, so a failing test stops the deploy
- **Deploy:** `npx wrangler deploy`

Every push to `main` then deploys. `swett.org` has to be in the same Cloudflare
account. Deploying creates the DNS record for `pdf.swett.org`.
