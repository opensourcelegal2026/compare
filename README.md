# Open Source Legal Tools

Free, self-hostable tools for legal document work. First tool:

## Compare — free Word document redline

Upload two versions of a Word document, get a Litera-style redline: the document rendered as it
really looks, with **red strikethrough** for deleted text, **blue underline** for inserted text,
and **green** for paragraphs that moved. Download a Word file with real tracked changes (accept
and reject work in anyone's copy of Word), or save the marked-up view as a PDF.

**Live version:** https://redline-compare.vercel.app · Try it with no upload: [see a sample](https://redline-compare.vercel.app/?sample=formatted)

![example blackline output](docs/example-blackline.png)

## Features

- **Faithful view** — the browser renders the actual document (numbering, indentation, fonts,
  tables, footnotes), not a text dump.
- **Real tracked changes** — the downloaded `.docx` uses native Word revision marks, so
  accept/reject works normally, at word-level granularity.
- **Move detection** — a paragraph deleted in one place and reinserted verbatim elsewhere shows
  green at both spots (the Litera convention). Paragraphs that look moved *and* edited are
  reported separately.
- **Change navigation** — a numbered change list with previous/next buttons (also `n`/`p` or
  arrow keys), and a filter that skips table-of-contents churn.
- **Margin change lines** — Litera-style vertical bars in the page margin beside every line that
  contains a change, computed from the real rendered lines (toggle in the toolbar, on by default,
  included when you save as PDF). The downloaded Word redline gets Word's own native change bars
  automatically, since it uses real tracked changes.
- **Beyond the body text** (reported in panels, not marked inside the Word file): footnote text
  changes, header/footer changes, and formatting-only changes (text identical, look different).
- **Nothing stored** — documents are compared in memory and thrown away. There is no database,
  no upload bucket, no logging of content.

## The correctness guarantee

Every comparison verifies itself before you see it. The engine simulates clicking
**accept all changes** and checks the result is character-for-character identical to the new
draft, then simulates **reject all changes** and checks the result is identical to the old
draft. If either check fails, the tool refuses to return a redline rather than return a wrong
one. This runs on every request — it is not a test suite you have to trust, it is a property of
every answer.

## Run it yourself

### Locally (no accounts, one dependency)

```bash
pip3 install lxml
python3 local_server.py
# open http://localhost:8000
```

Everything stays on your machine — the right way to compare privileged documents.

### Deploy your own copy to Vercel

```bash
npm i -g vercel
vercel deploy --prod        # from the repo root
```

The included `vercel.json` sets a 60-second function limit and no-index headers.

### Command line (no browser at all)

```bash
cd cli
python3 compare_docx.py --old "old draft.docx" --new "new draft.docx" --out "deal compare"
```

Writes `deal compare.docx` (tracked changes) and `deal compare.pdf` (the colored blackline — the
PDF step needs [LibreOffice](https://www.libreoffice.org) installed; pass `--no-pdf` to skip it).
The console also prints the footnote/header/formatting reports in plain text.

## API

`POST /api/compare` with JSON:

```json
{ "old": "<base64 .docx>", "new": "<base64 .docx>", "author": "optional name for the markup" }
```

Returns JSON:

| field       | meaning                                                                    |
|-------------|----------------------------------------------------------------------------|
| `docx`      | base64 `.docx` — the new draft with native tracked changes                 |
| `blackline` | base64 `.docx` — same changes baked in as red/blue/green formatting        |
| `stats`     | characters inserted/deleted, paragraphs changed, moves, % changed, etc.    |
| `verify`    | the accept-all / reject-all character-exact check results                  |
| `reports`   | footnote changes, header/footer changes, formatting-only, likely moves     |
| `html`      | plain-text fallback rendering (used if the faithful viewer can't render)   |

Errors come back as `{ "ok": false, "error": "plain-English message" }`.

## What's compared — and what isn't

- Body text, including tables, word by word. Table rows are paired by similarity, cells compared
  individually.
- Footnote and header/footer text are compared and **reported**, but not marked inside the Word
  redline. Formatting-only changes likewise.
- On-screen page breaks are approximate; Word repaginates the downloaded file exactly.
- Files up to 1.5 MB each. Both drafts must have earlier tracked changes accepted or rejected
  first (the tool refuses otherwise, so nothing is silently misread). Documents using Word
  content controls are refused rather than mangled.

## How it works

1. Both `.docx` files are parsed and body paragraphs/tables aligned by text similarity
   (`difflib`, with similarity-based pairing inside changed blocks).
2. Changed paragraph pairs get a word-level diff; unchanged paragraphs pass through byte-exact.
   Very long paragraphs use a two-level diff (sentence-anchored segments, then words) to stay fast.
3. Differences are written as native OOXML revision marks (`w:ins` / `w:del`); exact paragraph
   moves are tagged so the blackline can color them green.
4. The accept-all and reject-all simulations run and must reproduce the two inputs exactly.
5. A "flattened" copy converts the revision marks into colored character formatting, which the
   browser renders faithfully with [docx-preview](https://github.com/VolodymyrBaydalka/docxjs)
   (vendored in `lib/`).

The whole engine is one dependency-light Python file: [`api/compare.py`](api/compare.py).
The CLI in [`cli/`](cli/) is generated from the same engine.

## License

MIT — see [LICENSE](LICENSE).

Vibe coded with [Claude Code](https://claude.com/claude-code).
