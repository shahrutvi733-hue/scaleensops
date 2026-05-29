# Scaleen — Operating SOPs

Internal Standard Operating Procedures, service playbooks, and supporting build pipeline for Scaleen.

> **Audience:** Scaleen team. **Owner:** Founder. **Visibility:** Internal.

---

## Repository structure

```
docs/
  services/                              Service-line SOPs (one file per service)
    performance-marketing.md             Source of truth (markdown — edit this)
    Scaleen-Performance-Marketing-SOP-v1.0.docx   Auto-generated Word doc
    Scaleen-Performance-Marketing-SOP-v1.0.pdf    Auto-generated PDF

scripts/
  build_sop_docs.py                      Markdown -> polished .docx + .pdf
  requirements.txt                       Python deps for the build pipeline
```

## Services index

| Service | Status | Source |
|---|---|---|
| Performance Marketing | v1.0 (Live) | [docs/services/performance-marketing.md](docs/services/performance-marketing.md) |
| SEO | Not started | - |
| Content & Creative | Not started | - |

## Editing workflow

1. **Edit the markdown** in `docs/services/<service>.md`. That is always the source of truth.
2. **Regenerate the formatted docs** using the build script:
   ```bash
   python3 scripts/build_sop_docs.py docs/services/performance-marketing.md
   ```
   This refreshes the matching `.docx` and `.pdf` next to the source.
3. **Commit all three files** (markdown + docx + pdf) so the published versions stay in sync with the source.

## Build pipeline -- first-time setup

The build script needs a few system tools and Python packages.

### System dependencies (one-time)
- [Pandoc](https://pandoc.org/installing.html) -- for markdown -> docx
- Pango + Cairo -- for PDF rendering via WeasyPrint
  - Linux: `dnf install pango cairo gdk-pixbuf2` (Amazon Linux / Fedora) or `apt install libpango-1.0-0 libcairo2 libgdk-pixbuf2.0-0` (Debian / Ubuntu)
  - macOS: `brew install pango cairo gdk-pixbuf`

### Python dependencies
```bash
pip install -r scripts/requirements.txt
```

## Downloading the formatted SOP

You can download either format directly from GitHub:

- **Word (.docx):** open the file in GitHub -> click **Download** (or "Raw" -> save link).
- **PDF:** open the file in GitHub -> click **Download**.

Both formats are auto-generated from the markdown and refreshed by the build script -- you should not hand-edit them.

## Versioning

Each SOP markdown carries a `vX.Y` in its title (e.g. `Internal SOP v1.0`). The build script picks this up and uses it in:
- Output filename
- Cover page
- PDF page footer

Bump the version in the markdown title before regenerating, and note the change in that doc's `Changelog` section.

## Confidentiality

All documents in this repository are **internal and confidential**. Do not share externally without founder approval.
