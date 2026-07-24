# Site Template Diff Workbench

Client-side web app for comparing SOP workbooks and topology decks, then extracting reusable template variables for future branch rollout work.

## What it does

- Upload one sample Excel SOP and one customized Excel SOP
- Upload one sample PowerPoint topology deck and one customized PowerPoint deck
- Compare visible workbook cells and slide text directly in the browser
- Summarize candidate template variables such as hostnames, WAN IPs, VLAN labels, and room names
- Export the analysis as Markdown or JSON

## Why this version is static

This site is designed for GitHub Pages deployment. Analysis runs fully in the browser, so uploaded Office files do not need to leave the user's machine.

## Local preview

From this directory:

```bash
python3 -m http.server 8000
```

Then open [http://127.0.0.1:8000](http://127.0.0.1:8000).

## Deployment

This folder is intended to be used as a standalone GitHub repository root, or as the publishing root for GitHub Pages.

## Notes

- VLAN sections are treated as label-only template fields.
- Room names are expected to come from explicit site data, such as `room_name`.
