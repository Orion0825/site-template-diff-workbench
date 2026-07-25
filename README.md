# Site Template Diff Workbench

Client-side web app for comparing SOP workbooks and topology decks, then extracting reusable template variables for future branch rollout work.

## What it does

- Upload one sample Excel SOP and one customized Excel SOP
- Upload one sample PowerPoint topology deck and one customized PowerPoint deck
- Optionally upload the other party's build-spec workbook
- Compare visible workbook cells and slide text directly in the browser
- Turn the differences into editable template fields
- Prefill those fields from build-spec rows such as Hostname, Loopback, VLAN IPs, and WAN IPs
- Export Markdown / JSON, or download generated Excel and PowerPoint files with replacements applied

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
- Generated Office files preserve the original workbook/deck structure and replace matching text values in-place.
- Build-spec import currently targets Excel-style tables with columns such as `設定項目`, `實際設備設定內容`, `架構圖顯示內容`, `對點設備`, `中心端 WAN-IP`, and `收付處 WAN-IP`.
