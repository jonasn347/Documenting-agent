# sap-bpml-excel

A Mistral Agents SDK agent that converts SAP JSON/XML system files into an Excel BPML workbook.

## Runtime

Upload only the JSON/XML system files in Vibe. The APQC PCF 8.0 workbook and BPML variant 1 example are packaged in `references/`; they do not need to be uploaded again.

The generated workbook is written to `/workspace/output/BPML.xlsx` by default and contains:

- `BPML`: process mappings using the example workbook's L1-L8 columns.
- `Review`: empty datasets, duplicates, conflicting extracts, and mappings that need review.
- `System Info`: metadata parsed from the uploaded XML and JSON files.
- `Attribution`: the APQC PCF notice.

## Development

```bash
uv run pytest
uv run --env-file .env agents info
uv run --env-file .env agents chat
```

Set `MISTRAL_API_KEY` in `.env` or your shell. `.env` is git-ignored; never commit it.

See `references/ATTRIBUTION.md` for reference workbook licensing.
