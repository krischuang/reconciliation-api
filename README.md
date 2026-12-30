# Spreadsheet Risk Linter API

A hosted HTTP API wrapping the same checks as the [Spreadsheet Model Risk Linter](https://kriskh.gumroad.com/l/naszz)
downloadable tool — for when you want to call it from a script, CI pipeline, or automation
(Zapier, Make, a web app) instead of running a local file.

**Different tradeoff from the downloadable tool, by design**: the downloadable tool's selling
point is "100% local, nothing leaves your machine." This API is the opposite — your file is
uploaded to process it. It is deleted immediately after the response is built; nothing is stored
or logged. Choose whichever fits your use case.

## Usage

```bash
curl -X POST -F "file=@your_model.xlsx" https://krischuang.pythonanywhere.com/lint
```

Returns JSON: `{"count": N, "findings": [{"sheet", "cell", "kind", "message", "severity"}, ...]}`.

## What it checks
Same four checks as the downloadable tool: hardcoded values in formula regions, inconsistent
formulas across a row/column, circular references, and external workbook references. See
`risk_linter.py` for the full implementation — same file as the downloadable product.

## Running locally

```bash
pip install -r requirements.txt
python app.py
```

## License
Source visible for transparency (so you can verify what happens to your data before uploading
anything). Not licensed for redistribution as a competing hosted service.
