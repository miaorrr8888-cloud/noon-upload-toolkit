# FAQ

Frequently asked questions about `noon-upload-toolkit`.

## General

**Q: Is this a Noon scraper?**
A: No. It is not intended to scrape Noon marketplace products. It prepares your own product data for listing.

**Q: Can it upload products to Noon?**
A: Not automatically. The current version generates preparation data (a workbook) and a checklist. Creating or updating the listing is a manual step performed in noon Seller Lab. No live upload has been performed or verified from this repository yet.

**Q: Does it use the Noon API?**
A: No API is called in the current version. It works offline to produce a `.xlsx` workbook. API integration is listed on the roadmap.

**Q: Can it import products from 1688?**
A: Not in the current version. 1688 → Noon data mapping is a roadmap item. The workbook can, however, be filled with products originally sourced from 1688.

**Q: Does it require Noon API credentials?**
A: No. No credentials are needed to generate the workbook. If an API client is added later, real credential values would be kept out of git (read from environment or an ignored local config).

**Q: Is this a GitHub Marketplace app?**
A: No. It is a GitHub open-source project / automation skill. GitHub Marketplace is a separate distribution mechanism for GitHub Apps and Actions.

## Usage

**Q: What Python is required?**
A: Python 3.9+, with `openpyxl` (see `requirements.txt`).

**Q: How do I generate the workbook?**
A:

```bash
pip install -r requirements.txt
python scripts/make_noon_template.py
```

Output: `data/output/noon_product_upload_template.xlsx`. Use `--output <path>` for a custom path.

**Q: Does running the script upload anything to noon?**
A: No. It only generates a preparation spreadsheet. There is no network call or upload.

**Q: The 'Checklist' sheet says pending — what does that mean?**
A: Each row starts at `pending`. Fill in `Result` (for example `pass` / `escalate`) as you review a product against the pass criteria before submitting.

## Data & compliance

**Q: Is the workbook an official noon import template?**
A: No. It is a preparation aid using commonly used listing field names. Validate against the official Seller Lab screens or official exported templates before publishing.

**Q: Which fields are required?**
A: See the `Field Notes` sheet / `docs/FIELD_NOTES.md`. Fields flagged `*` in the sheet are treated as required by the toolkit.
