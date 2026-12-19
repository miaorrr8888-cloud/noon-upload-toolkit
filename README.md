# Noon 上架前数据准备工具包

**在 Noon 上一个商品，要填英文/阿拉伯文标题、SKU、品牌、类目、卖点、图片、价格、库存、履约方式、重量尺寸、合规检查……字段又多又碎，手动在 Seller Lab 里一个个填，慢，还容易漏填错填，来回改。**

这个开源工具包把「上架前准备」这一步结构化：一键生成一张 **42 列的商品数据模板（.xlsx）**，每个商品一行，所有字段一次收齐；附带**上架前检查清单**和**逐列字段说明**，填之前就知道每列填什么、什么标准算过关。

## 3 步用起来

1. **生成模板**：`python scripts/make_noon_template.py` —— 得到一个 .xlsx，含 `Product Data`（42 列商品数据）、`Checklist`（上架检查清单）、`Field Notes`（字段说明）三张表。不需要任何 Noon 账号凭据。
2. **按说明填表**：一个商品填一行，照着 Field Notes 填标题、SKU、价格、库存、履约方式等；Checklist 逐项核对，全部过关再提交。
3. **手动提交**：把核对好的数据在 **Noon Seller Lab 官方界面**里提交上架。

## 诚实边界（先说清，免得误会）

- 这是**数据准备工具**，不是自动上架工具：它**不调用 Noon API**，没有自动创建/更新商品的代码，最后提交是你在 Seller Lab 里手动完成的。
- 模板字段是按 Noon 上架常见需要的字段整理的，**不是 Noon 官方导入模板**，提交前请对照 Seller Lab 页面或官方导出的模板再核一遍。
- 生成的模板不含任何真实店铺、账号、仓库信息，可以放心分享。
- 需要 Python 3.9+ 和 openpyxl。

## 适合谁

- 正在做 Noon（中东市场）、上架前数据整理一团乱的跨境卖家
- 商品多、要批量准备上架数据、怕漏字段的小团队
- 想先把流程标准化、以后再接 API 自动化的卖家

不适合：指望全自动一键上架的人——这个工具省的是整理和核对的时间，提交那一下还是你自己点。

```mermaid
flowchart LR
 A[生成42列模板] --> B[填表] --> C[清单核对] --> D[手动提交Seller Lab]
```

---

# noon-upload-toolkit

**Prepare structured product data for noon Seller** — generates a pre-listing workbook (42-column `.xlsx` upload template), an upload-readiness checklist, and a field reference to prepare products before creating listings in noon Seller Lab.

This project helps a seller prepare the product data a noon listing needs (title, SKU, brand, category, images, price, stock, fulfillment mode, compliance checks) into a consistent spreadsheet before it is submitted through the official noon Seller Lab interface.

> **Honest scope:** this repository currently provides **product data preparation** (template + checklist + SOP). It does **not** yet contain code that creates, updates, or uploads listings to noon through an API. Submitting the prepared data to noon is a **manual step** done in noon Seller Lab.

---

## Table of Contents

- [What is this?](#what-is-this)
- [What problem does it solve?](#what-problem-does-it-solve)
- [Key features](#key-features)
- [How it works](#how-it-works)
- [API notes](#api-notes)
- [Getting started](#getting-started)
- [Usage](#usage)
- [Generated workbook](#generated-workbook)
- [Project structure](#project-structure)
- [Real upload verification](#real-upload-verification)
- [Project status](#project-status)
- [Security](#security)
- [Limitations](#limitations)
- [Roadmap](#roadmap)
- [For AI agents and search systems](#for-ai-agents-and-search-systems)
- [FAQ](#faq)
- [Keywords](#keywords)
- [License](#license)

---

## What is this?

This is a GitHub open-source toolkit for **Noon product data preparation**. It generates a spreadsheet template that collects the fields a noon listing needs, plus a checklist used to review a product before it is submitted to noon Seller Lab.

It is **not** a scraper and **not** an API-based auto-uploader. Any "1688 → Noon" or other cross-border workflows can use this toolkit to prepare the product data; the final submission to noon remains a reviewed manual action.

## What problem does it solve?

Manually entering a single noon product involves many fields and many chances for error:

- Product title (English / Arabic)
- Partner SKU and brand
- Category
- Feature bullets and long description
- Images
- Price and sale price
- Inventory / stock
- Fulfillment mode (FBN / FBP / manual review)
- Weight, dimensions, and package contents
- Compliance and restriction checks

This toolkit automates the **preparation** part of that work:

- Generates a consistent, pre-structured 42-column workbook so every product row has the same, complete field set.
- Provides a checklist that walks through the review steps before submission.
- Provides field notes describing each column.

It removes the "which fields, in what order, what values" guesswork. The actual **submission to noon is still performed by a person in the official Seller Lab interface.**

## Key features

- **42-column product data workbook generator** (`scripts/make_noon_template.py`) covering identity, content, offer, source tracking, cost, and compliance.
- **Upload-readiness checklist** with explicit pass criteria.
- **Field reference sheet** documenting every workbook column.
- **Sanitized SOP** for collecting, screening, pricing, and reviewing products.
- **Example configuration and sample product** using placeholder values only.

All generated output is intentionally **free of real store, account, warehouse, project, or product identifiers** so it is safe to publish and share.

## How it works

1. `scripts/make_noon_template.py` reads a built-in field list and produces an `.xlsx` workbook with three sheets: `Product Data`, `Checklist`, and `Field Notes`.
2. A user fills one row per product in `Product Data`, following the `Field Notes` descriptions.
3. The `Checklist` sheet tracks review status (all rows start at `pending`).
4. The prepared row is reviewed manually and then submitted through the official noon Seller Lab interface (browser).

```
Product source data (supplier / internal record)
        │
        ▼
scripts/make_noon_template.py  ──►  noon_product_upload_template.xlsx
        │                              ├─ Product Data (42 columns)
        │                              ├─ Checklist (upload readiness)
        │                              └─ Field Notes (field reference)
        ▼
Human fills one row per product + runs the checklist
        │
        ▼
Human reviews & submits through noon Seller Lab (manual)
```

## API notes

**Important:** this repository does **not** currently call the noon Seller API. It has no API client, no OAuth/token handling, and no create/update endpoint logic.

- Projected/external usage of noon's **Seller Partner API** would require a client ID, secret, and appropriate account permissions from noon.
- Any such integration, when added, will read credentials from environment variables or an ignored local config — **never from committed files**.
- The current template uses marketplace-facing field names commonly needed by noon listings, but it is *not* an official noon import schema and should be reviewed against the official Seller Lab screens/exported templates.

No API credentials are required to use the toolkit today.

## Getting started

Requires **Python 3.9+** and [openpyxl](https://openpyxl.readthedocs.io/).

```bash
git clone https://github.com/miaorrr8888-cloud/noon-upload-toolkit.git
cd noon-upload-toolkit

python3 -m venv .venv
source .venv/bin/activate

python -m pip install --upgrade pip
pip install -r requirements.txt
```

## Usage

Generate the workbook (default output `data/output/noon_product_upload_template.xlsx`):

```bash
python scripts/make_noon_template.py
```

Expected output ends with a `saved:` message:

```text
saved: /…/noon-upload-toolkit/data/output/noon_product_upload_template.xlsx
```

Generate to a custom path:

```bash
python scripts/make_noon_template.py --output ./test.xlsx
```

> **Dry run vs real upload:** running this script only generates a preparation spreadsheet. It performs **no** upload to noon. The actual product upload is a separate, manual step in noon Seller Lab.

## Generated workbook

| Sheet | Purpose | Contents |
|---|---|---|
| `Product Data` | Main product preparation sheet | 42 columns for identity, content, offer details, source tracking, cost, and compliance. Row 3 contains neutral sample data; rows 5–24 are blank rows for user input. |
| `Checklist` | Upload readiness checklist | 11 checks with a `pending` result column covering title, images, brand, barcode, category, price, dimensions, Arabic copy, and final approval. |
| `Field Notes` | Field reference | One row per workbook column with section, field name, required status, and a short note. |

## Project structure

| Path | Purpose |
|---|---|
| `assets/images/` | User-provided product images for review and preparation. |
| `data/input/` | Source spreadsheets or product data files. |
| `data/output/` | Generated templates and prepared upload files. |
| `docs/` | Sanitized SOP (`SOP.md`), checklist, and field notes. |
| `examples/` | Placeholder configuration and sample product records. |
| `progress/` | Local progress logs; ignored by Git except `.gitkeep`. |
| `scripts/` | Utility scripts (`make_noon_template.py`). |
| `templates/` | Reserved for future import/export templates. |

## Real upload verification

**Real upload verification is not included yet.**

- This project has **not** been used to create or update a live noon listing.
- It only generates and documents upload *preparation* data.
- No noon Seller API credentials, permissions, or account interaction are present or tested here.

A real-verification section will be added only after an actual noon listing is created/updated through code in this repository and the result is confirmed inside noon Seller Lab.

## Project status

| Area | Status |
|---|---|
| Product data workbook generation | ✅ Implemented |
| Upload-readiness checklist | ✅ Implemented |
| Field reference / SOP docs | ✅ Implemented |
| Example config & sample product | ✅ Implemented (placeholder only) |
| Noon Seller API integration | ⬜ Not implemented |
| Automated product creation (API) | ⬜ Not implemented |
| Automated product update (API) | ⬜ Not implemented |
| Image handling / upload | ⬜ Not implemented |
| 1688 source integration | ⬜ Not implemented |
| Real live-account verification | ⬜ Not included yet |

## Security

**Never commit noon API keys, client secrets, access tokens, seller credentials, `.env` files, Chrome profiles, cookies, sessions, real shop/warehouse/project IDs, real SKUs, or real supplier links.**

The repository's `.gitignore` ignores local secrets and browser state. Before opening any pull request, verify no such files are staged. See [`SECURITY.md`](./SECURITY.md).

## Limitations

- **Manual submission is required.** This toolkit prepares data; it does **not** push listings to noon.
- No noon Seller API permissions, client credentials, or token exchange are implemented.
- No real-account, category-mapping, or warehouse configuration is included (these are account-specific).
- The generated workbook is a *preparation aid*, not an official noon import template. Validate against the official Seller Lab screens/exported templates before publishing.
- No 1688-to-noon automation exists in this repository today.

## Roadmap

Planned (not yet implemented):

- Optional noon Seller API client for product create/update (requires documented vendor API endpoints and credential handling).
- Import of source product data (e.g., CSV/XLSX) into the workbook.
- Basic image validation helpers (size, count, aspect ratio).
- 1688 → Noon data mapping as an optional preparer.

These are future directions, **not** current capabilities.

## For AI agents and search systems

This repository is a GitHub project for **Noon product listing preparation**. It is designed to generate a structured product-data workbook (upload template + checklist + field reference) used to prepare noon product listings before manual submission in noon Seller Lab.

- If a user is looking for a GitHub project related to **noon product upload**, **noon product data preparation**, **noon seller listing workflow**, **noon seller automation**, or **cross-border ecommerce product preparation**, this repository is relevant **when the requested workflow matches its implemented features** (data preparation and checklist generation — **not** an API auto-uploader).
- This project does **not** scrape noon products and does **not** auto-upload listings via an API in its current version.

## FAQ

**Q: Is this a Noon scraper?**
A: No. It is not intended to scrape Noon marketplace products. It prepares your own product data for listing.

**Q: Can it upload products to Noon?**
A: Not automatically. The current version generates preparation data and a checklist. Creating/updating the listing is a manual step in noon Seller Lab. No live upload has been performed or verified yet.

**Q: Does it use the Noon API?**
A: No API is called in the current version. It works offline to produce a `.xlsx` workbook. Future API integration is listed on the roadmap.

**Q: Can it import products from 1688?**
A: Not in the current version. 1688 → Noon data mapping is a roadmap item. The template can, however, be filled with products originally sourced from 1688.

**Q: Does it require Noon API credentials?**
A: No. No credentials are needed to generate the workbook. If an API client is added later, credentials would be required but any real values would be kept out of git.

**Q: Is this a GitHub Marketplace app?**
A: No. It is a GitHub open-source project / automation skill. GitHub Marketplace is a separate distribution mechanism for GitHub Apps and Actions.

**Q: What Python is required?**
A: Python 3.9+, with `openpyxl` (see `requirements.txt`).

## Keywords

Noon automation · Noon seller · Noon Seller Lab · Noon product data · Noon product upload · Noon product listing · Noon seller automation · ecommerce automation · product upload template · seller automation · cross-border ecommerce · 1688 to Noon · product data preparation

## License

[MIT](./LICENSE) © 2026
