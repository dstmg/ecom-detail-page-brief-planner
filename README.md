# ecom-detail-page-brief-planner

电商详情页顾虑顺序 Brief Skill：把买家评价、问大家、产品资料和竞品详情页素材，转成一份可交付的详情页改版 Brief。

它不是“详情页越长越好”的模板工具，而是先判断买家真正卡在哪里，再决定每一屏详情页应该回答什么问题。

当前版本：`v1.0.0`

## Status

This is a first public release package.

It has passed local smoke tests on two real internal samples and a synthetic minimal regression case. The buyer-concern ranking is heuristic and evidence-based, not a guarantee of platform conversion performance.

## What It Generates

Default output:

```text
详情页顾虑顺序BriefSkill输出/
├─ 详情页顾虑顺序Brief报告.html
├─ 详情页顾虑顺序Brief.md
├─ detail_brief.json
└─ assets/
```

The HTML report includes:

1. Dashboard overview
2. Top buyer concern
3. Review vs. Q&A source split
4. 12-screen detail-page task chain
5. Prompt Brief for downstream image generation
6. Evidence index
7. Filtered competitor detail-page module preview

Optional CSV tables are exported only when `--export-csv` is used.

## Inputs

Recommended folder structure:

```text
sample/
├─ 00-评价和问大家/
├─ 01-竞品详情页图/
├─ 02-产品资料/
└─ 03-自家当前详情页_可选/
```

Supported files:

- `.xlsx`, `.csv`, `.txt`, `.md` for reviews, buyer Q&A, and product facts
- `.jpg`, `.jpeg`, `.png`, `.webp`, or `.zip` containing image files for competitor/self detail pages

Self detail pages are optional. If missing, the report states the boundary instead of inventing a comparison.

## Usage

```powershell
python scripts/ecom_detail_page_brief.py --input-dir ".\examples\sample" --output-dir ".\out\sample"
```

Optional product name override:

```powershell
python scripts/ecom_detail_page_brief.py --input-dir ".\examples\sample" --output-dir ".\out\sample" --product-name "户外速开帐篷"
```

Optional CSV export:

```powershell
python scripts/ecom_detail_page_brief.py --input-dir ".\examples\sample" --output-dir ".\out\sample" --export-csv
```

## Minimal Regression Test

The public regression test creates synthetic review/Q&A/product files and synthetic detail-page images, runs the renderer, and checks the output contract.

```powershell
python tests/run_min_regression.py
```

Expected result:

- HTML / Markdown / JSON are generated
- default run does not create CSV tables
- top concern is detected from synthetic buyer text
- screen 06 maps to specification/purchase-cost concern
- prompt brief mapping is not misplaced
- non-detail banner images are filtered from preview

## Data Compliance

Do not publish raw exports from real shops, buyers, or competitors.

Before sharing examples publicly:

- remove buyer nicknames
- remove product IDs and shop names
- avoid redistributing competitor images
- use synthetic or heavily rewritten sample text
- do not include private, logged-in, or access-restricted data

See [DISCLAIMER.md](DISCLAIMER.md).

## License

MIT. See [LICENSE](LICENSE).
