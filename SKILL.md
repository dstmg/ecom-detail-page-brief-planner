---
name: ecom-detail-page-brief-planner
description: Convert ecommerce reviews, buyer Q&A, competitor detail-page images, and product facts into a screen-by-screen detail-page brief. Use when the task is to decide detail-page content order, map buyer concerns to page sections, create a 10-12 screen detail-page plan, or generate AI image prompts for each detail-page screen before design or image generation.
---

# Ecom Detail Page Brief Planner

Use this skill to turn buyer feedback and competitor detail-page material into a practical detail-page planning report.

The skill does not generate final images. It creates the decision layer before image generation: what each screen should answer, what evidence it should show, and what prompt can be handed to an image-generation workflow.

## Input Folder

Prefer this folder structure:

```text
sample/
  00-评价和问大家/
  01-竞品详情页图/
  02-产品资料/
  03-自家当前详情页_可选/
```

Supported files:

- `.xlsx` / `.csv` / `.txt` / `.md` for reviews, buyer Q&A, and product facts.
- `.jpg` / `.jpeg` / `.png` / `.webp` or `.zip` containing those image types for competitor and self detail-page images.
- Self detail-page files are optional. If missing, state the gap and still build the brief from available evidence.

## Workflow

1. Read `references/detail_page_method.md` when making judgment calls about page order or module roles.
2. Run the script:

```powershell
python scripts/ecom_detail_page_brief.py --input-dir "<sample-folder>" --output-dir "<output-folder>"
```

Optional:

```powershell
python scripts/ecom_detail_page_brief.py --input-dir "<sample-folder>" --output-dir "<output-folder>" --product-name "产品名"
```

Export optional CSV tables only when another workflow needs spreadsheet data:

```powershell
python scripts/ecom_detail_page_brief.py --input-dir "<sample-folder>" --output-dir "<output-folder>" --export-csv
```

3. Inspect the generated HTML first. It should clearly answer:
   - What buyer concerns are most important?
   - Which detail-page screens should appear first?
   - What should each screen prove or explain?
   - Which prompts can be handed to the downstream detail-page image workflow?
4. If the report feels generic, improve the input evidence before changing the output:
   - Add more Q&A when the buying hesitation is unclear.
   - Add competitor detail-page images when screen order lacks reference.
   - Add product facts when proof points or parameters are missing.

## Outputs

The script produces a compact delivery set by default:

- `详情页顾虑顺序Brief报告.html`: main delivery report.
- `详情页顾虑顺序Brief.md`: readable brief.
- `detail_brief.json`: structured data for reuse by other scripts.

The HTML report must contain the buyer concern ranking, 12-screen page brief, prompt brief, and evidence index. Do not force users to open separate tables to understand the result.

With `--export-csv`, the script also writes optional spreadsheet files into `内部表格_可选/` for automation or secondary analysis.

Do not put channel-specific publishing copy inside the skill output. Keep the result as a reusable ecommerce operation deliverable.

## Validation

Run the smoke test when two representative sample folders are available:

```powershell
python scripts/smoke_test.py --sample1 "<flour-or-packaging-concern-sample>" --sample2 "<tent-or-operation-concern-sample>"
```

The smoke test checks the required outputs, default no-CSV behavior, 12-screen mapping, prompt mapping, and category-specific top concerns.

## Quality Bar

- Each screen should answer one buyer question, not just display one seller claim.
- Page order should follow hesitation intensity: result promise, pain point, mechanism, evidence, selection, use, comparison, logistics, service, close.
- Use buyer Q&A and reviews together. They are both buyer uncertainty signals.
- Do not hard-code category assumptions. Infer product context from input, but keep wording general when evidence is weak.
- Make prompt output concrete enough for an image workflow: screen role, visual composition, text emphasis, evidence to show, and banned expressions.
