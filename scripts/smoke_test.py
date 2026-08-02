from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def run_case(script: Path, sample: Path, output: Path) -> dict:
    subprocess.run(
        [sys.executable, str(script), "--input-dir", str(sample), "--output-dir", str(output)],
        check=True,
        text=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    required = [
        output / "详情页顾虑顺序Brief报告.html",
        output / "详情页顾虑顺序Brief.md",
        output / "detail_brief.json",
    ]
    for path in required:
        if not path.exists():
            raise AssertionError(f"missing output: {path}")
    forbidden = [
        output / "concern_summary.csv",
        output / "detail_page_brief_12_screens.csv",
        output / "detail_page_image_prompts.csv",
        output / "内部表格_可选",
    ]
    for path in forbidden:
        if path.exists():
            raise AssertionError(f"default run should not create optional table output: {path}")
    with (output / "detail_brief.json").open("r", encoding="utf-8") as file:
        return json.load(file)


def assert_common(data: dict) -> None:
    brief = data["brief"]
    prompts = data["image_prompts"]
    if len(brief) != 12:
        raise AssertionError(f"expected 12 screens, got {len(brief)}")
    if brief[5]["屏幕任务"] != "规格/SKU选择":
        raise AssertionError("screen 06 should be specification/SKU choice")
    if brief[5]["回答的顾虑"] != "规格选择与购买成本":
        raise AssertionError("screen 06 should answer specification/purchase-cost concern")
    prompt_map = {row["图位"]: row["回答顾虑"] for row in prompts}
    if prompt_map.get("规格选择图") != "规格选择与购买成本":
        raise AssertionError("specification prompt should answer specification/purchase-cost concern")
    if "detail_images" not in "\n".join(data.get("display_images", [])):
        raise AssertionError("display images should be recorded")


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--sample1", required=True, help="Flour/baking sample folder")
    parser.add_argument("--sample2", required=True, help="Tent/outdoor sample folder")
    parser.add_argument("--keep-output", action="store_true")
    args = parser.parse_args()

    script = Path(__file__).with_name("ecom_detail_page_brief.py")
    temp_root = Path(tempfile.mkdtemp(prefix="ecom_detail_brief_smoke_"))
    try:
        data1 = run_case(script, Path(args.sample1), temp_root / "sample1")
        data2 = run_case(script, Path(args.sample2), temp_root / "sample2")
        assert_common(data1)
        assert_common(data2)

        top1 = data1["concerns"][0]["name"]
        top2 = data2["concerns"][0]["name"]
        if top1 != "保存包装是否可靠":
            raise AssertionError(f"sample1 expected 保存包装是否可靠, got {top1}")
        if top2 != "操作步骤是否简单":
            raise AssertionError(f"sample2 expected 操作步骤是否简单, got {top2}")
        if data2.get("skipped_preview_image_count", 0) < 1:
            raise AssertionError("sample2 should filter non-detail preview images")

        print("smoke test passed")
        print(json.dumps({
            "sample1_top_concern": top1,
            "sample2_top_concern": top2,
            "sample2_skipped_preview_images": data2.get("skipped_preview_image_count", 0),
            "temp_output": str(temp_root),
        }, ensure_ascii=False, indent=2))
    finally:
        if args.keep_output:
            print(f"kept output: {temp_root}")
        else:
            shutil.rmtree(temp_root, ignore_errors=True)


if __name__ == "__main__":
    main()
