#!/usr/bin/env python3
"""对比原始 PPT 与重建 PPT 的还原度。"""
import json
import sys
from pathlib import Path

# 确保能导入 pptdsl
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from pptdsl import PPTXParser


def get_text_from_shape(shape: dict) -> str:
    """从 shape 中提取所有文本。"""
    text_parts = []
    tf = shape.get("text_frame") or shape.get("shape", {}).get("text_frame")
    if not tf:
        return ""
    for p in tf.get("paragraphs", []):
        for r in p.get("runs", []):
            text_parts.append(r.get("text", ""))
    return "".join(text_parts).strip()


def get_slide_summary(data: dict) -> list[dict]:
    """返回每页的摘要：layout、shape 数量、文本片段。"""
    summaries = []
    for slide in data.get("slides", []):
        layout_name = slide.get("layout", {}).get("name", "")
        shapes = slide.get("shapes", [])
        shape_count = len(shapes)
        texts = []
        for s in shapes:
            t = get_text_from_shape(s)
            if t:
                texts.append(t[:60] + ("..." if len(t) > 60 else ""))
        summaries.append({
            "layout": layout_name,
            "shape_count": shape_count,
            "text_previews": texts[:5],
        })
    return summaries


def main():
    base = Path(__file__).resolve().parent.parent
    original_path = base / "examples" / "TAPEX.pptx"
    rebuilt_path = base / "rebuilt.pptx"

    if not original_path.exists():
        print(f"原始文件不存在: {original_path}")
        return 1
    if not rebuilt_path.exists():
        print(f"重建文件不存在: {rebuilt_path}")
        return 1

    print("正在解析原始 PPT...")
    orig_parser = PPTXParser(str(original_path))
    orig_data = orig_parser.parse()

    print("正在解析重建 PPT...")
    reb_parser = PPTXParser(str(rebuilt_path))
    reb_data = reb_parser.parse()

    orig_summaries = get_slide_summary(orig_data)
    reb_summaries = get_slide_summary(reb_data)

    n_orig = len(orig_summaries)
    n_reb = len(reb_summaries)

    print("\n========== 对比报告 ==========\n")
    print(f"幻灯片数量: 原始 {n_orig} vs 重建 {n_reb} {'✓' if n_orig == n_reb else '✗'}\n")

    # 幻灯片尺寸
    ss_orig = orig_data.get("slide_size", {})
    ss_reb = reb_data.get("slide_size", {})
    print(f"幻灯片尺寸: 原始 width={ss_orig.get('width')} height={ss_orig.get('height')}")
    print(f"           重建 width={ss_reb.get('width')} height={ss_reb.get('height')}")
    if ss_orig != ss_reb:
        print("  → 尺寸不一致\n")
    else:
        print("  → 一致\n")

    # 逐页对比
    diff_slides = []
    for i in range(max(n_orig, n_reb)):
        o = orig_summaries[i] if i < n_orig else None
        r = reb_summaries[i] if i < n_reb else None
        if o is None or r is None:
            diff_slides.append((i + 1, "页数不一致", o, r))
            continue
        issues = []
        if o["layout"] != r["layout"]:
            issues.append(f"layout: 原「{o['layout']}」 vs 建「{r['layout']}」")
        if o["shape_count"] != r["shape_count"]:
            issues.append(f"shape 数: 原 {o['shape_count']} vs 建 {r['shape_count']}")
        if issues:
            diff_slides.append((i + 1, "; ".join(issues), o, r))

    if diff_slides:
        print("逐页差异（仅列出有差异的页）:")
        for idx, msg, o, r in diff_slides[:20]:
            print(f"  第 {idx} 页: {msg}")
            if o and r and o.get("text_previews") != r.get("text_previews"):
                print(f"    原始文本预览: {o.get('text_previews', [])[:3]}")
                print(f"    重建文本预览: {r.get('text_previews', [])[:3]}")
        if len(diff_slides) > 20:
            print(f"  ... 共 {len(diff_slides)} 页有差异")
    else:
        print("逐页摘要无差异（仅对比了 layout、shape 数量与文本预览）。")

    # 统计：有多少页 layout 不一致
    layout_mismatch = sum(1 for i in range(min(n_orig, n_reb))
                          if orig_summaries[i]["layout"] != reb_summaries[i]["layout"])
    shape_mismatch = sum(1 for i in range(min(n_orig, n_reb))
                         if orig_summaries[i]["shape_count"] != reb_summaries[i]["shape_count"])
    print(f"\n汇总: layout 不一致 {layout_mismatch}/{min(n_orig, n_reb)} 页, "
          f"shape 数不一致 {shape_mismatch}/{min(n_orig, n_reb)} 页")

    return 0


if __name__ == "__main__":
    sys.exit(main())
