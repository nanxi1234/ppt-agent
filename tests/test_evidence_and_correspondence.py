from src.evidence import (
    analyze_coverage,
    check_trial_correspondence,
    compact_evidence_map,
    extract_evidence_index,
)
from src.models import Outline, SourceBundle, SourceSection, TableAsset
from src.planner import numeric_facts


def _clinical_bundle() -> SourceBundle:
    sec_os = SourceSection(
        section_id="sec_os",
        source_id="src_1",
        title="佐妥昔单抗 · 第 2 页 · SPOTLIGHT 与 GLOW 总生存期",
        content_markdown=(
            "### 左栏\n"
            "SPOTLIGHT 最终分析显示 mOS: 18.2 vs 15.6 个月，HR=0.78 (95% CI 0.64-0.95)。\n\n"
            "### 右栏\n"
            "GLOW 最终分析显示 mOS: 14.3 vs 12.2 个月，HR=0.77 (95% CI 0.62-0.96)。"
        ),
        related_table_ids=["tbl_spotlight", "tbl_glow"],
    )
    tbl_spotlight = TableAsset(
        table_id="tbl_spotlight",
        source_id="src_1",
        title="佐妥昔单抗 · 第 2 页 · 左栏 · SPOTLIGHT 长期随访",
        headers=["终点", "佐妥昔单抗组", "安慰剂组"],
        rows=[["mOS（月）", "18.2", "15.6"], ["24个月OS率", "39%", "28%"]],
    )
    tbl_glow = TableAsset(
        table_id="tbl_glow",
        source_id="src_1",
        title="佐妥昔单抗 · 第 2 页 · 右栏 · GLOW 长期随访",
        headers=["终点", "佐妥昔单抗组", "安慰剂组"],
        rows=[["mOS（月）", "14.3", "12.2"], ["24个月OS率", "29%", "17%"]],
    )
    tbl_safety = TableAsset(
        table_id="tbl_safety",
        source_id="src_1",
        title="佐妥昔单抗 · 第 4 页 · 合并安全性汇总",
        headers=["不良事件", "任何级别", "≥3级"],
        rows=[["恶心", "76.0%", "12.4%"], ["呕吐", "66.8%", "14.2%"]],
    )
    return SourceBundle(
        bundle_id="clinical_fixture",
        sections=[sec_os],
        tables=[tbl_spotlight, tbl_glow, tbl_safety],
    )


def test_evidence_index_records_page_lane_study_arm_endpoint_safety_and_cell_ref():
    bundle = _clinical_bundle()
    entries = extract_evidence_index(bundle)
    assert entries

    # Lane-level prose entries
    left_spotlight = [e for e in entries if e.lane == "左栏" and e.study == "SPOTLIGHT" and not e.table_id]
    right_glow = [e for e in entries if e.lane == "右栏" and e.study == "GLOW" and not e.table_id]
    assert left_spotlight and right_glow

    # Table cell-level entries with cell_ref and safety grade
    safety_grade3 = [
        e for e in entries
        if e.table_id == "tbl_safety" and "≥3级" in e.safety_grade and e.value == "12.4%"
    ]
    assert len(safety_grade3) == 1
    assert safety_grade3[0].cell_ref.startswith("R1C3")
    assert "第 4 页" in safety_grade3[0].source_page

    # Compact map is serializable and non-empty
    compact = compact_evidence_map(entries)
    assert compact and all(isinstance(item, dict) for item in compact)


def test_outline_coverage_flags_unused_key_tables():
    bundle = _clinical_bundle()
    outline = Outline(
        deck_title="佐妥昔单抗临床进展",
        slides=[{
            "title": "总生存期对比",
            "template_slide_index": 0,
            "section_ids": ["sec_os"],
            "table_ids": ["tbl_spotlight", "tbl_glow"],
        }],
    )
    report = analyze_coverage(bundle, outline)
    assert report.total_key_tables == 3
    assert report.covered_key_tables == 2
    assert [t["table_id"] for t in report.unused_tables] == ["tbl_safety"]
    assert len(report.warnings) == 1
    assert "tbl_safety" in report.warnings[0]

    # When ignored_table_ids excludes tbl_safety, no warning is emitted
    clean_report = analyze_coverage(bundle, outline, ignored_table_ids={"tbl_safety"})
    assert clean_report.warnings == []


def test_trial_correspondence_detects_cross_study_endpoint_and_ci_mismatches():
    bundle = _clinical_bundle()
    sections = bundle.sections
    tables = [t for t in bundle.tables if t.table_id in ("tbl_spotlight", "tbl_glow")]

    # Valid dual-trial text should produce zero warnings
    valid = [
        "SPOTLIGHT 最终分析 mOS 为 18.2 vs 15.6 个月，HR=0.78 (95% CI 0.64-0.95)。",
        "GLOW 最终分析 mOS 为 14.3 vs 12.2 个月，HR=0.77 (95% CI 0.62-0.96)。",
    ]
    assert check_trial_correspondence(valid, sections, tables, numeric_facts) == []

    # 1. Cross-study numeric bleed: SPOTLIGHT sentence citing GLOW's 14.3
    bleed = ["SPOTLIGHT 中位总生存达到 14.3 个月。"]
    bleed_warnings = check_trial_correspondence(bleed, sections, tables, numeric_facts)
    assert any("SPOTLIGHT" in w and "GLOW" in w for w in bleed_warnings)

    # 2. Endpoint label swap: mPFS instead of mOS for 18.2 vs 15.6
    swapped = ["SPOTLIGHT 中 mPFS: 18.2 vs 15.6 个月。"]
    swap_warnings = check_trial_correspondence(swapped, sections, tables, numeric_facts)
    assert any("PFS" in w and "OS" in w for w in swap_warnings)

    # 3. HR + CI tuple mismatch: mixing SPOTLIGHT HR 0.78 with GLOW CI (0.62, 0.96)
    mixed_ci = ["SPOTLIGHT 总生存 HR=0.78 (95% CI 0.62-0.96)。"]
    ci_warnings = check_trial_correspondence(mixed_ci, sections, tables, numeric_facts)
    assert any("置信区间" in w for w in ci_warnings)
