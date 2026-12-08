"""H160-shaped V1.0 regression using a synthetic 30-slide commercial template."""

from hashlib import sha256
from io import BytesIO

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from core.chart_sandbox import ChartSandboxEngine, ChartSeries, ChartSpec
from core.qc_reflector import run_code_quality_gate
from src.local_preview import plan_local_preview
from src.models import SourceBundle, SourceRecord, SourceSection
from src.pptx_builder import build_pptx
from src.template_analyzer import analyze_template
from src.visual_pipeline import VisualPipeline


def _text(slide, left, top, width, text, size=20, height=0.6):
    shape = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    run = shape.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(size)
    return shape


def _add_content_page(prs, number, *, image=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    title = _text(slide, 1.2, 0.7, 9, f"第 {number} 页 · 研究内容", size=28)
    title.name = f"Title {number}"
    body = _text(
        slide, 1.2, 1.7, 7.5,
        "本页呈现来自论文的研究问题、方法关系与可核对实验结论。",
        size=18, height=1.5,
    )
    body.name = f"Body {number}"
    body.text_frame.word_wrap = True
    if image is not None:
        picture = slide.shapes.add_picture(image, Inches(1.4), Inches(3.5), width=Inches(6.8))
        picture.name = f"Landscape scene {number}"
    return slide


def _h160_like_template(path):
    prs = Presentation()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1.1, 2.4, 10, "跨模态论文研究", size=42)
    image_bytes = BytesIO()
    Image.new("RGB", (1600, 900), "#85b5e7").save(image_bytes, "PNG")
    image_bytes.seek(0)
    stock = image_bytes.getvalue()

    for number in range(2, 31):
        image = BytesIO(stock) if number in {21, 24} else None
        slide = _add_content_page(prs, number, image=image)
        if number == 3:
            backing = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(9.2), Inches(5.5), Inches(3.1), Inches(0.9),
            )
            backing.fill.solid()
            backing.fill.fore_color.rgb = RGBColor(0xFF, 0xEF, 0xC4)
            note = _text(slide, 9.35, 5.67, 2.8, "校徽批量替换 · 删除原有校徽", size=10, height=0.55)
            note.name = "Floating vendor note"
            _text(slide, 9.1, 2.2, 2.5, "方法说明", size=12, height=0.3)
            _text(slide, 9.1, 3.0, 2.5, "实验结果", size=12, height=0.3)
        if number == 27:
            _text(slide, 1.2, 4.2, 10, "研究生时光与衷心地感谢我的导师XXX教授", size=26)
        if number == 29:
            _text(slide, 1.2, 4.2, 10, "感谢聆听，敬请批评指正", size=34)
        if number == 30:
            # Replace the ordinary page with a sparse vendor advertisement page.
            sp_tree = slide.shapes._spTree
            for shape in list(slide.shapes):
                sp_tree.remove(shape._element)
            _text(slide, 1.4, 2.1, 8, "扫码观看视频教程", size=28)
            _text(slide, 1.4, 3.1, 8, "HasonPPT 使用说明", size=20)
    prs.save(path)
    return stock


def test_h160_profile_cleaning_stock_hash_closing_and_strip(tmp_path):
    template = tmp_path / "H160-蓝色渐变左侧导航栏毕业答辩PPT模板.pptx"
    stock = _h160_like_template(template)
    profile = analyze_template(template, tmp_path / "profile.json", no_vlm=True)

    assert profile.profile_version == "1.1"
    assert profile.health_report.slide_count == 30
    assert profile.health_report.usable_slide_count > 0
    assert profile.health_report.grade in {"A", "B"}
    assert profile.cleaning.vendor_ad_slides == [29]
    assert profile.cleaning.genre_skipped_slides == [26]
    assert profile.cleaning.closing_slide_index == 28
    assert profile.slides[2].strip_shapes
    assert profile.slides[28].layout_type == "closing"
    stock_slots = [
        slot for index in (20, 23)
        for slot in profile.slides[index].slots
        if slot.must_replace
    ]
    assert len(stock_slots) == 2
    assert all(slot.image_sha256 == sha256(stock).hexdigest() for slot in stock_slots)


def test_h160_chart_engines_render_all_four_templates_offline(tmp_path):
    engine = ChartSandboxEngine(dpi=300)
    base = ChartSpec(
        kind="grouped_bar",
        title="实验对比",
        categories=["模型甲", "模型乙", "模型丙", "模型丁"],
        series=[
            ChartSeries(name="完整模型", values=[91, 89, 94, 92]),
            ChartSeries(name="基线", values=[86, 85, 88, 87]),
        ],
        unit="%",
        width_in=5.4,
        height_in=3,
        baseline=86,
    )
    for kind in ("grouped_bar", "horizontal_bar_delta", "ablation_waterfall", "multi_line_trend"):
        output = engine.render(base.model_copy(update={"kind": kind}), tmp_path / f"{kind}.png")
        with Image.open(output) as image:
            assert image.size == (1620, 900)
            assert round(image.info["dpi"][0]) == 300


def test_h160_local_pipeline_reload_gate_and_notes(tmp_path, monkeypatch):
    template = tmp_path / "H160-like.pptx"
    _h160_like_template(template)
    profile = analyze_template(template, tmp_path / "profile.json", no_vlm=True)
    bundle = SourceBundle(
        bundle_id="h160-e2e",
        sources=[SourceRecord(source_id="src_1", origin="paper.pdf", source_type="pdf", page_count=14)],
        sections=[SourceSection(
            section_id="sec_1",
            source_id="src_1",
            title="实验结果与主要结论",
            page_number=9,
            content_markdown="完整模型在三个公开基准上稳定优于基线，跨模态冲突样本上的提升最明显。",
        )],
    )
    plan = plan_local_preview(profile, bundle)
    plan = VisualPipeline(tmp_path / "visuals-work").prepare(
        profile, bundle, plan, allow_remote_visuals=False
    )
    output = tmp_path / "v1-h160-output.pptx"
    build_pptx(template, profile, bundle, plan, output)

    gate = run_code_quality_gate(output, profile, plan)
    assert gate.reloaded_slides > 0
    assert gate.passed, gate.errors
    assert gate.leftover_hits == 0
    assert gate.unreplaced_stock_photos == 0
    assert gate.nav_highlight_mismatches == 0
    assert gate.notes_populated_ratio >= 0.8
    assert all(page.speaker_notes for page in plan.slides)

