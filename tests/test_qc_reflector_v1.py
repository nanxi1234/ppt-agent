from io import BytesIO

from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from core.qc_reflector import (
    ContactSheetReview,
    VisualDefect,
    build_contact_sheets,
    run_code_quality_gate,
    run_visual_reflection_loop,
)
from src.models import SlidePagePlan, SlidePlan, TextFill
from src.template_analyzer import analyze_template


def _slide_image(label: str, color: str) -> bytes:
    image = Image.new("RGB", (960, 540), color)
    buffer = BytesIO()
    image.save(buffer, "PNG")
    return buffer.getvalue()


def test_code_gate_catches_residual_title_stock_photo_and_fragments(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    title = slide.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(8), Inches(0.8))
    title.text_frame.text = "撰写毕业论文五个步骤"
    title.text_frame.paragraphs[0].runs[0].font.size = Pt(28)
    body = slide.shapes.add_textbox(Inches(0.8), Inches(1.7), Inches(5), Inches(2))
    body.text_frame.text = "这里是小标题\n请输入您的"
    photo = BytesIO()
    Image.new("RGB", (1200, 700), "#8ab8e8").save(photo, "PNG")
    photo.seek(0)
    slide.shapes.add_picture(photo, Inches(6), Inches(1.8), width=Inches(6))
    template = tmp_path / "template.pptx"
    prs.save(template)

    profile = analyze_template(template, tmp_path / "profile.json", no_vlm=True)
    picture_slot = next(
        slot for item in profile.slides for slot in item.slots
        if slot.slot_type == "image" and slot.must_replace
    )
    layout = profile.slides[0]
    title_slot = next(slot for slot in layout.slots if slot.role == "slide_title")
    plan = SlidePlan(
        deck_title="异常稿",
        slides=[SlidePagePlan(
            page_number=1,
            template_slide_index=0,
            section_idx=0,
            slot_fills={title_slot.slot_id: TextFill(paragraphs=["这是一个会被截断的标题…"])},
        )],
    )
    result = run_code_quality_gate(template, profile, plan)
    assert not result.passed
    assert result.reloaded_slides == 1
    assert result.leftover_hits >= 3
    assert result.truncated_titles == 1
    assert result.unreplaced_stock_photos >= 1
    assert result.fragment_blocks >= 1
    assert picture_slot.image_sha256


def test_code_gate_ignores_picture_without_embedded_image(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    title = slide.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(8), Inches(0.8))
    title.text_frame.text = "研究结果"
    photo = BytesIO()
    Image.new("RGB", (1200, 700), "#8ab8e8").save(photo, "PNG")
    photo.seek(0)
    picture = slide.shapes.add_picture(photo, Inches(1), Inches(1.8), width=Inches(8))
    picture._element.blipFill.blip.attrib.pop(qn("r:embed"), None)
    output = tmp_path / "external-picture.pptx"
    prs.save(output)

    profile = analyze_template(output, tmp_path / "profile.json", no_vlm=True)
    result = run_code_quality_gate(output, profile)
    assert result.passed, result.errors


def test_contact_sheets_limit_twelve_pages_and_label_each_page():
    images = [
        _slide_image(f"P{index}", "#2855A3" if index % 2 else "#EEF5FF")
        for index in range(1, 15)
    ]
    sheets = build_contact_sheets(images)
    assert len(sheets) == 2
    for index, raw in enumerate(sheets):
        with Image.open(BytesIO(raw)) as image:
            assert image.width > 1900
            assert image.height > (700 if index == 0 else 400)


class ReviewClient:
    def __init__(self):
        self.reviews = iter([
            ContactSheetReview(
                overall_pass=False,
                defects=[VisualDefect(
                    slide_num=1,
                    severity="high",
                    issue_type="text_overflow",
                    description="正文底部溢出",
                    repair_action="trim_text_25pct",
                )],
            ),
            ContactSheetReview(overall_pass=True, defects=[]),
        ])

    def complete(self, prompt, expected, *, kind="llm", image=None):
        assert expected is ContactSheetReview
        assert image
        return next(self.reviews)


def test_visual_reflection_loop_has_hard_two_round_limit(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    body = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(7), Inches(2))
    body.text_frame.text = "这是一段来自原论文且内容足够完整的测试正文。"
    output = tmp_path / "deck.pptx"
    prs.save(output)
    profile = analyze_template(output, tmp_path / "profile.json", no_vlm=True)
    page = SlidePagePlan(page_number=1, template_slide_index=0, speaker_notes="讲稿" * 80)
    plan = SlidePlan(deck_title="测试", slides=[page])
    rebuilt = []
    result = run_visual_reflection_loop(
        output,
        profile,
        plan,
        ReviewClient(),
        render=lambda path: [_slide_image("main", "#FFFFFF")],
        rebuild=lambda: rebuilt.append(True),
        repair=lambda review, code, round_number: True,
    )
    assert result.rounds == 1
    assert result.passed
    assert rebuilt == [True]

