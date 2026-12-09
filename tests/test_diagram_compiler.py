from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches

from core.diagram_compiler import compile_diagram
from src.models import (
    DiagramItem,
    DiagramSpec,
    SlidePagePlan,
    SlidePlan,
    SourceBundle,
    TemplateSchema,
    TemplateSlideSchema,
)
from src.pptx_builder import build_pptx


def test_compile_diagram_creates_editable_shapes_and_connectors():
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    spec = DiagramSpec(
        kind="horizontal_flow",
        items=[
            DiagramItem(title="采样", detail="生成一组回答"),
            DiagramItem(title="评估", detail="计算可验证奖励"),
            DiagramItem(title="优化", detail="更新推理策略"),
        ],
    )
    shapes = compile_diagram(
        slide,
        spec,
        (Inches(1), Inches(1), Inches(10), Inches(3)),
    )
    assert len(shapes) == 3
    assert all(shape.has_text_frame and shape.text_frame.text for shape in shapes)
    assert not any(getattr(shape, "has_chart", False) for shape in shapes)
    assert len(slide.shapes) == 5


def test_matrix_diagram_rejects_items_that_would_be_dropped():
    with pytest.raises(ValueError, match="最多只能包含 4 个条目"):
        DiagramSpec(
            kind="matrix_2x2",
            items=[DiagramItem(title=str(index)) for index in range(5)],
        )


def test_build_pptx_supports_editable_diagram_route(tmp_path: Path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    box = slide.shapes.add_textbox(0, 0, Inches(1), Inches(1))
    box.text_frame.text = "模板"
    template = tmp_path / "template.pptx"
    deck.save(template)
    schema = TemplateSchema(
        template_name=template.name,
        template_sha256="a" * 64,
        slide_width_emu=deck.slide_width,
        slide_height_emu=deck.slide_height,
        slides=[TemplateSlideSchema(
            template_slide_index=0,
            layout_type="one_column",
            semantic_role="可编辑图示",
            slots=[],
        )],
    )
    plan = SlidePlan(
        deck_title="图示",
        slides=[SlidePagePlan(
            page_number=1,
            template_slide_index=0,
            visual_route="editable_diagram",
            diagram_spec=DiagramSpec(
                kind="matrix_2x2",
                items=[
                    DiagramItem(title="背景"),
                    DiagramItem(title="方法"),
                    DiagramItem(title="结果"),
                    DiagramItem(title="结论"),
                ],
            ),
        )],
    )
    output = tmp_path / "output.pptx"
    build_pptx(template, schema, SourceBundle(bundle_id="diagram"), plan, output)
    generated = Presentation(output)
    names = {shape.name for shape in generated.slides[0].shapes}
    assert "Editable diagram item 1" in names
    assert "Editable diagram item 4" in names
