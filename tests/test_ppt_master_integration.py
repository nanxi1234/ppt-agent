import json
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

from core.icon_service import inject_icon_into_slide, load_recolored_svg, search_icons
from core.svg_slot_injector import SVGInjectionError, _viewbox, inject_svg_into_slide_slot
from src.models import (
    IconPlacement,
    SlidePagePlan,
    SlidePlan,
    SourceBundle,
    TemplateSchema,
    TemplateSlideSchema,
)
from src.pptx_builder import build_pptx


def test_icon_index_search_and_recolor():
    index = json.loads(
        Path("assets/icons/icon_index.json").read_text(encoding="utf-8")
    )
    assert index["count"] > 10_000
    assert len(index["icons"]) == index["count"]
    assert search_icons("安全风控", top_k=1)[0]["name"] == "shield-check"
    assert search_icons("算力成本", top_k=1)[0]["name"] == "cpu"
    assert search_icons("实验趋势", top_k=1)[0]["name"] == "chart-line"
    assert search_icons("shield", top_k=1)[0]["path"].endswith(".svg")
    assert search_icons("cpu", top_k=1)[0]["path"].endswith(".svg")
    icon = search_icons("安全风控", top_k=1)[0]
    assert Path(icon["path"]).is_file()
    assert "#0066B1" in load_recolored_svg(icon["icon_id"], "#0066B1")


def test_svg_length_units_are_supported_and_bad_svg_raises(tmp_path):
    svg = '<svg xmlns="http://www.w3.org/2000/svg" width="2.54cm" height="1in"></svg>'
    assert _viewbox(svg) == (0, 0, 96, 96)
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    try:
        inject_svg_into_slide_slot(
            slide,
            svg,
            Inches(1),
            Inches(1),
            Inches(2),
            Inches(2),
        )
    except SVGInjectionError:
        pass
    else:
        raise AssertionError("an SVG without drawable shapes must fail explicitly")


def test_svg_slot_injection_preserves_template_and_text(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    header = slide.shapes.add_textbox(Inches(0.2), Inches(0.2), Inches(2), Inches(0.4))
    header.text_frame.text = "UNIVERSITY"
    nav = slide.shapes.add_textbox(Inches(3), Inches(0.2), Inches(8), Inches(0.4))
    nav.text_frame.text = "研究背景 方法机制 实验结果"
    original_ids = {shape.shape_id for shape in slide.shapes}

    svg = """
    <svg xmlns="http://www.w3.org/2000/svg" width="900" height="400" viewBox="0 0 900 400">
      <defs>
        <marker id="arrow" viewBox="0 0 10 10" refX="8" refY="5"
                markerWidth="6" markerHeight="6" orient="auto">
          <path d="M 0 0 L 10 5 L 0 10 z" fill="currentColor"/>
        </marker>
      </defs>
      <rect x="20" y="100" width="220" height="150" rx="20" fill="{{accent1}}"/>
      <text x="130" y="180" text-anchor="middle" font-size="28" fill="white">研究问题</text>
      <rect x="340" y="100" width="220" height="150" rx="20" fill="none"
            stroke="currentColor" stroke-width="4"/>
      <text x="450" y="180" text-anchor="middle" font-size="28" fill="currentColor">方法框架</text>
      <rect x="660" y="100" width="220" height="150" rx="20" fill="{{accent2}}"/>
      <text x="770" y="180" text-anchor="middle" font-size="28" fill="white">实验结论</text>
      <path d="M 240 175 L 340 175" stroke="currentColor" stroke-width="4"
            fill="none" marker-end="url(#arrow)"/>
      <path d="M 560 175 L 660 175" stroke="currentColor" stroke-width="4"
            fill="none" marker-end="url(#arrow)"/>
    </svg>
    """
    palette = {"accent1": "#0066B1", "accent2": "#183B66"}
    count = inject_svg_into_slide_slot(
        slide,
        svg,
        Inches(3.5),
        Inches(2.0),
        Inches(8.5),
        Inches(4.0),
        palette,
        "EditableDiagramGroup",
    )
    assert count > 0
    assert inject_icon_into_slide(slide, "shield-check", 4.0, 2.3, 0.55, "#0066B1")
    assert inject_icon_into_slide(slide, "cpu", 11.2, 2.3, 0.55, "#E09B25")

    output = tmp_path / "svg-slot-output.pptx"
    deck.save(output)
    reloaded = Presentation(output)
    reloaded_slide = reloaded.slides[0]
    assert original_ids.issubset({shape.shape_id for shape in reloaded_slide.shapes})
    diagram = next(shape for shape in reloaded_slide.shapes if shape.name == "EditableDiagramGroup")
    assert diagram.left >= Inches(3.5)
    assert diagram.top >= Inches(2.0)
    assert diagram.left + diagram.width <= Inches(12.0)
    assert diagram.top + diagram.height <= Inches(6.0)
    texts = [
        shape.text_frame.text
        for shape in diagram.shapes
        if shape.has_text_frame
    ]
    assert "研究问题" in texts
    assert "方法框架" in texts
    assert "实验结论" in texts
    assert any(
        shape.name.startswith("EditableIcon_") and "shield-check" in shape.name
        for shape in reloaded_slide.shapes
    )
    assert any(
        shape.name.startswith("EditableIcon_") and "cpu" in shape.name
        for shape in reloaded_slide.shapes
    )


def test_pptx_builder_uses_svg_diagram_and_icon_integration(tmp_path):
    template_deck = Presentation()
    slide = template_deck.slides.add_slide(template_deck.slide_layouts[6])
    marker = slide.shapes.add_textbox(Inches(0.2), Inches(0.2), Inches(2), Inches(0.4))
    marker.text_frame.text = "HEADER"
    template = tmp_path / "template.pptx"
    template_deck.save(template)
    schema = TemplateSchema(
        template_name=template.name,
        template_sha256="b" * 64,
        slide_width_emu=template_deck.slide_width,
        slide_height_emu=template_deck.slide_height,
        slides=[TemplateSlideSchema(
            template_slide_index=0,
            layout_type="one_column",
            semantic_role="可编辑图示",
            slots=[],
        )],
    )
    svg = """
    <svg xmlns="http://www.w3.org/2000/svg" width="800" height="300" viewBox="0 0 800 300">
      <rect x="20" y="40" width="220" height="180" rx="18" fill="{{accent1}}"/>
      <text x="130" y="140" text-anchor="middle" font-size="30" fill="white">算法</text>
      <rect x="560" y="40" width="220" height="180" rx="18" fill="{{accent2}}"/>
      <text x="670" y="140" text-anchor="middle" font-size="30" fill="white">结论</text>
      <path d="M 240 130 L 560 130" fill="none" stroke="currentColor" stroke-width="5"/>
    </svg>
    """
    plan = SlidePlan(
        deck_title="集成",
        slides=[SlidePagePlan(
            page_number=1,
            template_slide_index=0,
            visual_route="editable_diagram",
            svg_content=svg,
            icon_placements=[IconPlacement(
                query_or_id="安全风控",
                left_in=0.35,
                top_in=0.8,
                size_in=0.55,
                color_hex="#0066B1",
            )],
        )],
    )
    output = tmp_path / "builder-integration.pptx"
    build_pptx(template, schema, SourceBundle(bundle_id="ppt-master"), plan, output)
    reloaded = Presentation(output)
    names = {shape.name for shape in reloaded.slides[0].shapes}
    assert "EditableDiagramGroup" in names
    assert any(name.startswith("EditableIcon_") for name in names)
