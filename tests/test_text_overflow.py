import pytest

from src.models import ImageFill, SlidePagePlan, TemplateSlideSchema, TemplateSlot, TextFill
from src.planner import _cut
from src.text_overflow import TextOverflowError, place_text_overflow, text_limit


def _slot(slot_id, chars, role="body"):
    return TemplateSlot(
        slot_id=slot_id, shape_id=1, slot_type="text", role=role, max_chars=chars, max_bullets=1,
    )


def _layout(index, *slots):
    return TemplateSlideSchema(
        template_slide_index=index, layout_type="example", semantic_role="正文", slots=list(slots),
    )


def _page(slide, **fills):
    return SlidePagePlan(page_number=4, template_slide_index=slide.template_slide_index, slot_fills=fills)


def test_reuses_compatible_empty_slot_then_a_larger_layout_without_moving_existing_fills():
    initial = _layout(0, _slot("title", 20, "slide_title"), _slot("body", 6), _slot("spare", 8))
    wide = _layout(1, _slot("wide_body", 36))
    image = ImageFill(image_id="existing")
    first = _page(initial, title=TextFill(paragraphs=["经营进展"]), photo=image, spare=TextFill())
    overflow = TextFill(paragraphs=["项目先行。", "质量进展。", "2026-12-06确认销售额104.28万元。"])

    pages = place_text_overflow(first, initial, [initial, wide], [("body", overflow)], "经营进展", cut=_cut)

    assert [page.template_slide_index for page in pages] == [0, 1]
    assert pages[0].slot_fills["photo"] == image
    assert pages[0].slot_fills["title"].paragraphs == ["经营进展"]
    assert pages[0].slot_fills["body"].paragraphs == [overflow.paragraphs[0]]
    assert pages[0].slot_fills["spare"].paragraphs == [overflow.paragraphs[1]]
    assert pages[1].slot_fills["wide_body"].paragraphs == [overflow.paragraphs[2]]
    assert first.slot_fills["spare"].paragraphs == []


def test_continuation_keeps_a_whole_number_and_hard_budget():
    body = _slot("body", 10)
    layout = _layout(0, body)
    text = "累计实现销售额12345.67万元。后续跟进。"

    pages = place_text_overflow(
        _page(layout), layout, [layout], [("body", TextFill(paragraphs=[text]))], "业务结果", cut=_cut,
    )

    parts = [paragraph for page in pages for paragraph in page.slot_fills["body"].paragraphs]
    assert len(parts) > 1
    assert "".join(parts) == text
    assert any("12345.67万元" in part for part in parts)
    assert all(len(part) <= text_limit(body) for part in parts)


def test_wider_empty_slot_beats_cutting_the_preferred_original_slot():
    layout = _layout(0, _slot("body", 5), _slot("wider_body", 18))
    original = TextFill(paragraphs=["完整保留项目进展与下一阶段计划。"])
    pages = place_text_overflow(_page(layout), layout, [], [("body", original)], "计划", cut=_cut)

    assert len(pages) == 1
    assert pages[0].slot_fills == {"wider_body": original}


def test_overflow_keeps_long_text_out_of_caption_and_short_label():
    initial = _layout(0, _slot("body", 10), _slot("label", 4), _slot("citation", 30, "citation"))
    wide = _layout(1, _slot("main", 30))
    notes = TextFill(paragraphs=["保留说明。", "按首次缓解状态分层报告无进展生存率。"])

    pages = place_text_overflow(_page(initial), initial, [wide], [("body", notes)], "结果", cut=_cut)

    assert pages[0].slot_fills == {"body": TextFill(paragraphs=notes.paragraphs[:1])}
    assert pages[1].slot_fills == {"main": TextFill(paragraphs=notes.paragraphs[1:])}


def test_overflow_title_uses_a_wider_title_slot_without_replacing_body():
    initial = _layout(0, _slot("title", 7, "slide_title"), _slot("body", 20))
    wide = _layout(1, _slot("wide_title", 24, "slide_title"))
    first = _page(initial, body=TextFill(paragraphs=["保留正文。"]))
    title = "2026-12-06年度成果"

    pages = place_text_overflow(
        first, initial, [wide], [("title", TextFill(paragraphs=[title]))], title, cut=_cut,
    )

    assert pages[0] == first
    assert pages[1].slot_fills["wide_title"].paragraphs == [title]


def test_replacing_an_empty_initial_page_preserves_its_page_number():
    initial = _layout(0, _slot("original", 7))
    wide = _layout(1, _slot("wide", 20))
    original = TextFill(paragraphs=["2026-12-06"])
    first = _page(initial, original=TextFill())
    pages = place_text_overflow(first, initial, [wide], [("original", original)], "日期", cut=_cut)

    assert [page.page_number for page in pages] == [first.page_number]
    assert pages[0].slot_fills == {"wide": original}


def test_reports_indivisible_value_when_all_boxes_are_too_small():
    layout = _layout(0, _slot("body", 5))
    with pytest.raises(TextOverflowError, match="槽位 body.*无法放入任何可用文本框"):
        place_text_overflow(
            _page(layout), layout, [], [("body", TextFill(paragraphs=["2026-12-06"]))], "日期", cut=_cut,
        )
