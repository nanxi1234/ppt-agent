import json
from hashlib import sha256
from unittest.mock import Mock

from pptx import Presentation
from pptx.util import Inches, Pt

from src.models import TemplateSlideSchema, TemplateSlot
from src.template_analyzer import RenderUnavailable, analyze_template


def make_template(path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    outer = slide.shapes.add_group_shape()
    inner = outer.shapes.add_group_shape()
    box = inner.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
    box.text_frame.paragraphs[0].add_run().text = "这是一份含中文的原始样本"
    sparse = inner.shapes.add_textbox(Inches(1), Inches(3), Inches(3), Inches(1))
    sparse.text_frame.word_wrap = True
    sparse.text_frame.paragraphs[0].font.size = Pt(12)
    outer.width *= 2
    prs.save(path)
    return [outer.shape_id, inner.shape_id], box.shape_id, sparse.shape_id


def test_offline_nested_shape_paths_and_budgets(tmp_path):
    path = tmp_path / "template.pptx"
    output = tmp_path / "nested" / "schema.json"
    group_ids, box_id, sparse_id = make_template(path)
    schema = analyze_template(path, output, no_vlm=True)
    assert schema.template_sha256 == sha256(path.read_bytes()).hexdigest()
    assert schema.slides[0].usable
    slots = {slot.shape_id: slot for slot in schema.slides[0].slots}
    assert slots[box_id].group_path == group_ids
    assert slots[box_id].max_chars == round(len("这是一份含中文的原始样本") * 1.15)
    assert slots[box_id].max_bullets == 1
    assert slots[sparse_id].max_chars > 100
    assert slots[sparse_id].max_bullets >= 3
    assert slots[sparse_id].group_path == group_ids


def test_hash_cache_is_reused_and_can_be_forced(tmp_path, monkeypatch):
    path = tmp_path / "template.pptx"
    output = tmp_path / "schema.json"
    make_template(path)
    baseline = analyze_template(path, output, no_vlm=True)
    client = Mock()
    client.available.return_value = True
    renderer = Mock(side_effect=RenderUnavailable("no renderer"))
    monkeypatch.setattr("src.template_analyzer.render_slides", renderer)
    assert analyze_template(path, output, client=client) == baseline
    renderer.assert_not_called()
    assert analyze_template(path, output, client=client, force=True) == baseline
    renderer.assert_called_once_with(path)
    client.complete.assert_not_called()
    output.write_text("{broken", encoding="utf-8")
    assert analyze_template(path, output, no_vlm=True) == baseline


def test_vlm_tags_reuse_grounded_slot_ids_and_geometry(tmp_path, monkeypatch):
    path = tmp_path / "template.pptx"
    output = tmp_path / "schema.json"
    _, box_id, _ = make_template(path)
    baseline = analyze_template(path, output, no_vlm=True)
    send = Mock(return_value=[b"page_png"])
    monkeypatch.setattr("src.template_analyzer.render_slides", send)
    client = Mock()
    client.available.return_value = True
    first = baseline.slides[0].slots[0]
    assert first.shape_id == box_id
    client.complete.return_value = TemplateSlideSchema(
        template_slide_index=0, layout_type="summary", semantic_role="收尾页",
        slots=[first.model_copy(update={"role": "summary_body", "max_chars": 20000})],
    )
    tagged = analyze_template(path, output, client=client, force=True)
    assert tagged.slides[0].layout_type == "summary"
    assert tagged.slides[0].slots == [first.model_copy(update={"role": "summary_body"})]
    payload = json.loads(client.complete.call_args.args[0].split("页面候选与坐标（EMU）：\n")[1])
    assert payload["candidate_slots"][0]["group_path"] == first.group_path
    assert client.complete.call_args.kwargs == {"kind": "vlm", "image": b"page_png"}

    client.complete.return_value = TemplateSlideSchema(
        template_slide_index=0, layout_type="summary", semantic_role="收尾页",
        slots=[TemplateSlot(slot_id="unknown", shape_id=999, slot_type="text", role="title")],
    )
    assert analyze_template(path, output, client=client, force=True) == baseline
