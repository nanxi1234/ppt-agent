import pytest
from pydantic import ValidationError

from src.models import (
    ImageFill,
    MediaUnderstanding,
    Outline,
    QAReport,
    SlidePlan,
    SourceBundle,
    SourceSummary,
    TemplateSchema,
    TextFill,
    Transcript,
)


@pytest.mark.parametrize(
    ("contract", "payload"),
    [
        (
            TemplateSchema,
            {
                "template_name": "业务汇报.pptx",
                "template_sha256": "ab" * 32,
                "slide_width_emu": 12192000,
                "slide_height_emu": 6858000,
                "slides": [
                    {
                        "template_slide_index": 0,
                        "layout_type": "two_column",
                        "semantic_role": "分列展示并行进展",
                        "supported_elements": ["text", "image", "table"],
                        "slots": [
                            {
                                "slot_id": "s0_body",
                                "shape_id": 12,
                                "group_path": [7, 10],
                                "slot_type": "text",
                                "role": "body",
                                "sample_text": "客户分布",
                                "max_chars": 64,
                                "max_bullets": 3,
                            },
                            {
                                "slot_id": "s0_img",
                                "shape_id": 20,
                                "slot_type": "image",
                                "role": "visual_illustration",
                                "aspect_ratio": 1.5,
                            },
                            {
                                "slot_id": "s0_tbl",
                                "shape_id": 21,
                                "slot_type": "table",
                                "role": "metrics",
                                "max_rows": 3,
                                "max_cols": 2,
                            },
                        ],
                    }
                ],
            },
        ),
        (
            SourceBundle,
            {
                "bundle_id": "job_1",
                "sources": [
                    {
                        "source_id": "src_1",
                        "origin": "demo.pdf",
                        "source_type": "pdf",
                        "status": "success",
                    }
                ],
                "sections": [
                    {
                        "section_id": "sec_1",
                        "source_id": "src_1",
                        "title": "主要指标",
                        "content_markdown": "利润同比增长 12.5%。",
                        "related_table_ids": ["tbl_1"],
                        "related_image_ids": ["img_1"],
                    }
                ],
                "tables": [
                    {
                        "table_id": "tbl_1",
                        "source_id": "src_1",
                        "title": "利润",
                        "headers": ["指标", "同比"],
                        "rows": [["利润", "12.5%"]],
                    }
                ],
                "images": [
                    {
                        "image_id": "img_1",
                        "source_id": "src_1",
                        "local_path": "work/assets/image.png",
                        "md5": "cd" * 16,
                        "width": 600,
                        "height": 400,
                        "aspect_ratio": 1.5,
                    }
                ],
            },
        ),
        (
            SlidePlan,
            {
                "deck_title": "年度汇报",
                "slides": [
                    {
                        "page_number": 1,
                        "template_slide_index": 0,
                        "slot_fills": {
                            "s0_title": {"type": "text", "paragraphs": ["2026年度"]},
                            "s0_img": {"type": "image", "image_id": "img_1"},
                            "s0_tbl": {
                                "type": "table",
                                "headers": ["指标", "同比"],
                                "rows": [["利润", "12.5%"]],
                            },
                        },
                    }
                ],
            },
        ),
        (
            QAReport,
            {
                "page_number": 1,
                "passed": False,
                "issues": [
                    {
                        "slot_id": "s0_body",
                        "issue_type": "text_overflow",
                        "severity": "high",
                        "suggestion": "精简 25% 文案",
                    }
                ],
            },
        ),
        (
            Outline,
            {
                "deck_title": "年度汇报",
                "slides": [
                    {
                        "title": "主要指标",
                        "template_slide_index": 0,
                        "section_ids": ["sec_1"],
                        "estimated_chars": 40,
                    }
                ],
            },
        ),
        (MediaUnderstanding, {"content_markdown": "可用率 99.98%。"}),
        (SourceSummary, {"content_markdown": "可用率 99.98%。"}),
        (
            Transcript,
            {
                "text": "开始汇报",
                "segments": [{"start": 0.1, "end": 2.0, "text": "开始汇报"}],
            },
        ),
    ],
)
def test_contract_round_trips_as_json(contract, payload):
    model = contract.model_validate(payload)
    assert contract.model_validate_json(model.model_dump_json()) == model
    assert contract.model_json_schema()["type"] == "object"


def test_slot_fills_validate_using_discriminator():
    fields = {
        "page_number": 1,
        "template_slide_index": 0,
        "slot_fills": {
            "title": {"type": "text", "paragraphs": ["报告"]},
            "diagram": {"type": "image", "image_id": "img_1"},
        },
    }
    plan = SlidePlan(deck_title="年度汇报", slides=[fields])
    assert isinstance(plan.slides[0].slot_fills["title"], TextFill)
    assert isinstance(plan.slides[0].slot_fills["diagram"], ImageFill)
    assert plan.slides[0].slot_fills["diagram"].fit_mode == "contain"

    fields["slot_fills"]["image"] = {"type": "image", "image_id": "img_2", "fit_mode": "stretch"}
    with pytest.raises(ValidationError, match="fit_mode"):
        SlidePlan(deck_title="年度汇报", slides=[fields])


def test_invalid_template_dimensions_and_unknown_fields_are_rejected():
    with pytest.raises(ValidationError, match="slide_width_emu"):
        TemplateSchema(
            template_name="invalid.pptx",
            template_sha256="ab" * 32,
            slide_width_emu=0,
            slide_height_emu=1000,
            slides=[],
        )

    with pytest.raises(ValidationError, match="extra_forbidden"):
        QAReport.model_validate({"passed": True, "page_number": 1, "extra": "invalid"})
