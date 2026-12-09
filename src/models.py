"""Validated contracts shared by ingestion, planning, building, and QA."""

from __future__ import annotations

from typing import Annotated, Literal, TypeAlias

from pydantic import BaseModel, ConfigDict, Field, NonNegativeInt, PositiveFloat, PositiveInt, model_validator


class Contract(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)


Identifier = Annotated[str, Field(min_length=1)]
SlotType: TypeAlias = Literal["text", "image", "table"]
FitMode: TypeAlias = Literal["contain", "cover"]
IssueType: TypeAlias = Literal[
    "text_overflow",
    "element_overlap",
    "placeholder_leak",
    "severe_imbalance",
    "overlap",
    "low_contrast",
    "empty_void",
    "stock_photo_leftover",
    "nav_mismatch",
]
LayoutArchetype: TypeAlias = Literal[
    "cover",
    "toc",
    "two_column",
    "vs_comparison",
    "hub_4node",
    "kpi_3donut",
    "native_table_plus_notes",
    "chart_with_commentary",
    "image_with_commentary",
    "three_visual_cards",
    "numbered_list_4",
    "references",
    "closing",
    "one_column",
    "image_page",
    "table_page",
    "left_text_right_image",
    "static",
]
VisualRoute: TypeAlias = Literal[
    "paper_figure",
    "native_table_or_chart",
    "sandbox_chart",
    "editable_diagram",
    "ai_concept_illustration",
]
DiagramKind: TypeAlias = Literal[
    "horizontal_flow",
    "vertical_layers",
    "compare_columns",
    "matrix_2x2",
]
RepairAction: TypeAlias = Literal[
    "trim_text_25pct",
    "shrink_font_2pt",
    "switch_layout",
    "regenerate_visual",
    "fix_nav_highlight",
]


class ShapeAddress(Contract):
    shape_id: PositiveInt
    group_path: list[PositiveInt] = Field(default_factory=list)


class TemplateSlot(ShapeAddress):
    slot_id: Identifier
    slot_type: SlotType
    role: Identifier
    slot_role: Literal[
        "title", "body_slot", "card_label", "left_panel_title", "badge_or_index", "page_number", "closing_text"
    ] | None = None
    writable: bool = True
    sample_text: str = ""
    max_chars: PositiveInt | None = None
    max_bullets: PositiveInt | None = None
    aspect_ratio: PositiveFloat | None = None
    max_rows: PositiveInt | None = None
    max_cols: PositiveInt | None = None
    bounds_emu: tuple[int, int, PositiveInt, PositiveInt] | None = None
    title_font_pt: PositiveFloat | None = None
    min_body_chars: NonNegativeInt | None = None
    xml_path: str = ""
    width_in: PositiveFloat | None = None
    height_in: PositiveFloat | None = None
    max_zh_chars: PositiveInt | None = None
    semantic_group: str = ""
    navigation_index: NonNegativeInt | None = None
    must_replace: bool = False
    image_sha256: Identifier | None = None


class TemplatePair(Contract):
    label_slot_id: Identifier
    body_slot_id: Identifier | None = None
    image_slot_id: Identifier | None = None


class TemplateNavigationItem(Contract):
    navigation_index: NonNegativeInt
    label: str
    text_slot_id: Identifier | None = None
    text_bounds_emu: tuple[int, int, PositiveInt, PositiveInt] | None = None
    highlight_bounds_emu: tuple[int, int, PositiveInt, PositiveInt] | None = None
    highlight_shape_id: PositiveInt | None = None
    highlight_group_path: list[PositiveInt] = Field(default_factory=list)
    highlight_fill_rgb: str | None = None


class TemplateNavigation(Contract):
    axis: Literal["left", "top"] | None = None
    items: list[TemplateNavigationItem] = Field(default_factory=list)
    source_slide_indices: list[NonNegativeInt] = Field(default_factory=list)
    confidence: Annotated[float, Field(ge=0, le=1)] = 0


class TemplateCleaningSummary(Contract):
    vendor_ad_slides: list[NonNegativeInt] = Field(default_factory=list)
    genre_skipped_slides: list[NonNegativeInt] = Field(default_factory=list)
    strip_shape_count: NonNegativeInt = 0
    replaceable_stock_photo_count: NonNegativeInt = 0
    closing_slide_index: NonNegativeInt | None = None


class TemplateHealthReport(Contract):
    grade: Literal["A", "B", "C"] = "C"
    score: Annotated[int, Field(ge=0, le=100)] = 0
    slide_count: NonNegativeInt = 0
    usable_slide_count: NonNegativeInt = 0
    available_layouts: list[str] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class TemplateSlideSchema(Contract):
    template_slide_index: NonNegativeInt
    layout_type: Identifier
    semantic_role: str
    supported_elements: list[SlotType] = Field(default_factory=list)
    usable: bool = True
    slots: list[TemplateSlot] = Field(default_factory=list)
    read_only_elements: list[Literal["chart", "smartart"]] = Field(default_factory=list)
    omitted_samples: list[ShapeAddress] = Field(default_factory=list)
    visual_archetype: LayoutArchetype = "one_column"
    is_vendor_ad_slide: bool = False
    is_genre_skipped: bool = False
    strip_shapes: list[ShapeAddress] = Field(default_factory=list)
    paired_items: list[TemplatePair] = Field(default_factory=list)


class TemplateSchema(Contract):
    template_name: Identifier
    template_sha256: Identifier
    slide_width_emu: PositiveInt
    slide_height_emu: PositiveInt
    slides: list[TemplateSlideSchema]
    layout_revision: NonNegativeInt = 0
    audience_scene: str = "paper_group_meeting"
    profile_version: Literal["1.0", "1.1"] = "1.1"
    theme_colors: dict[str, str] = Field(default_factory=dict)
    theme_fonts: dict[str, str] = Field(default_factory=dict)
    navigation: TemplateNavigation = Field(default_factory=TemplateNavigation)
    cleaning: TemplateCleaningSummary = Field(default_factory=TemplateCleaningSummary)
    health_report: TemplateHealthReport = Field(default_factory=TemplateHealthReport)


TemplateProfile: TypeAlias = TemplateSchema


class SourceRecord(Contract):
    source_id: Identifier
    origin: Identifier
    source_type: Identifier
    status: Literal["success", "partial", "failed", "skipped"] = "success"
    page_count: NonNegativeInt = 0
    char_count: NonNegativeInt = 0


class SourceSection(Contract):
    section_id: Identifier
    source_id: Identifier
    title: str
    content_markdown: str
    page_number: NonNegativeInt | None = None
    related_table_ids: list[Identifier] = Field(default_factory=list)
    related_image_ids: list[Identifier] = Field(default_factory=list)


class TableAsset(Contract):
    table_id: Identifier
    source_id: Identifier
    title: str
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)
    summary: str = ""
    source_page: NonNegativeInt | None = None


class ImageAsset(Contract):
    image_id: Identifier
    source_id: Identifier
    local_path: Identifier
    md5: Identifier
    width: PositiveInt
    height: PositiveInt
    aspect_ratio: PositiveFloat
    caption: str = ""
    vlm_description: str = ""
    visual_context: str = ""
    sha256: Identifier | None = None
    visual_origin: Literal[
        "paper_figure", "chart_sandbox", "ai_concept", "fallback_concept", "unknown"
    ] = "unknown"
    source_page: NonNegativeInt | None = None
    generated_for_slide: NonNegativeInt | None = None


class SourceBundle(Contract):
    bundle_id: Identifier
    sources: list[SourceRecord] = Field(default_factory=list)
    sections: list[SourceSection] = Field(default_factory=list)
    tables: list[TableAsset] = Field(default_factory=list)
    images: list[ImageAsset] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class KeyMetric(Contract):
    name: str
    value: str
    context: str
    page_number: NonNegativeInt | None = None
    verbatim: str


class CoreSection(Contract):
    title: str
    summary: str
    source_ids: list[Identifier] = Field(default_factory=list)
    page_numbers: list[NonNegativeInt] = Field(default_factory=list)
    figure_ids: list[Identifier] = Field(default_factory=list)
    table_ids: list[Identifier] = Field(default_factory=list)


class DocumentMeta(Contract):
    title: str
    source_count: NonNegativeInt
    page_count: NonNegativeInt
    character_count: NonNegativeInt


class DistilledDocument(Contract):
    doc_meta: DocumentMeta
    core_sections: list[CoreSection] = Field(min_length=1, max_length=10)
    key_metrics: list[KeyMetric] = Field(default_factory=list, max_length=30)
    linked_figure_ids: list[Identifier] = Field(default_factory=list)
    linked_table_ids: list[Identifier] = Field(default_factory=list)
    core_references: list[str] = Field(default_factory=list, max_length=8)
    warnings: list[str] = Field(default_factory=list)


class TextFill(Contract):
    type: Literal["text"] = "text"
    paragraphs: list[str] = Field(default_factory=list)


class ImageFill(Contract):
    type: Literal["image"] = "image"
    image_id: Identifier
    fit_mode: FitMode = "contain"


class TableFill(Contract):
    type: Literal["table"] = "table"
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)


SlotFill = Annotated[TextFill | ImageFill | TableFill, Field(discriminator="type")]


class DiagramItem(Contract):
    title: Identifier
    detail: str = ""


class DiagramSpec(Contract):
    kind: DiagramKind
    items: list[DiagramItem] = Field(min_length=2, max_length=8)

    @model_validator(mode="after")
    def validate_matrix_capacity(self):
        if self.kind == "matrix_2x2" and len(self.items) > 4:
            raise ValueError("matrix_2x2 最多只能包含 4 个条目")
        return self


class IconPlacement(Contract):
    query_or_id: Identifier
    left_in: PositiveFloat
    top_in: Annotated[float, Field(ge=0)]
    size_in: PositiveFloat
    color_hex: Identifier


class SlidePagePlan(Contract):
    page_number: PositiveInt
    template_slide_index: NonNegativeInt
    rationale: str = ""
    slot_fills: dict[Identifier, SlotFill] = Field(default_factory=dict)
    chart_table: TableFill | None = None
    section_idx: NonNegativeInt = 0
    section_title: str = ""
    visual_route: VisualRoute = "native_table_or_chart"
    diagram_spec: DiagramSpec | None = None
    svg_content: str | None = Field(default=None, max_length=2_000_000)
    icon_placements: list[IconPlacement] = Field(default_factory=list, max_length=24)
    layout_archetype: LayoutArchetype | None = None
    speaker_notes: str = ""
    font_reductions: dict[Identifier, PositiveFloat] = Field(default_factory=dict)


class SlidePlan(Contract):
    deck_title: Identifier
    slides: list[SlidePagePlan] = Field(min_length=1)
    audience_scene: str = "paper_group_meeting"
    navigation_labels: list[str] = Field(default_factory=list)
    enable_speaker_notes: bool = True


class OutlinePage(Contract):
    title: Identifier
    template_slide_index: NonNegativeInt
    rationale: str = ""
    section_ids: list[Identifier] = Field(default_factory=list)
    table_ids: list[Identifier] = Field(default_factory=list)
    image_ids: list[Identifier] = Field(default_factory=list)
    estimated_chars: NonNegativeInt | None = None


class Outline(Contract):
    deck_title: Identifier
    slides: list[OutlinePage] = Field(min_length=1)


class NarrativePageEdit(Contract):
    source_page: PositiveInt
    title: str = Field(min_length=1, max_length=72)
    takeaway: str = Field(default="", max_length=220)


class NarrativePlanReview(Contract):
    deck_title: Identifier
    pages: list[NarrativePageEdit] = Field(min_length=1, max_length=14)


class QAIssue(Contract):
    slot_id: Identifier
    issue_type: IssueType
    severity: Literal["low", "medium", "high"]
    suggestion: str


class QAReport(Contract):
    page_number: PositiveInt
    passed: bool
    issues: list[QAIssue] = Field(default_factory=list)


class MediaUnderstanding(Contract):
    content_markdown: str
    caption: str = ""
    vlm_description: str = ""


Seconds = Annotated[float, Field(ge=0)]


class TranscriptSegment(Contract):
    start: Seconds
    end: Seconds
    text: str


class Transcript(Contract):
    text: str
    segments: list[TranscriptSegment] = Field(default_factory=list)


class SourceSummary(Contract):
    content_markdown: str
