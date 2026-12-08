"""Conditional, page-aware document distillation with a verbatim metric ledger."""

from __future__ import annotations

import json
import re
from pathlib import Path

from .llm_client import ModelClient
from .models import (
    CoreSection,
    DistilledDocument,
    DocumentMeta,
    KeyMetric,
    SourceBundle,
    SourceSection,
)

_METRIC = re.compile(
    r"[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?"
    r"\s*(?:%|％|个百分点|ms|s|秒|分钟|小时|天|GB|MB|KB|k|K|M|B|"
    r"万元|亿元|元|美元|例|人|篇|倍|x|×)(?![\w])",
    re.I,
)
_REFERENCE = re.compile(
    r"(?:\bdoi\s*[:：]?\s*10\.\d{4,9}/\S+|"
    r"\bet\s+al\.?[^。；\n]{0,140}\b(?:19|20)\d{2}\b|"
    r"\b(?:19|20)\d{2}\s*[;:,]\s*\d+[^。；\n]{0,80})",
    re.I,
)


class DocumentDistiller:
    """Trigger only for long, many-page, or multi-file source bundles."""

    def __init__(
        self,
        *,
        max_chars: int = 8_000,
        max_pages: int = 12,
        max_files: int = 1,
    ):
        self.max_chars = max_chars
        self.max_pages = max_pages
        self.max_files = max_files

    @staticmethod
    def character_count(bundle: SourceBundle) -> int:
        declared = sum(source.char_count for source in bundle.sources)
        actual = sum(len(section.content_markdown) for section in bundle.sections)
        return max(declared, actual)

    @staticmethod
    def page_count(bundle: SourceBundle) -> int:
        return sum(source.page_count for source in bundle.sources)

    def should_distill(self, bundle: SourceBundle) -> bool:
        active_sources = [
            source for source in bundle.sources
            if source.status in {"success", "partial"} and source.source_type != "image"
        ]
        return (
            self.character_count(bundle) > self.max_chars
            or self.page_count(bundle) > self.max_pages
            or len(active_sources) > self.max_files
        )

    def _metrics(self, sections: list[SourceSection]) -> list[KeyMetric]:
        metrics: list[KeyMetric] = []
        seen: set[tuple[str, str]] = set()
        for section in sections:
            sentences = re.split(r"(?<=[。！？!?])\s*|\n+", section.content_markdown)
            for sentence in sentences:
                sentence = sentence.strip()
                if not sentence:
                    continue
                for match in _METRIC.finditer(sentence):
                    if match.start() > 0 and (
                        sentence[match.start() - 1].isdigit()
                        or sentence[match.start() - 1] == "."
                    ):
                        continue
                    value = match.group(0).strip()
                    key = value, sentence
                    if key in seen:
                        continue
                    seen.add(key)
                    label = re.sub(r"\s+", " ", sentence[:match.start()].strip())[-42:] or "原文指标"
                    metrics.append(KeyMetric(
                        name=label,
                        value=value,
                        context=sentence[:280],
                        page_number=section.page_number,
                        verbatim=sentence[:500],
                    ))
                    if len(metrics) >= 30:
                        return metrics
        return metrics

    @staticmethod
    def _core_sections(sections: list[SourceSection]) -> list[CoreSection]:
        if not sections:
            return [CoreSection(title="资料概览", summary="资料包包含图片或表格资产。")]
        grouped: list[CoreSection] = []
        for section in sections:
            normalized_title = re.sub(r"\s+", " ", section.title).strip() or "未命名章节"
            if grouped and grouped[-1].title == normalized_title:
                prior = grouped[-1]
                summary = f"{prior.summary}\n{section.content_markdown.strip()}"[:1200]
                grouped[-1] = prior.model_copy(update={
                    "summary": summary,
                    "source_ids": list(dict.fromkeys([*prior.source_ids, section.source_id])),
                    "page_numbers": list(dict.fromkeys([
                        *prior.page_numbers,
                        *([section.page_number] if section.page_number is not None else []),
                    ])),
                    "figure_ids": list(dict.fromkeys([*prior.figure_ids, *section.related_image_ids])),
                    "table_ids": list(dict.fromkeys([*prior.table_ids, *section.related_table_ids])),
                })
                continue
            grouped.append(CoreSection(
                title=normalized_title,
                summary=section.content_markdown.strip()[:1200],
                source_ids=[section.source_id],
                page_numbers=[section.page_number] if section.page_number is not None else [],
                figure_ids=list(section.related_image_ids),
                table_ids=list(section.related_table_ids),
            ))
            if len(grouped) == 10:
                break
        return grouped

    @staticmethod
    def _references(sections: list[SourceSection]) -> list[str]:
        references: list[str] = []
        for section in sections:
            for sentence in re.split(r"\n+|(?<=[。.!?])\s+", section.content_markdown):
                if _REFERENCE.search(sentence):
                    cleaned = re.sub(r"\s+", " ", sentence).strip()
                    if cleaned and cleaned not in references:
                        references.append(cleaned[:360])
                if len(references) >= 8:
                    return references
        return references

    def distill(self, bundle: SourceBundle) -> DistilledDocument:
        active = [source for source in bundle.sources if source.status in {"success", "partial"}]
        title = next((section.title for section in bundle.sections if section.title.strip()), "研究资料")
        linked_figures = list(dict.fromkeys(
            figure_id for section in bundle.sections for figure_id in section.related_image_ids
        )) or [image.image_id for image in bundle.images]
        linked_tables = list(dict.fromkeys(
            table_id for section in bundle.sections for table_id in section.related_table_ids
        )) or [table.table_id for table in bundle.tables]
        return DistilledDocument(
            doc_meta=DocumentMeta(
                title=title[:120],
                source_count=len(active),
                page_count=self.page_count(bundle),
                character_count=self.character_count(bundle),
            ),
            core_sections=self._core_sections(bundle.sections),
            key_metrics=self._metrics(bundle.sections),
            linked_figure_ids=linked_figures,
            linked_table_ids=linked_tables,
            core_references=self._references(bundle.sections),
            warnings=list(bundle.warnings),
        )

    def distill_with_model(self, bundle: SourceBundle, client: ModelClient) -> DistilledDocument:
        """Optional semantic compression that keeps the deterministic metric ledger."""
        ledger = self.distill(bundle)
        if not client.available("llm") or not bundle.sections:
            return ledger
        prompt = (
            "将以下论文或行业报告压缩为演示所需语义档案。保留章节逻辑、图号、表号与参考文献；"
            "数值账本由本地代码另行保留，不得发明任何事实。\n"
            + json.dumps({
                "sections": [
                    {
                        "id": section.section_id,
                        "title": section.title,
                        "page": section.page_number,
                        "text": section.content_markdown[:6000],
                        "figures": section.related_image_ids,
                        "tables": section.related_table_ids,
                    }
                    for section in bundle.sections
                ],
                "assets": {
                    "figures": [image.image_id for image in bundle.images],
                    "tables": [table.table_id for table in bundle.tables],
                },
            }, ensure_ascii=False)
        )
        semantic = client.complete(prompt, DistilledDocument)
        # Exact values always come from the source text, never from the model response.
        return semantic.model_copy(update={
            "doc_meta": ledger.doc_meta,
            "key_metrics": ledger.key_metrics,
            "linked_figure_ids": ledger.linked_figure_ids,
            "linked_table_ids": ledger.linked_table_ids,
            "core_references": ledger.core_references,
            "warnings": ledger.warnings,
        })

    def write(self, bundle: SourceBundle, output_path: Path) -> DistilledDocument:
        distilled = self.distill(bundle)
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(distilled.model_dump_json(indent=2), encoding="utf-8")
        return distilled

