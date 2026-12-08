from io import BytesIO
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation

from src import rendering


def test_render_missing_executable_is_graceful(monkeypatch, tmp_path):
    monkeypatch.setattr(rendering.shutil, "which", lambda name: None)
    monkeypatch.setattr(rendering, "_powerpoint_executable", lambda: None)
    with pytest.raises(rendering.RenderUnavailable, match="LibreOffice"):
        rendering.render_slides(tmp_path / "fixture.pptx")


def test_render_pptx_pages_when_tools_are_installed(tmp_path):
    if not rendering.shutil.which("soffice") or any(
        not rendering.shutil.which(tool) for tool in ("pdfinfo", "pdftoppm")
    ):
        pytest.skip("LibreOffice and Poppler are required for this optional integration test")

    deck = Presentation()
    for text in ["第一张幻灯片", "第二张幻灯片"]:
        page = deck.slides.add_slide(deck.slide_layouts[0])
        page.shapes.title.text_frame.paragraphs[0].add_run().text = text
    deck.slides[1]._element.set("show", "0")
    fixture = Path(tmp_path) / "render fixture.pptx"
    deck.save(fixture)
    pages = rendering.render_slides(fixture)
    assert len(pages) == 2
    for data in pages:
        with Image.open(BytesIO(data)) as image:
            assert image.format == "PNG"
            assert image.width > 500


def test_powerpoint_fallback_renders_pptx_on_windows(monkeypatch, tmp_path):
    if rendering._powerpoint_executable() is None:
        pytest.skip("Microsoft PowerPoint is required for the Windows fallback test")
    monkeypatch.setattr(rendering.shutil, "which", lambda name: None)
    deck = Presentation()
    for text in ["第一张幻灯片", "第二张幻灯片"]:
        page = deck.slides.add_slide(deck.slide_layouts[0])
        page.shapes.title.text_frame.text = text
    fixture = tmp_path / "powerpoint fallback.pptx"
    deck.save(fixture)
    pages = rendering.render_slides(fixture)
    assert len(pages) == 2
    for data in pages:
        with Image.open(BytesIO(data)) as image:
            assert image.format == "PNG"
