from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook
from PIL import Image

from src.ingestors import IngestionRouter


class OfflineModel:
    def available(self, kind):
        return False


def test_mixed_directory_nested_zip_dedup_filter_and_isolation(tmp_path):
    folder = tmp_path / "inputs"
    folder.mkdir()
    (folder / "report.md").write_text("# 业绩\n营收提升 18.4%\n# 展望\n逐步增长", encoding="utf-8")
    (folder / "local.data").write_text("有用的未知后缀文本", encoding="utf-8")
    legacy = "第四季度营收同比增长百分之十八，技术系统已完成升级。"
    (folder / "legacy.txt").write_bytes(legacy.encode("gb18030"))
    (folder / ".hidden.txt").write_text("不可见", encoding="utf-8")
    (folder / "bad.pdf").write_bytes(b"not a pdf")
    (folder / "bad.bin").write_bytes(b"\0\xff" * 300)
    image = folder / "chart.png"
    Image.new("RGB", (300, 250), "blue").save(image)
    image_data = image.read_bytes()
    tiny = BytesIO()
    Image.new("RGB", (12, 12), "red").save(tiny, "PNG")

    nested = BytesIO()
    with ZipFile(nested, "w") as archive:
        archive.writestr("docs/roadmap.txt", "明年新建两套系统")
        archive.writestr("chart-again.png", image_data)
        archive.writestr("tiny.png", tiny.getvalue())
        archive.writestr("../escaped.txt", "禁止解包")
        archive.writestr("__MACOSX/ignored.txt", "不可见")
    with ZipFile(folder / "outer.zip", "w") as archive:
        archive.writestr("nested.zip", nested.getvalue())
        archive.writestr("corrupt.zip", b"bad archive")
        archive.writestr("later.txt", "后续输入仍被解析")

    bundle = IngestionRouter(OfflineModel()).ingest([str(folder)], tmp_path / "assets")
    contents = "\n".join(section.content_markdown for section in bundle.sections)
    for expected in ("营收提升 18.4%", "有用的未知后缀文本", "明年新建两套系统", "后续输入仍被解析"):
        assert expected in contents
    assert legacy in contents
    assert "禁止解包" not in contents and "不可见" not in contents
    assert len(bundle.images) == 1
    assert Path(bundle.images[0].local_path).read_bytes() == image_data
    assert any("outer.zip!/nested.zip!/docs/roadmap.txt" in item.origin for item in bundle.sources)
    assert {"failed", "skipped"} <= {item.status for item in bundle.sources}
    assert any("bad.pdf" in warning for warning in bundle.warnings)
    assert any("bad.bin" in warning for warning in bundle.warnings)
    assert any("corrupt.zip" in warning for warning in bundle.warnings)


def test_rtf_and_disguised_workbook(tmp_path):
    rtf = tmp_path / "report.rtf"
    rtf.write_bytes(br"{\rtf1\ansi Results\par 18.4%}")
    xlsx = tmp_path / "sheet"
    workbook = Workbook()
    workbook.active.append(["项目", "数量"])
    workbook.active.append(["工程", 3])
    workbook.save(xlsx)
    bundle = IngestionRouter(OfflineModel()).ingest([str(rtf), str(xlsx)], tmp_path / "assets")
    assert "18.4%" in bundle.sections[0].content_markdown
    assert bundle.tables[0].rows == [["工程", "3"]]
    assert all(source.status == "success" for source in bundle.sources)
