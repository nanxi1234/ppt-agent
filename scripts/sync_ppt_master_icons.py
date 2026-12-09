"""Sync and index the upstream PPT Master SVG icon library.

Source: https://github.com/hugohe3/ppt-master (MIT).
Raw SVG files live under the ignored ``assets/icons/raw`` directory.
"""

from __future__ import annotations

import json
import re
import shutil
import sys
import tarfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SOURCE = (
    ROOT
    / "third_party"
    / "ppt-master"
    / "skills"
    / "ppt-master"
    / "templates"
    / "icons"
)
TARGET = ROOT / "assets" / "icons"
RAW = TARGET / "raw"
ARCHIVE = TARGET / "raw.tar.gz"
INDEX = TARGET / "icon_index.json"
ALIASES = TARGET / "zh_alias_map.json"

ZH_ALIASES = {
    "安全风控": "shield-check",
    "安全": "shield",
    "风控": "shield-check",
    "风险": "alert-triangle",
    "警告": "alert-triangle",
    "算力成本": "cpu",
    "算力": "cpu",
    "GPU": "cpu",
    "芯片": "cpu",
    "成本": "coins",
    "经费": "wallet",
    "预算": "calculator",
    "实验趋势": "chart-line",
    "趋势": "trending-up",
    "增长": "trending-up",
    "下降": "trending-down",
    "数据": "database",
    "表格": "table",
    "图表": "chart-bar",
    "柱状图": "chart-bar",
    "折线图": "chart-line",
    "饼图": "chart-pie",
    "统计": "chart-histogram",
    "算法": "binary-tree",
    "模型": "cube",
    "大模型": "brain",
    "人工智能": "robot",
    "AI": "robot",
    "强化学习": "recycle",
    "机器学习": "brain",
    "神经网络": "network",
    "训练": "reload",
    "推理": "bulb",
    "优化": "adjustments",
    "参数": "settings",
    "超参数": "sliders",
    "实验": "flask",
    "测试": "test-pipe",
    "评估": "clipboard-check",
    "结果": "chart-arrow-up",
    "准确率": "target-arrow",
    "性能": "gauge",
    "基线": "minus",
    "对比": "columns",
    "比较": "scale",
    "消融": "filter",
    "流程": "arrows-right",
    "管线": "git-branch",
    "步骤": "list-numbers",
    "结构": "sitemap",
    "框架": "layout-grid",
    "架构": "building",
    "模块": "boxes",
    "组件": "puzzle",
    "系统": "settings",
    "方法": "tool",
    "机制": "engine",
    "策略": "route",
    "目标": "target",
    "问题": "help-circle",
    "挑战": "mountain",
    "痛点": "alert-circle",
    "创新": "sparkles",
    "贡献": "award",
    "成果": "trophy",
    "结论": "circle-check",
    "总结": "list-check",
    "展望": "telescope",
    "未来": "rocket",
    "局限": "alert-triangle",
    "文献": "book",
    "引用": "quote",
    "综述": "books",
    "论文": "file-text",
    "报告": "report",
    "参考": "bookmark",
    "研究": "microscope",
    "科学": "atom",
    "实验组": "users",
    "对照组": "users-group",
    "样本": "vial",
    "时间": "clock",
    "日期": "calendar",
    "进度": "progress",
    "计划": "calendar-check",
    "里程碑": "flag",
    "路线": "map",
    "地图": "map-pin",
    "网络": "network",
    "链接": "link",
    "上传": "upload",
    "下载": "download",
    "文件": "file",
    "文档": "files",
    "代码": "code",
    "开源": "brand-github",
    "云": "cloud",
    "服务器": "server",
    "部署": "rocket",
    "数据库": "database",
    "缓存": "database-cog",
    "云计算": "cloud-computing",
    "医药": "pill",
    "临床": "stethoscope",
    "医疗": "medical-cross",
    "患者": "accessible",
    "健康": "heartbeat",
    "生物": "dna",
    "化学": "flask-2",
    "物理": "atom-2",
    "数学": "math",
    "文本": "text-recognition",
    "图像": "photo",
    "视频": "video",
    "音频": "headphones",
    "多模态": "photo-scan",
    "语言": "language",
    "翻译": "language-hangeul",
    "编辑": "edit",
    "设置": "settings",
    "搜索": "search",
    "筛选": "filter",
    "分类": "category",
    "标签": "tag",
    "关键": "key",
    "验证": "shield-check",
    "审核": "clipboard-check",
    "用户": "user",
    "团队": "users",
    "组织": "building-community",
    "市场": "building-store",
    "商业": "briefcase",
    "收入": "cash",
    "利润": "chart-arrow-up",
    "投资": "building-bank",
    "合同": "file-certificate",
    "法律": "gavel",
    "合规": "certificate",
    "供应链": "truck",
    "运营": "activity",
    "产品": "package",
    "服务": "headset",
    "客户": "user-heart",
    "成功": "circle-check",
    "失败": "circle-x",
    "增加": "plus",
    "减少": "minus",
    "启动": "player-play",
    "暂停": "player-pause",
    "完成": "check",
}


def _tokens(path: Path) -> list[str]:
    values = {
        path.stem.casefold(),
        *[
            token.casefold()
            for token in re.split(r"[^A-Za-z0-9]+", path.stem)
            if token
        ],
    }
    return sorted(values)


def main() -> int:
    if not SOURCE.is_dir():
        raise RuntimeError(
            "Icon source is missing. Sync third_party/ppt-master first."
        )
    TARGET.mkdir(parents=True, exist_ok=True)
    if RAW.exists():
        shutil.rmtree(RAW)
    shutil.copytree(SOURCE, RAW)
    icons = []
    for path in sorted(RAW.rglob("*.svg")):
        relative = path.relative_to(RAW)
        style_pack = relative.parts[0] if len(relative.parts) > 1 else "root"
        icon_id = f"{style_pack}:{relative.with_suffix('').as_posix()}"
        icons.append({
            "icon_id": icon_id,
            "name": path.stem,
            "style_pack": style_pack,
            "rel_path": relative.as_posix(),
            "tokens": _tokens(path),
        })
    if len(icons) <= 10_000:
        raise RuntimeError(f"Only {len(icons)} SVG icons were indexed")
    INDEX.write_text(
        json.dumps(
            {
                "source": "https://github.com/hugohe3/ppt-master",
                "license": "MIT",
                "count": len(icons),
                "icons": icons,
            },
            ensure_ascii=False,
            separators=(",", ":"),
        ),
        encoding="utf-8",
    )
    ALIASES.write_text(
        json.dumps(
            ZH_ALIASES,
            ensure_ascii=False,
            indent=2,
            sort_keys=True,
        ),
        encoding="utf-8",
    )
    with tarfile.open(ARCHIVE, "w:gz") as archive:
        archive.add(RAW, arcname=".")
    print(
        f"SYNCED_ICONS={len(icons)} INDEX={INDEX} ALIASES={len(ZH_ALIASES)} ARCHIVE={ARCHIVE}"
    )
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ICON_SYNC_ERROR {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
