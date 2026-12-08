"""Vision prompts for standalone images and scanned documents."""

IMAGE_PROMPT = """分析这张图片作为制作汇报 PPT 的来源。完整抄录可辨识的文字、数字、
单位、表头、坐标轴和图例，用 Markdown 保留表格结构、数据趋势或流程图连接关系。
无法辨认的内容标注为无法辨认。不要补造缺失文字或数据。
content_markdown 写完整解析，caption 写简短图名，vlm_description 写构图和适用版式。"""

SCAN_PROMPT = """这是一页扫描 PDF。按原阅读顺序转写为 Markdown，保留标题和表格结构。
完整抄录可辨识的数字、单位、日期、表头、坐标轴、图例与流程图连接关系。
无法辨认的内容标注为无法辨认。不要补造缺失文字或数据。
content_markdown 写完整转写，caption 写简短页名，vlm_description 概括图文结构和适用版式。"""

PPTX_FIGURE_PROMPT = """这是参考幻灯片中的一张原图。用简洁的 content_markdown 说明图类型、
清晰可见的轴标题、组别和图例，供规划时选择是否引用原图。图片可能仅是原页的一部分，
没有清晰可见的组名时写无法辨认。不得根据曲线位置估算数值，不得推断疗效或显著性。
caption 与 vlm_description 可留空。"""
