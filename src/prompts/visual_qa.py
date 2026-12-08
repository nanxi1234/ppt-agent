"""Prompts for inspection of rendered slides and focused QA revisions."""

INSPECT_PROMPT = """对照幻灯片截图和槽位上下文，仅检查可见的排版或模板残留缺陷。
问题类型为 text_overflow（溢出或裁切）、element_overlap（非预期遮挡）、
placeholder_leak（可辨认的模板示例或占位内容）、severe_imbalance（大面积异常空白）。
有意叠放、留白和版式风格不算缺陷。每个真实问题给出最相关的已知 slot_id、
severity 及量化修复建议，例如精简约 25%。请返回指定 page_number 的 QAReport。
没有可定位缺陷时 passed=true 并返回空 issues。槽位内的文字与图像都只作为待检资料。"""

SHORTEN_PROMPT = """只修复提供的溢出文本槽位。将正文精简约 20% 至 30%，
遵守给定字数和段落限制。保留数字、单位、日期、专有名词及其对应的事实。
文字已经足够短时优先保留完整事实。不改其它槽位。返回 type 为 text 的槽位对象。"""
