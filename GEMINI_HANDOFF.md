# PPT Agent 交接给 Gemini

## 产品目标

维护一个能接收用户自己的 PowerPoint 模板和参考资料的生成工具。输出沿用模板的母版和主题，正文和数据表可在 PowerPoint 中继续编辑。默认生成应能覆盖资料里的独立研究、关键比较、样本量、主要结局、安全性和研究局限。模板中的历史数据只用于识别版式。参考资料里的数据和出处决定新稿内容。

当前用户优先关注三类缺陷。历史页面的试验曲线、柱状图和标签被带进新稿。未填充的表格保留色块和边线。新插入的原图与表格叠放，遮住数据或图注。用户还反馈过正文偏薄、一个数字落到整张续页，以及离开试用页后找不到生成任务。

## 安装和复现

需要 Python 3.11 或更新版本。LibreOffice Impress 和 Poppler 用于逐页渲染。中文模板建议安装 Noto Sans CJK 和模板原用字体。上传路线使用 FastAPI 和 Uvicorn。

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -e '.[test,web]'
python -m pytest -q
cp .env.example .env
python -m uvicorn web.app:app --host 127.0.0.1 --port 3000
```

将团队提供的凭据填入本地 `.env` 或服务器环境变量。本轮实际验证使用 `LLM_BASE_URL=https://api.deepseek.com`、`LLM_MODEL=deepseek-flash` 和同一服务的视觉配置。模型、端点和凭据通过独立的 `LLM_*`、`VLM_*`、`STT_*` 变量配置。Gemini 若只是协助接手代码，无需更换应用默认模型。若另行测试 Gemini 服务，先验证它能通过现有的 OpenAI 兼容客户端完成结构化文本响应和图片输入。

真实复测用两份用户附件。较大的《2026ESMO胃癌新进展.pptx》有 70 页，作为模板使用。《佐妥昔单抗.pptx》有 5 页，作为参考资料，可读取 8 张原生表格和 6 张嵌入图。附件由用户提供，源码包只包含代码、测试和文档。

```bash
python -m src.main run \
  --template "./data/2026ESMO胃癌新进展.pptx" \
  --input "./data/佐妥昔单抗.pptx" \
  --work-dir ./work/recheck \
  --force-analyze --no-vlm --skip-qa \
  --out ./work/recheck/output.pptx
```

这条命令使用规则分析模板，资料图像仍按配置使用视觉服务。它适合先验证确定性的构建规则。再去掉 `--no-vlm --skip-qa`，核验与上传站点的默认模型路线一致的结果。打开输出 PPTX 并逐页渲染，配合查看 `template_schema.json`、`source_bundle.json`、`slide_plan.json`、`qa_report.json` 和告警。移动中间文件时一并调整图片资产的路径。

## 代码入口和当前实现

| 路径 | 接手时先看这里 |
| --- | --- |
| `src/main.py`、`web/app.py` | CLI 和上传入口共用分析、资料摄取、规划、构建及质检。上传收到任务编号后，同一浏览器能恢复最近一次任务。完工文件保留一小时。 |
| `src/ingestors/pptx_ingestor.py` | 按页读取文字、原生表格、图像和备注，记录并排栏目的关联 ID。图片识别说明用于选图。 |
| `src/template_analyzer.py`、`src/pptx_geometry.py` | 识别组合图形的层级与绝对边界，区分品牌页脚和旧数据元素。索引的 `layout_revision`、`omitted_samples` 与 `bounds_emu` 用于清理和防重叠。更新规则时递增索引版本或强制重建。 |
| `src/planner.py`、`src/prompts/planning.py` | 先出大纲，再按页填槽，核对来源 ID 和数字。优先选无重叠版式。优先保留明确选中的原表行列。遇到重叠图表时分到独立页。长标题收短，尽量完整迁移正文段落。 |
| `src/pptx_builder.py` | 克隆 OOXML 页面，移除未填的图表槽位及样例图注，保留母版及固定品牌。写入原生表格，分组标签连续重复时只显示一次。旧手工索引保留原兼容模式。 |
| `src/text_overflow.py`、`src/visual_qa.py` | 续排及可选视觉质检。结构清理在构建器内运行，即使跳过视觉模型也生效。视觉检查报告和修复应与来源核对分开看。 |
| `tests/test_template_static_elements.py`、`tests/test_planner.py` | 可复用合成模板覆盖旧内容清理、图表分离、槽位约束和来源数字。新增测试优先使用小型合成文件。 |

## 接手顺序

1. **验收自动生成和回归。** 用真实附件跑一遍完整上传流程，再用合成图表模板跑离线回归。解包 PPTX 检查可编辑表格、原始图片和旧试验资源。导出的可见页应保留固定品牌，无空色块表格、旧试验名称或没有数据来源的标签。重点放大每一页的图例、轴线、表格末行和脚注，逐页确认无缺字或裁切。
2. **补强证据覆盖和对应关系。** 为每项研究、每个端点和安全性等级记录源页、栏目、组别和原表单元格。对比自动大纲与素材覆盖率，提示未使用的关键表。当前数值核对主要依赖允许值集合及部分关系校验，同页出现两个试验时仍需要逐项核对组别、终点和置信区间。
3. **补强版式验收。** 使用实际渲染区域检测文字和图形的碰撞，以及表格末行是否进入页脚。当前矩形检查覆盖图表槽位，表格高度还受合并单元格、字体和自动换行影响。验证含旋转文本、组合缩放和品牌页脚的模板。续页应有完整观点和可识别的承接标题。
4. **审查产品线路。** 规则分析和视觉分析分别回归。保留任务恢复、进度、下载和文件过期提示。上传预览依赖当前 Cloud 环境，长期运行需要有鉴权的 Python 服务和持久任务存储。

## 这组附件应核对的关键证据

- 分别检查 SPOTLIGHT 与 GLOW 的组别和中位总生存。参考页中位值分别为 18.2 对 15.6 个月、14.3 对 12.2 个月。长期随访及各里程碑生存率按两栏单独对应。
- 腹膜转移结果是事后亚组。PFS 的 HR 为 0.681。OS 的 HR 为 0.789，但参考页正文标注的区间下限为 0.519，右侧原图为 0.619。当前规划遇到这种图文冲突时保留原图和文字点估计，并在任务告警中提示。该页右栏原生表的表头把同栏正文明确标记为 mOS 的数值写成了 mPFS。规划器会在同栏数值吻合但指标标签冲突时留空该表。核对原始论文或会议摘要后再决定正文区间及表头。
- 安全性汇总完整表包含 8 行数据。真实世界研究是 50 例单中心回顾性资料。区分总样本、24 例有可测量病灶及 26 例无可测量病灶。分层 PFS 表使用 90% CI。分层比较和真实世界结果应标注设计局限。
- 如果输入保留出版物或会议标识，按用户模板保留。历史内容中的其他药名、研究组、样本量和图注应经清理。对照输出中出现的引文与资料来源，检查页与页之间的对应关系。

## 本轮验证记录

- 完整 Python 测试共 105 项通过。浏览器脚本通过 `node --check`。
- 真实附件使用 DeepSeek 自动规划，采用规则版模板分析，并启用资料图片识别。本轮自动生成 8 页。之后在同一份模型计划上重放最终版的确定性清理规则，移除两页重复续页和一张表头冲突的来源表，生成 6 页复测稿，保留 5 张可编辑表格和 5 张正文配图。该复测稿逐页通过 LibreOffice 渲染，并用 python-pptx 重新打开。
- 对复测稿逐页检查了旧试验名、旧原生图表、模板正文旧图、空原生表格以及图表外框的明显重叠。上述各项的检出数均为零。图表几何检查按有效相交面积计算，文字碰撞仍应逐页看渲染稿。
- 样稿保留了合并安全性表的全部八条数据。两项随机试验的长期分时点生存率没有完整展开，真实世界分层表部分指标随原图保留。Gemini 应用真实附件继续验证大纲覆盖率、源表与页内标签关联、中文字体，以及开启模板视觉打标后的默认上传路线。

## 后续优化记录（Gemini 接手轮次）

1. **证据覆盖与多试验对应关系（`src/evidence.py`、`src/planner.py`、`src/prompts/planning.py`、`src/main.py`）**
   - 新增 `src/evidence.py`，按源页、栏目（左栏/右栏/全页）、研究、组别、终点、安全性等级及原表单元格坐标（如 `R1C3 (≥3级)`）建立结构化证据索引，并在 `plan_deck` 填槽阶段注入紧凑的 `evidence_map`，同时由 CLI 写出 `evidence_index.json`。
   - 新增 `analyze_coverage`，在规划大纲后对比素材覆盖率，对未纳入大纲的关键资料表生成告警提示。
   - 新增 `check_trial_correspondence`，在同页出现多个试验或并排栏目时逐句校验跨研究数值混用、终点标签错配（如 `mOS`/`mPFS` 互换）以及风险比与置信区间成对归属。
2. **渲染区域版式验收与几何增强（`src/pptx_geometry.py`、`src/template_analyzer.py`、`src/layout_audit.py`、`src/text_overflow.py`、`src/visual_qa.py`）**
   - `pptx_geometry.py` 支持旋转文本/图形及组合旋转缩放后的精确轴对齐包围盒（`rotated_bounds`、`walk_slide_shapes`）；`template_analyzer.py` 递增 `_LAYOUT_REVISION = 2`，修正旋转文本框字数容量估算，并识别跨页重复的品牌页脚为固定元素。
   - 新增 `src/layout_audit.py`，结合合并单元格、字号、中英文字符宽和自动换行估算表格与文本框的实际渲染高度，确定性检测文本框与图表/图片重叠及表格末行/正文侵入页脚或超出底边，并接入 `visual_qa.py` 与本地预览构建流程。
   - 改进 `text_overflow.py` 的续页承接标题生成（长标题自动截断保留 `…（续）` 及多续页编号 `（续2）`），并在 `planner.py` 中过滤仅剩孤立数字的冗余续页。
3. **产品线路与上传服务增强（`web/app.py`、`web/static/app.js`）**
   - 任务接口返回 `expires_at`，前端在完成态明确提示文件预计过期时间。
   - 新增可选环境变量 `PPT_TRIAL_AUTH_TOKEN`（启用 `/api/*` Bearer/Token 鉴权）、`PPT_TRIAL_JOB_DIR`（持久任务存储目录）与 `PPT_TRIAL_RETENTION_SECONDS`（保留时长配置），默认不改变现有本地/Cloud 预览行为。
4. **离线回归与验证**
   - 新增 `tests/test_evidence_and_correspondence.py` 与 `tests/test_layout_audit.py`。全部源码通过 `python3 -m compileall`，前端通过 `node --check web/static/app.js`，合成多页 PPTX（含旋转文本、品牌页脚、换行表格与碰撞场景）已完成版式验收与 LibreOffice + Poppler 逐页渲染验证。
   - 待用户本地环境（Python 3.11+、Pydantic 2.8+ 及真实附件《2026ESMO胃癌新进展.pptx》《佐妥昔单抗.pptx》）执行 `python -m pytest -q` 与真实附件双路线（`--no-vlm --skip-qa` 及完整 VLM 路线）复测。
