# PPT Agent MVP

PPT Agent 是一个 Python 命令行工具。给它一份 PowerPoint 模板和一组原始资料，它会提取资料、识别模板中的可编辑槽位、规划大纲并生成新的 `.pptx`。规范母版和带历史样稿文字的业务 PPT 均可作为模板。生成器在原模板工作副本内克隆页面，沿用母版、版式和主题，产出的文本框、图片和原生表格可在幻灯片编辑器中继续编辑。分析器会把模板页里的原生图表和 SmartArt 标记为样例内容，并在新稿中移除这些数据对象。母版上的品牌元素继续沿用。

## 安装

需要 Python 3.11 或更新版本。进入项目根目录后创建虚拟环境并安装项目和测试依赖。

```bash
cd ppt-agent-mvp
python -m venv .venv
source .venv/bin/activate
python -m pip install -e '.[test]'
cp .env.example .env
python -m src.main --help
```

在 Windows PowerShell 中，使用 `py -3 -m venv .venv` 创建环境，运行 `.\.venv\Scripts\Activate.ps1` 激活，使用 `Copy-Item .env.example .env` 复制配置文件。安装后也可用入口命令 `ppt-agent --help`。

### 可选系统工具

| 工具 | 用途 | 缺少时 |
| --- | --- | --- |
| LibreOffice Impress 和 Poppler | `soffice` 导出 PDF，`pdfinfo` 和 `pdftoppm` 转成逐页 PNG，供模板视觉打标与输出质检使用 | 模板分析改用规则识别，生成后跳过视觉质检 |
| 模板中使用的字体和 Noto Sans CJK（思源黑体） | 尽量让 LibreOffice 与日常使用的办公软件采用相近的中文字宽、换行和行高 | LibreOffice 使用系统的替代字体，质检截图中的文字布局可能出现偏差 |
| `ffmpeg` | 从视频提取 16 kHz、单声道音轨 | 跳过相应视频并记录告警，继续解析音频和其他资料 |

Debian 或 Ubuntu 可通过系统包管理器安装这些工具。

```bash
sudo apt-get install libreoffice-impress poppler-utils fonts-noto-cjk ffmpeg
```

macOS 可使用 Homebrew 安装 LibreOffice、Poppler 与 FFmpeg，然后安装模板使用的字体和思源黑体。

```bash
brew install --cask libreoffice
brew install poppler ffmpeg
export PATH="/Applications/LibreOffice.app/Contents/MacOS:$PATH"
```

在 Windows 中，安装 LibreOffice Impress 与 Poppler，确认命令可从 `PATH` 找到。处理视频时再安装 FFmpeg。中文字体通过系统字体管理器安装。可运行 `soffice --version`、`pdfinfo -v`、`pdftoppm -v` 和 `ffmpeg -version` 检查对应命令。

## 模型配置

把已有的 OpenAI 兼容服务配置填入 `.env`，也可以通过同名环境变量注入配置。环境变量优先于文件中的值。

| 配置 | 用途和默认值 |
| --- | --- |
| `LLM_API_KEY`、`LLM_BASE_URL`、`LLM_MODEL` | 规划、填词、精简和长资料提炼。默认端点为 `https://api.openai.com/v1`，模型为 `gpt-4o`。`generate` 和 `run` 需要可用的文本模型。 |
| `VLM_API_KEY`、`VLM_BASE_URL`、`VLM_MODEL` | 模板打标、图片和扫描件理解、视觉质检。每个空值单独继承对应的 LLM 配置。复用 LLM 模型时，该模型需要支持图片输入。 |
| `STT_API_KEY`、`STT_BASE_URL`、`STT_MODEL` | 音视频转写。密钥和端点留空时继承 LLM 配置，模型默认 `whisper-1`。端点需要支持 `/audio/transcriptions`。 |
| `MAX_CONTEXT_CHARS` | 资料规划上下文预算，单位是字符，默认 80,000。按模型的上下文能力调节。 |
| `DEFAULT_MAX_QA_ROUNDS` | 视觉质检默认修复轮数，默认 2，可通过 `--max-qa-rounds` 覆盖。 |

资料片段、模板和成稿截图、音频片段分别在相应步骤发送给所配置的文本、视觉、语音服务。文字文件、Office 文档、可提取文本的 PDF 和网页正文能在本地解析。视觉服务不可用时，扫描 PDF 仍保留可提取内容，图片仍可注册为素材。语音服务不可用时，音视频资料会记录告警。

## 一键生成

准备模板 `./data/template.pptx`，把文件、目录、ZIP 和网页地址分别作为可重复的 `--input` 传入。以下命令将所有中间文件写到 `./work`。

```bash
python -m src.main run \
  --template ./data/template.pptx \
  --input ./data/report.pdf \
  --input ./data/metrics.xlsx \
  --input ./data/arch.png \
  --input ./data/interview.mp3 \
  --input ./data/attachments.zip \
  --input https://example.com/report \
  --work-dir ./work \
  --max-qa-rounds 2 \
  --out ./work/output.pptx
```

`./work` 是 `--work-dir` 的默认值。如果只需生成初稿，可加 `--skip-qa` 跳过成稿质检。若还希望模板只按规则识别，可同时指定 `--no-vlm`。该选项控制模板打标，图片与扫描件仍依据 VLM 配置解析。如已有同哈希的索引缓存，可加 `--force-analyze` 用当前设置重新打标。

## 分阶段使用

### 分析模板

```bash
python -m src.main analyze \
  --template ./data/template.pptx \
  --out ./work/template_schema.json \
  --no-vlm
```

默认可使用 VLM 结合页截图和形状清单标记动态槽位。缺少渲染工具时，规则分析通过位置、字号、内容、占位符属性和重复素材等线索识别候选。可以查看或调整索引中的 `layout_type`、`semantic_role` 和槽位约束。索引按模板内容的 SHA-256 和 `layout_revision` 缓存。用 `--force` 强制重跑。需人工指定静态保留的形状时，核对 `slots` 和 `omitted_samples`，从其中移出该形状，并记录目标形状的 `shape_id` 与 `group_path`。索引必须与生成所用的模板文件对应。

### 摄取资料

```bash
python -m src.main ingest \
  --input ./data/materials_folder/ \
  --input ./data/old_deck.pptx \
  --input https://example.com/report \
  --work-dir ./work \
  --out ./work/source_bundle.json
```

`source_bundle.json` 记录来源、分段正文、结构化表格、可复用的图片 ID 和告警。素材文件写入 `--work-dir` 下的 `assets/`。生成时通过 JSON 中的 `local_path` 读取图片。若移动工作目录，需把这些路径更新为新位置。

### 复用索引和资料生成

```bash
python -m src.main generate \
  --template ./data/template.pptx \
  --schema ./work/template_schema.json \
  --bundle ./work/source_bundle.json \
  --out ./work/output.pptx \
  --max-qa-rounds 2
```

`generate` 在 `--out` 的父目录写入 `slide_plan.json` 和 `qa_report.json`。`run` 将这些文件与 `template_schema.json`、`source_bundle.json` 一起写入 `--work-dir`。两条命令都将最终幻灯片写到 `--out` 指定的位置。

| 文件 | 包含内容 |
| --- | --- |
| `template_schema.json` | 原模板哈希、页面尺寸、各样板页的语义索引和槽位容量 |
| `source_bundle.json` | 来源处理状态、正文、表格、图片资产和告警 |
| `slide_plan.json` | 输出页序、样板页索引、填充后的原生槽位内容 |
| `qa_report.json` | 质检状态、修复轮数、逐页报告、告警及生效的字号和图片调整 |
| `output.pptx` | 根据上述信息生成的可编辑文稿 |

## 支持的资料

| 输入 | 提取方式 |
| --- | --- |
| `.txt`、`.md`、`.json`、`.yaml`、`.yml`、`.xml`、`.log`、`.rtf` 和常见代码文件 | 自动探测编码，按标题或长度分段。未知后缀会嗅探可识别格式，或在内容可读时作为纯文本处理。 |
| PDF | 逐页提取正文、表格与图片。有效字符少于 30 且含图的页面会尝试交给视觉模型转写。 |
| DOCX、PPTX | DOCX 按文档流提取文字、表格、图片。PPTX 按页保留文字、原生表格、并排栏目、图片与演讲者备注。模型模式会为嵌入图生成选图说明，定量文案仍以原生文字和表格为依据。 |
| `.xlsx`、`.xls`、`.csv` | 小表保留完整行。超过 30 个数据行时，保留表头、数值列统计及前 20 行样例。 |
| `.png`、`.jpg`、`.jpeg`、`.webp`、`.bmp`、`.gif`、`.tif`、`.tiff` | 注册本地图片资产，并在 VLM 可用时转写图中数据、架构关系或文字。按 MD5 去重，过滤过小和过于细长的素材。 |
| HTTP 和 HTTPS 网页 | 用 HTTP 客户端获取页面，抽取正文和标题，下载主要配图。配图失败时保留网页文字。 |
| `.mp3`、`.wav`、`.m4a`、`.mp4`、`.mov`、`.webm` | 音频直接转写，视频先提取音轨。超过 24 MB 的资料分段上传，普通 WAV 可用标准库切片，压缩音频通过 Python 包 PyAV 切片。优先使用模型返回的语音时间戳，纯文本响应则标记该上传片段的起始时间。 |
| 目录和 ZIP | 递归遍历，忽略隐藏文件和 `__MACOSX`。ZIP 解包设有深度、条目数和展开大小上限。 |

损坏、加密、无法读取或超时的单项资料会在 `source_bundle.json` 的 `warnings` 中注明。与失败文件无关的输入可继续使用。`.doc` 和 `.ppt` 应先保存为 `.docx` 和 `.pptx`。

## 规划和视觉质检

资料超过 `MAX_CONTEXT_CHARS` 时，规划器按来源并行提炼。若精简到该预算会丢失已识别的数字事实，生成会报告约束冲突。大纲根据引用的资料和样板页的文本容量拆分主题。当估计信息量超过所选版式字数预算的 1.3 倍时，会规划连续页。填词阶段逐槽位校验文字长度和段落数，超出约束时请求精简一次，并再次校验。精简后仍超限时，优先移到原页能容纳完整内容的槽位，必要时使用模板样板页续排，保留完整的数字、日期和单位。构建器在原生幻灯片 XML 中复用段落和字体样式，并以等比包含或居中裁剪的方式替换图片。

自动规划优先选用图表槽位互不遮挡的版式，为明确选中的来源表优先保留完整行列。遇到占用同一区域的图和表时，将冲突项移到独立页面。构建阶段移除未填充的样例图、空表、旧统计图和图注，清理不依赖视觉质检。

视觉检查报告文字溢出、元素遮挡、模板占位内容残留和严重留白。默认第一轮针对溢出的槽位精简文字或处理残留占位内容，第二轮对仍溢出的槽位尝试减少 1.5 pt 字号，最低 10 pt。达到轮数上限或修复效果不佳时保留已检验的最佳版本。用 `--max-qa-rounds 0` 只检查，用 `--skip-qa` 跳过整个成稿视觉检查。存在剩余问题时，可根据 `qa_report.json` 的页码、槽位和建议在幻灯片编辑器中复核。

## 私有上传试用

上传工作台采用四屏流程：素材体检 → 大纲确认 → 构建质检 → 预览交付。大纲阶段可逐页调整版式原型、五轨视觉路线和逐页讲稿开关；交付页提供“精简文案 25%”“切换图表/换图”“更换版式”三个快捷动作，以及自然语言局部修改。产物仍由原生 PPTX 构建器生成。

```bash
python -m pip install -e '.[web,test]'
python -m uvicorn web.app:app --host 127.0.0.1 --port 3000
```

Windows PowerShell 可直接运行：

```powershell
.\.venv\Scripts\python.exe -m uvicorn web.app:app --host 127.0.0.1 --port 3000
```

本地填充模式按模板槽位填入上传资料的原文片段、兼容的表格和图片。它可用于核对版式和下载可编辑文稿；扫描件转写、语音转写和语义规划需要模型模式。工作台仅在服务器已配置 LLM 时启用模型生成。若通过认证的 Cloud HTTP 预览访问，可将 `PPT_TRIAL_ORIGIN` 设为该预览的 HTTPS origin。

一次可提交一份 PPTX 模板和最多 24 份资料，总计 96 MiB。收到任务编号后可以关闭页面，在同一浏览器重新打开试用页会恢复最近的任务。任务结束后删除原始上传文件，生成稿和截图在当前 Cloud 工作区保留一小时，期间重启服务仍可下载。工作台通过 Cloud 预览的登录层限制访问，部署时应保留等效的身份验证。

主要接口：

| 接口 | 用途 |
| --- | --- |
| `GET /api/templates` | 模板健康摘要、广告页与占位图清理统计 |
| `POST /api/templates/upload` | 上传模板、生成健康档案并返回可复用 `template_id` |
| `POST /api/jobs` | 上传资料并创建任务；也可使用 `template_id` 替代重复上传模板 |
| `GET /api/jobs/{id}/plan` | 获取待确认大纲、版式、视觉路线与讲稿 |
| `GET /api/jobs/{id}/events` | SSE 阶段进度、快照重连和终态通知 |
| `POST /api/jobs/{id}/confirm` | 提交大纲修改并继续构建 |
| `POST /api/jobs/{id}/confirm-outline` | `confirm` 的标准接口别名 |
| `POST /api/jobs/{id}/repaint` | 对指定页面执行快捷重绘 |
| `POST /api/jobs/{id}/slides/{idx}/regenerate` | 按自然语言要求执行单页重绘，索引从 0 开始 |

## V1.1 质量引擎

- `src/template_analyzer.py`：商业模板清洗、严格槽位预算、主题色、重复导航识别、占位图哈希、真实尾页定位。
- `src/layout_director.py`：按页面任务重新选择模板载体，阻止正文误用封面/章节页、图表落入缩略图槽，并将并列文字匹配到卡片标题与正文槽。
- `src/ingestors/pdf_ingestor.py`：PDF 正文、原生表格、嵌入图片与图注锚点矢量图裁切。
- `src/distiller.py`：长文、多页或多文件资料的条件提炼；数值指标保留原文、页码和逐字账本。
- `src/visual_pipeline.py`：原论文图、原生表/图、300 DPI 科研图、原生可编辑图示、AI/本地概念插图五轨路由，并生成中文讲稿。
- `core/diagram_compiler.py`：把流程图、纵向分层、对比栏和 2×2 矩阵编译为原生 PowerPoint 形状与连接器。
- `core/svg_slot_injector.py`：接入 MIT 许可的 `hugohe3/ppt-master` SVG→DrawingML 编译器，将 SVG 局部注入现有模板并迁移形状 ID、媒体关系和组合边界。
- `core/icon_service.py`：检索 12,000+ 上游 SVG 图标，支持中文关键词、动态染色和原生矢量图标注入。
- `core/chart_sandbox.py`：四类确定性图表。安装 `matplotlib` 时使用出版级模板；Python 3.14 等无可用轮子的环境自动使用 Pillow 300 DPI 渲染器。
- `core/hero_visual.py`：OpenAI 兼容概念图接口；无 Key、超时或接口异常时自动生成同色系本地概念卡。
- `core/qc_reflector.py`：PPTX 重载、残留词、标题截断、占位图哈希、导航高亮和碎词门禁；最多两轮 Contact Sheet 视觉反思。
- `web/app.py`：SSE 进度、模板健康档案复用、任务级写锁、失败状态保留和安全上传边界。

当前部署仍是 FastAPI + 进程内线程工作队列。Redis/ARQ、React/Vite 客户端和跨云模型 Failover 属于后续平台化迁移项；单实例 Railway 试用环境使用当前实现即可完成上传、规划、人工确认、生成、质检和下载。

### PPT Master 第三方资产

第三方源码和 SVG 原始资产不提交到主仓库。首次检出后运行：

```powershell
.\.venv\Scripts\python.exe scripts\vendor_ppt_master.py
.\.venv\Scripts\python.exe scripts\sync_ppt_master_icons.py
```

图标索引和 MIT 许可证会进入版本控制；`third_party/` 与
`assets/icons/raw/` 由同步脚本按需重建。GitHub Actions 的镜像发布流程会在
Docker 构建前自动执行图标同步。

完整回归：

```powershell
$env:PYTHONUTF8='1'
.\.venv\Scripts\python.exe -m pytest -q
```

## 公网部署

当前生产环境采用 Docker + Railway，线上地址为
`https://ppt-agent-production-4c3b9f47.up.railway.app`。Railway、GitHub 和环境变量
配置步骤见 [DEPLOYMENT.md](DEPLOYMENT.md)。生产镜像使用 `requirements.txt` 锁定依赖，
监听 `0.0.0.0:$PORT`，并通过 `/healthz` 做健康检查。

## 开发与验证

```bash
python -m pytest -q
python -m src.main --help
python -m src.main analyze --help
python -m src.main ingest --help
python -m src.main generate --help
python -m src.main run --help
```

测试通过本地构造的模板验证 OOXML 关系、文本样式、嵌套形状、图片和原生表格，并模拟模型与网络请求验证 CLI 流程。可用 LibreOffice 做渲染验证。实际模型接入需要对应服务的有效配置，Office、WPS 和 Keynote 的打开与显示效果需在各自客户端中验收。
