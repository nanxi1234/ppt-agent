# PPT Agent 公网部署

当前生产环境使用 **Docker + Railway**。FastAPI 同时提供 API 和工作台静态页面，不需要单独部署前端或配置 CORS。

## 当前线上服务

```text
https://ppt-agent-production-4c3b9f47.up.railway.app
```

- Railway 项目：`ppt-agent`
- Railway 服务：`ppt-agent`
- 容器端口：`3000`
- 健康检查：`/healthz`
- 首次部署日期：2026-12-08

## 从 GitHub 自动部署

1. 将仓库推送到 GitHub 的 `main` 分支。
2. 在 Railway 新建项目并选择 **Deploy from GitHub repo**。
3. 连接 `nanxi1234/ppt-agent`，选择 `main` 分支。
4. Railway 会使用仓库根目录的 `Dockerfile` 构建镜像。
5. 在 **Settings → Networking** 中生成公网域名，并将 Target Port 设为 `3000`。
6. 在 **Variables** 中配置下方环境变量。

此后推送到 `main` 会触发重新部署。

## 使用 Railway CLI 部署

```powershell
npm install -g @railway/cli
railway login
railway link
railway up --service ppt-agent
railway domain
```

## 环境变量

基础运行配置：

```text
PORT=3000
PYTHONUTF8=1
PPT_TRIAL_JOB_DIR=/tmp/ppt-agent-jobs
PPT_TEMPLATE_DIR=/tmp/ppt-agent-templates
PPT_TRIAL_RETENTION_SECONDS=1800
PPT_TRIAL_MAX_JOBS=50
PPT_TRIAL_MAX_AWAITING_JOBS=20
PPT_TEMPLATE_MAX_COUNT=100
PPT_TEMPLATE_MAX_BYTES=2147483648
MAX_CONTEXT_CHARS=80000
DEFAULT_MAX_QA_ROUNDS=2
```

模型配置。未配置 `LLM_API_KEY` 时仍可使用本地模板填充，但模型规划和视觉理解不可用：

```text
LLM_API_KEY=<必填，启用模型模式>
LLM_BASE_URL=https://api.deepseek.com
LLM_MODEL=deepseek-flash
VLM_API_KEY=<可选>
VLM_BASE_URL=<可选>
VLM_MODEL=<可选>
STT_API_KEY=<可选>
STT_BASE_URL=<可选>
STT_MODEL=<可选>
HERO_IMAGE_API_KEY=<可选>
HERO_IMAGE_BASE_URL=<可选>
HERO_IMAGE_MODEL=<可选>
```

公网访问控制：

```text
PPT_TRIAL_ORIGIN=https://ppt-agent-production-4c3b9f47.up.railway.app
PPT_TRIAL_AUTH_TOKEN=<建议设置>
```

`PPT_TRIAL_ORIGIN` 必须与实际 Railway 域名一致。设置 `PPT_TRIAL_AUTH_TOKEN` 后，首次打开工作台时需要输入令牌，页面只会将其保存在当前浏览器会话中。工作台会同时使用请求头和同源 Cookie 访问 JSON、预览图片与下载文件。

## 健康检查

```powershell
$PUBLIC_URL = "https://ppt-agent-production-4c3b9f47.up.railway.app"
Invoke-RestMethod "$PUBLIC_URL/healthz"
Invoke-RestMethod "$PUBLIC_URL/api/config"
```

`/healthz` 预期返回：

```json
{"status":"ok","service":"ppt-agent","version":"1.0.0"}
```

## 上线验证记录

2026-12-08 已在当前线上服务完成以下验证：

- 首页、配置接口、模板接口和静态资源可访问。
- 真实上传 PPTX 模板与 Markdown 资料后，创建任务返回 `202`。
- 后台流程从 `INGESTING` 进入 `AWAITING_CONFIRMATION`，大纲接口返回 `200`。
- 确认大纲后任务进入 `DONE`，生成稿下载接口返回有效 PPTX。
- 幻灯片预览接口返回有效 PNG。

## 运行限制

- Railway 容器文件系统不是永久存储。任务文件保存在 `/tmp/ppt-agent-jobs`，并按 `PPT_TRIAL_RETENTION_SECONDS` 自动清理。
- Docker 镜像包含 LibreOffice、中文字体和字体渲染依赖，首次构建通常需要数分钟。
- Docker 构建会从仓库内 `assets/icons/raw.tar.gz` 恢复 12,000+ SVG 图标，因此直接使用 GitHub/Railway 的仓库构建也能获得完整图标库。
- 实例重启后，未过期任务可能丢失；生成稿应在任务有效期内存档。
- 生产环境应配置 `PPT_TRIAL_AUTH_TOKEN`，避免公网访客直接触发模型调用。
