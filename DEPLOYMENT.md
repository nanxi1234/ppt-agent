# PPT Agent 公网部署

本项目采用 **Docker + Render** 部署。前端由 FastAPI 同源提供，不需要单独部署静态站点或配置 CORS。

## 1. 推送 GitHub

```powershell
cd D:\文档类\AI学习\ppt_agent_merged
git init -b main
git add .
git commit -m "prepare PPT Agent production deployment"
git remote add origin https://github.com/<你的账号>/<仓库名>.git
git push -u origin main
```

## 2. Render 部署

1. 在 Render 选择 **New → Blueprint**。
2. 连接上述 GitHub 仓库；Render 会读取根目录的 `render.yaml`。
3. 在环境变量页面填写密钥（只填 Key）：

```text
LLM_API_KEY
VLM_API_KEY
VLM_BASE_URL
VLM_MODEL
STT_API_KEY
STT_BASE_URL
STT_MODEL
HERO_IMAGE_API_KEY
HERO_IMAGE_BASE_URL
HERO_IMAGE_MODEL
PPT_TRIAL_ORIGIN
PPT_TRIAL_AUTH_TOKEN
```

`PPT_TRIAL_ORIGIN` 在首次获得 Render 域名后填写，例如
`https://ppt-agent-xxxx.onrender.com`。未配置 VLM 时，系统会自动跳过视觉反思但保留代码硬门禁。

如果设置 `PPT_TRIAL_AUTH_TOKEN`，首次打开工作台时页面会提示输入该令牌，并仅保存在当前浏览器会话中。

## 3. 健康检查

```powershell
$PUBLIC_URL = "https://你的服务名.onrender.com"
Invoke-RestMethod "$PUBLIC_URL/healthz"
Invoke-RestMethod "$PUBLIC_URL/api/config"
```

预期 `/healthz` 返回：

```json
{"status":"ok","service":"ppt-agent","version":"1.0.0"}
```

## 4. 平台注意事项

- Render 会注入 `PORT`；容器内固定监听 `0.0.0.0`。
- 免费实例会休眠，上传和模型生成期间请保持页面轮询。
- 免费实例没有持久磁盘。任务文件存入系统临时目录，并按
  `PPT_TRIAL_RETENTION_SECONDS` 自动过期，符合当前一小时左右的交付模式。
- LibreOffice 负责视觉质检和逐页预览，镜像体积较大，首次构建通常需要数分钟。
- 生产环境应配置 `PPT_TRIAL_AUTH_TOKEN`，否则任何拿到公网地址的人都能触发模型调用。
