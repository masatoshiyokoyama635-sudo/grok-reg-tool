# Progress

## 2026-06-14 — Outlook 邮箱池接入（实现完成，已通过本地验证）

### 背景

用户已在 VPS 上成功部署 `grok-reg-tool` Docker 服务，并决定不再使用 `cloudflare_temp_email` 邮件后端，改为接入自己拥有的 Outlook/Hotmail 邮箱池。用途声明：仅用于自有系统/授权测试，不用于批量注册第三方平台。

### 已完成

- 已克隆项目到 `E:/vis project/grok_reg_tool`。
- VPS Docker 部署已成功：容器 `grok-reg-tool` 运行中，端口 `6657` 已监听。
- 已完成方案规划并获得用户批准：`C:/Users/Admin/.claude/plans/floofy-hugging-snail.md`。
- 已保存中断会话摘要：`C:/Users/Admin/.claude/session-data/2026-06-14-grok-outlook-pool-session.tmp`。
- 已修改共享设置类型：`src/shared/settings.ts`
  - 新增 `mailProvider: 'cloudflare' | 'outlook'`。
  - 新增 `outlookPool` 设置。
  - 设置校验改为按邮件来源条件校验。
- 已修改共享 API 类型：`src/shared/ipc.ts`
  - 新增 Outlook 邮箱池安全返回类型、导入/列表/校验/取码结果类型。
  - 新增 RendererApi 的 Outlook 邮箱池方法签名。
- 已修改服务端设置存储：`server/src/settingsStore.ts`
  - 新增 Outlook 相关环境变量覆盖。
  - `OUTLOOK_MARK_USED_ON_ALLOCATE` 现在会真正生效。
  - `config.json` 写入后设置 `0600` 权限（本地/Windows 可能忽略）。
- 已新增服务端 Outlook 账号池存储模块：`server/src/outlookAccountStore.ts`
  - 目标存储文件：`/data/outlook_mail_pool.json`。
  - 支持导入解析、去重更新、隐藏敏感字段、lock + 原子写入。
  - 推荐导入格式：`email----client_id----refresh_token`。
  - 兼容旧四列格式 `email----password----client_id----refresh_token`，但会忽略并丢弃 Outlook password 列，不再落盘。
- 已新增服务端 Outlook 邮件读取 helper：`server/src/api/outlookMailApi.ts`
  - 支持 Microsoft token endpoint 尝试。
  - 支持 Graph / Outlook API 读取 INBOX/Junk。
  - 复用现有验证码提取逻辑。
  - 外部 API 响应处理已从 `any` 改为 `unknown` + runtime guard。
- 已完成 `server/src/index.ts` Outlook 路由接入：
  - `GET /api/outlook-accounts`
  - `POST /api/outlook-accounts/import`
  - `POST /api/outlook-accounts`
  - `PATCH /api/outlook-accounts/:id`
  - `DELETE /api/outlook-accounts/:id`
  - `POST /api/outlook-accounts/delete-bulk`
  - `POST /api/outlook-accounts/:id/verify`
  - `POST /api/outlook-accounts/:id/latest-code`
  - JSON body limit 已从 `1mb` 调整到 `5mb`。
  - 关键外部请求/写接口已增加轻量限速。
  - Express 4 async route 已补充显式错误捕获。
- 已完成前端 WebUI 接入：
  - `src/renderer/lib/webApi.ts` 新增 Outlook API 调用。
  - `src/renderer/store/outlookAccountsStore.ts` 新增 Outlook 邮箱池状态管理。
  - `src/renderer/pages/OutlookPoolPage.tsx` 新增邮箱池页面，支持批量导入、单个添加、启停/已用切换、验证、取码、删除。
  - `src/renderer/App.tsx` 新增「邮箱池」tab；首次改密时不再请求受保护 API/WS。
  - `src/renderer/components/domain/SettingsForm.tsx` 新增邮件来源选择和 Outlook 池配置。
  - `src/renderer/pages/RegisterPage.tsx` 新增 Outlook 模式 readiness 提示；停止按钮错误会 toast。
  - `src/renderer/pages/PoolPage.tsx` 默认不再把 SSO 明文渲染进 DOM。
- 已完成运行时/Python 适配：
  - `server/src/bot/registerRuntime.ts` 写入 `mail_provider`、`outlook_pool_path`、轮询参数到 `register/config.json`。
  - `register/email_register.py` 保留 Cloudflare/vmail 兼容；Outlook 模式从邮箱池分配账号、读取 INBOX/Junk 验证码、写回状态。
  - Python 侧实现与 Node 侧兼容的 `.lock` 锁文件 + 临时文件原子写入。
  - Python 侧加入 IMAP / Graph / Outlook API 三通道 fallback。
  - IMAP 连接显式使用 `ssl.create_default_context()` 校验证书。
  - `markUsedOnAllocate=false` 时只设置 `reservedAt`，不设置 `used/lastUsedAt`。
  - 验证码时间过滤加入 60 秒容忍窗口。
  - refresh token fallback 链会返回最新 token，避免轮换丢失。
  - INBOX/Junk 其中一个邮箱读取失败时保留另一个成功结果。
- 已更新部署配置：
  - `.gitignore` 和 `.dockerignore` 显式忽略 `outlook_mail_pool.json`、临时文件和锁文件，避免敏感池文件进入 Git 或 Docker build context。
  - `.env.example`、`docker/.env.example` 增加 Outlook 模式环境变量示例。
  - `docker/docker-compose.yml` 增加 Outlook 环境变量传递，并使用空默认值避免覆盖 WebUI 保存的设置。
  - 新增 `WEBUI_INITIAL_USERNAME`、`WEBUI_INITIAL_PASSWORD`、`PUBLIC_ORIGIN`、`ALLOWED_ORIGINS` 示例/传递。
- 已完成安全加固：
  - 首次启动不再使用公开 `admin/admin` 固定密码；默认生成随机 bootstrap password 并打印到日志。
  - 如果用 `WEBUI_INITIAL_PASSWORD` 指定初始密码，不打印密码明文，只提示来自环境变量。
  - 未改初始密码时，服务端阻断受保护 API 和 WebSocket；改密后清空旧 session。
  - WebSocket 增加 Origin 校验（同 host 或 `PUBLIC_ORIGIN`/`ALLOWED_ORIGINS`）。
  - Outlook 相关 async route 增加错误处理，避免 Express 4 未捕获 rejection。
  - 服务端限制 Outlook 池路径只能位于 `DATA_DIR` 内。
  - 服务端 settings 保存增加运行时校验。
  - 日志与错误脱敏规则覆盖 `refreshToken/accessToken/Authorization Bearer`。
  - Python Outlook 取码按分配时间过滤旧验证码，不打印验证码明文。
  - Python 验证码页 DOM 摘要不再输出 input value。
  - Python 浏览器代理日志隐藏 userinfo。
  - Python SSO API push 不再禁用 TLS 校验。
  - SSO 输出 txt、auth/config/accounts/outlook pool 等敏感文件写入尽量设置 `0600`。
  - Node/Python 锁文件增加 stale lock 恢复。
  - 登录、改密、运行启动、邮箱导入/验证/取码、SSO 验活、邮件测试等接口增加轻量限速。

### 已验证

- `npm run typecheck`：通过。
- `npm run server:build`：通过。
- `python -m py_compile register/email_register.py register/DrissionPage_example.py`：通过。
- `npm audit --audit-level=high --omit=dev`：通过，生产依赖无 high 漏洞。
- 最终 code-review / security-review 轻量复审：返回 no blockers。
- `git status --short` 已确认敏感运行时文件未被跟踪；当前有大量代码改动和新增文件待用户确认后提交。

### 剩余风险 / 后续可选

1. 完整 `npm audit --audit-level=high` 仍报告 Vite/esbuild dev 依赖 high，npm 建议 `npm audit fix --force` 升到 Vite 8（破坏性升级）。生产依赖 high audit 已清零，Docker 生产镜像会 prune devDependencies；后续如要彻底清空完整 audit，需要单独评估 Vite 8 升级。
2. Node WebUI Outlook 验证 helper 只有 Graph/Outlook API fallback；Python 注册路径已有 IMAP/Graph/Outlook 三通道。为了避免误伤 IMAP-only 账号，WebUI 验证失败只写 `lastError`，不会自动把账号置为 `error`；缺少 client_id/refresh_token 的账号仍会置为 `error`。
3. 邮件后端 URL 仍有“已认证管理员可配置任意 http(s) URL”的 SSRF 能力边界；单管理员自部署可接受。如部署在高敏内网/多管理员场景，建议增加私网 IP 阻断或 allowlist。
4. Outlook refresh token 仍会明文保存在 `/data/outlook_mail_pool.json`，必须确保 Docker volume、备份、日志和远程排障流程安全。
5. 尚未做真实 Outlook 账号 smoke test；建议部署后用自有测试账号在 WebUI 导入、验证、取码，并跑一轮注册。

### 下一步建议

1. 用户确认改动后，可提交 Git commit。
2. 在 VPS 上重新构建/部署 Docker。
3. 首次启动查看 `docker logs grok-reg-tool` 获取随机 bootstrap password，登录后立即修改账号密码。
4. WebUI 切换到 Outlook 邮箱池，导入三列格式账号：`email----client_id----refresh_token`。
5. 用测试账号执行一次“验证/取码/注册”smoke。
