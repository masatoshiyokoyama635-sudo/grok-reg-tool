# Architecture

## 项目概览

`grok-reg-tool` 是一个 Web 控制台 + Python 注册脚本组合项目：

- 前端：React + Vite，入口 `src/renderer/main.tsx`，主界面 `src/renderer/App.tsx`。
- 后端：Express + WebSocket，入口 `server/src/index.ts`。
- 注册流程：后端通过 `server/src/bot/registerBot.ts` 启动 Python 子进程。
- Python 入口：`register/runner.py` → `register/DrissionPage_example.py`。
- 邮件适配层：`register/email_register.py`，为注册流程提供 `get_email_and_token()` 与 `get_oai_code()`。
- Docker：`docker/Dockerfile` 构建 Node 前端/后端与 Python runtime；`docker/docker-compose.yml` 通过 `./data:/data` 持久化运行数据。

## 当前数据目录

Docker 中关键路径：

- `/data/config.json`：WebUI 设置，由 `server/src/settingsStore.ts` 读写。
- `/data/auth.json`：Web 登录信息，由 `server/src/authStore.ts` 读写。
- `/data/sso`：SSO 输出目录，由 `server/src/bot/registerBot.ts` 控制。
- `/data/outlook_mail_pool.json`：Outlook 邮箱池文件，由 WebUI/Express 和 Python 注册流程共同读写。

Outlook 邮箱池文件合成结构：

```json
{
  "version": 1,
  "updatedAt": "2026-06-14T00:00:00.000Z",
  "accounts": [
    {
      "id": "uuid",
      "email": "owned@example.com",
      "clientId": "microsoft-client-id",
      "refreshToken": "[REDACTED]",
      "status": "pending",
      "enabled": true,
      "used": false,
      "reservedAt": null,
      "lastUsedAt": null,
      "lastAuthAt": null,
      "lastError": "",
      "createdAt": "2026-06-14T00:00:00.000Z",
      "updatedAt": "2026-06-14T00:00:00.000Z"
    }
  ]
}
```

Outlook 邮箱 `password` 不再保存；真实 `refreshToken` 不应出现在 Git、日志、session 文件或前端列表默认显示中。

## Outlook 邮箱池架构

### 共享设置

文件：`src/shared/settings.ts`

已新增：

- `MailProviderMode = 'cloudflare' | 'outlook'`
- `OutlookPoolSettings`
- `AppSettings.mailProvider`
- `AppSettings.outlookPool`

作用：让 WebUI、后端、Python 配置桥都能知道当前验证码邮件来源。

### 共享 API 类型

文件：`src/shared/ipc.ts`

已新增 Outlook 邮箱池类型：

- `OutlookAccountSafe`
- `OutlookPoolSummary`
- `OutlookPoolListResult`
- `OutlookImportResult`
- `OutlookAccountVerifyResult`
- `OutlookLatestCodeResult`
- Renderer API 方法签名。

作用：统一前端和后端的 API contract。

### 服务端设置存储

文件：`server/src/settingsStore.ts`

已新增环境变量覆盖：

- `MAIL_PROVIDER`
- `OUTLOOK_POOL_PATH`
- `OUTLOOK_POLL_TIMEOUT_SEC`
- `OUTLOOK_POLL_INTERVAL_SEC`
- `OUTLOOK_MARK_USED_ON_ALLOCATE`

作用：Docker 首次启动或 VPS 环境中可通过 env 设置 Outlook 模式默认值。

### Outlook 账号池存储

文件：`server/src/outlookAccountStore.ts`

职责：

- 解析导入文本：推荐 `email----client_id----refresh_token`；兼容旧 `email----password----client_id----refresh_token`，但会忽略并丢弃 password 列。
- 按 email 去重，重复导入时更新旧记录。
- 只向前端返回 `OutlookAccountSafe`，隐藏 refresh token。
- 使用 lock 文件和临时文件 rename 实现较安全的 JSON 写入。
- 锁文件带 timestamp，Node/Python 都会回收超过阈值的 stale lock。
- 服务端限制池文件路径必须在 `DATA_DIR` 内，避免任意路径写入。
- 提供 runtime 更新方法给验证/取码路由写回 `status/lastAuthAt/lastError/refreshToken`。

### Outlook 邮件读取 helper

文件：`server/src/api/outlookMailApi.ts`

职责：

- 使用 refresh token 获取 Microsoft access token。
- 读取 Graph API / Outlook API 中的 INBOX 与 Junk。
- 复用 `server/src/api/emailApi.ts` 的 `extractVerificationCode()` 提取验证码。

注意：Node helper 主要服务 WebUI 的「验证账号/获取最新验证码」。实际注册路径由 Python helper 执行，Python 侧已实现 IMAP / Graph / Outlook API 三通道 fallback。

### Express API 路由

文件：`server/src/index.ts`

已新增路由：

- `GET /api/outlook-accounts`
- `POST /api/outlook-accounts/import`
- `POST /api/outlook-accounts`
- `PATCH /api/outlook-accounts/:id`
- `DELETE /api/outlook-accounts/:id`
- `POST /api/outlook-accounts/delete-bulk`
- `POST /api/outlook-accounts/:id/verify`
- `POST /api/outlook-accounts/:id/latest-code`

这些路由都位于 `/api` 鉴权之后；返回给前端的账号均为 `OutlookAccountSafe`，不含真实密码和 refresh token。

### 前端 UI

新增：

- `src/renderer/store/outlookAccountsStore.ts`：Outlook 邮箱池 Zustand store。
- `src/renderer/pages/OutlookPoolPage.tsx`：邮箱池页面，支持批量导入、单个添加、启停、已用状态切换、验证、取码、删除。

修改：

- `src/renderer/App.tsx`：新增「邮箱池」tab。
- `src/renderer/lib/webApi.ts`：新增 Outlook API 调用。
- `src/renderer/components/domain/SettingsForm.tsx`：新增 Cloudflare / Outlook 邮件来源选择与 Outlook 轮询配置。
- `src/renderer/pages/RegisterPage.tsx`：Outlook 模式 readiness 提示。

### Python 注册邮件适配

文件：`register/email_register.py`

职责：

- 保留 Cloudflare/vmail 邮件后端兼容逻辑。
- 当 `mail_provider == 'outlook'` 时：
  - 从 Outlook 池分配 `enabled=true`、`used=false`、有 refresh token、非 error 的账号。
  - 根据 `outlook_mark_used_on_allocate` 分配时写回 `used/lastUsedAt/reservedAt`。
  - 返回 `outlook-pool:{...}` JSON token 给 `DrissionPage_example.py` 的现有流程。
  - 在 `get_oai_code()` 中识别 Outlook token，读取 INBOX/Junk 并提取验证码。
  - 写回 `refreshToken/status/lastAuthAt/lastError`。
  - 与 Node 使用同路径 `.lock` 文件和临时文件 rename，降低并发写坏 JSON 的风险。
  - 临时文件以 `0600` 创建，避免短暂暴露 refresh token。
  - 根据分配时间过滤旧验证码，不在日志中打印验证码明文。
  - 邮件读取使用 IMAP / Graph / Outlook API 三通道 fallback；IMAP 显式使用 `ssl.create_default_context()` 校验证书。

## 关键调用链

### 现有 Cloudflare 注册调用链

1. WebUI `RegisterPage` 调用 `window.api.startRegister()`。
2. `server/src/index.ts` 的 `POST /api/run/start` 调用 `registerBot.start()`。
3. `server/src/bot/registerBot.ts` 解析运行时并 spawn Python。
4. `server/src/bot/registerRuntime.ts` 写入 `register/config.json`。
5. `register/runner.py` 运行 `register/DrissionPage_example.py`。
6. `DrissionPage_example.py` 调用 `email_register.get_email_and_token()` 与 `email_register.get_oai_code()`。
7. `email_register.py` 在 Cloudflare 模式下创建临时邮箱并轮询原邮件后端。

### Outlook 模式调用链

1. 用户在 WebUI「邮箱池」导入自有 Outlook 账号。
2. Express 写入 `/data/outlook_mail_pool.json`。
3. 用户在设置页选择 `Outlook 邮箱池`。
4. 开始注册时，`registerRuntime.ts` 把 Outlook 配置写入 `register/config.json`。
5. `email_register.py` 读取配置并从 Outlook 池分配邮箱。
6. 验证码阶段，`email_register.py` 使用 refresh token 读取 INBOX/Junk 并提取验证码。
7. 成功或失败状态写回 `/data/outlook_mail_pool.json`。

## 安全约束

- 不要提交真实 `.env`、`docker/.env`、`docker/data/`、`outlook_mail_pool.json`。
- `.gitignore` 和 `.dockerignore` 都必须忽略 Outlook 池 JSON、临时文件和锁文件。
- Outlook 邮箱密码不应保存到池文件；WebUI 不应默认回显 `refreshToken`。
- 生成账号密码可进入本地号池，但日志/WebSocket stdout 不应打印明文 `password`、`refreshToken`、`accessToken` 或 OTP 验证码。
- 首次启动默认生成随机 bootstrap password；如通过 `WEBUI_INITIAL_PASSWORD` 指定初始密码，日志不打印密码明文。
- 未修改初始密码时，服务端必须阻断受保护 API 和 WebSocket。
- WebSocket 必须校验 Origin（同 host 或 `PUBLIC_ORIGIN`/`ALLOWED_ORIGINS`），且 stdout/replay 不应包含明文密码或 OTP。
- Python 通过私有 `__ACCOUNT_JSON__` 事件把生成账号密码交给 Node 号池；该事件由 Node 拦截，不转发到 WebUI 日志。
- SSO txt、auth/config/accounts/outlook pool 等敏感文件写入尽量设置 `0600`。
- 该改造用途限定为用户自有系统/授权测试。
