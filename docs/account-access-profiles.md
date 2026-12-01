# Outlook 账号访问配置

Outlook OAuth 账号通过两个独立字段决定 Token 端点和取信方式。普通密码型 IMAP 账号继续使用原有配置，不受这两个字段影响。

## 字段

### `mail_protocol`

- `auto`：先使用 Microsoft Graph，非连接类失败时回退到 OAuth IMAP。
- `graph`：只使用 Microsoft Graph，不回退 IMAP。
- `imap_oauth`：只使用 OAuth IMAP，不请求 Graph 邮件接口。

### `oauth_authority`

- `common`：使用 `https://login.microsoftonline.com/common/oauth2/v2.0/token`。
- `consumers`：使用 `https://login.microsoftonline.com/consumers/oauth2/v2.0/token`，适用于仅支持个人 Microsoft 账号的应用注册。

Graph 和 OAuth IMAP 都使用账号自身的 `oauth_authority`。协议只决定 Token scope 和后续邮件访问方式。

## 典型配置

| 号池类型 | `mail_protocol` | `oauth_authority` |
|---|---|---|
| 通用 Graph | `graph` | `common` |
| Personal account only Graph | `graph` | `consumers` |
| Personal account only OAuth IMAP | `imap_oauth` | `consumers` |
| 保持旧版自动回退行为 | `auto` | `common` |

## 数据库迁移

应用启动时会为 `accounts` 表自动增加：

```sql
mail_protocol TEXT DEFAULT 'auto'
oauth_authority TEXT DEFAULT 'common'
```

已有账号因此保持旧版 Graph 优先、IMAP 回退的行为。系统不会根据 Refresh Token 内容猜测账号类型；需要在管理界面或账号接口中明确分类。

## 接口字段

账号导入 `POST /api/accounts` 和账号更新 `PUT /api/accounts/<id>` 接受：

```json
{
  "mail_protocol": "graph",
  "oauth_authority": "consumers"
}
```

账号列表和详情接口会返回这两个字段。非法值会分别回退为 `auto` 和 `common`。

## 权限测试与测活

“权限测试”会对 Outlook OAuth 账号同时执行只读探测：

1. 使用账号配置的 `oauth_authority` 申请 Graph Token，并实际读取 `/me/messages?$top=1`。
2. 使用同一个 authority 申请 IMAP scope Token，并实际完成 XOAUTH2 登录和只读选择 `INBOX`。
3. 保存微软返回的 scope、Graph/IMAP 独立状态和综合健康状态。

综合状态包括：

- `all`：Graph 和 OAuth IMAP 都可用。
- `graph_only`：只有 Graph 实际读信成功。
- `imap_only`：只有 OAuth IMAP 实际登录成功。
- `token_invalid`：取信所需路径明确返回 Refresh Token 过期或授权撤销；超时、代理故障和 scope 不支持不属于此状态。
- `unavailable`：可以换取部分 Token，但实际协议访问均失败。

账号是否判定为“可用”仍服从 `mail_protocol`：`graph` 必须 Graph 成功，`imap_oauth` 必须 IMAP 成功，`auto` 任一成功即可。权限测试不发送邮件，也不包含 abuse 恢复。

管理界面顶部的“号池管理”会跳转到独立路由 `/account-pool`。该页面拥有独立模板、样式和脚本，与邮件管理首页完全分离，集中显示库存统计和权限状态，并提供搜索、健康状态/邮箱后缀/分组筛选、排序、分页、全选筛选结果、单个/选中/全量测试、失败重试、失败列表、测试历史，以及复制账密或完整 OAuth 账号信息。所有操作均要求有效登录会话。

### 账号池批量导入

账号池支持按行导入 OAuth 账号，每行格式为：

```text
邮箱----密码----client----RT
```

- 主邮箱已存在时，按邮箱地址忽略大小写匹配，替换密码、Client ID 和 Refresh Token；原分组、标签、备注、转发设置与游标、协议偏好和 authority 均保留。重新导入会恢复启用、清空旧权限状态，并从本次导入重新计算保活周期。
- 主邮箱不存在时创建新账号并放入“默认分组”，默认关闭转发。
- 同一批次中邮箱重复时采用最后一行；格式错误的行不会保存，并在导入结果中列出行号。
- “测试本次导入”包含本批次新增和替换的全部账号，固定并发 3。测试成功会恢复账号为启用状态，并用最新探测结果清除旧的 `token_invalid` 标记。

“本次导入”只保存在当前浏览器页面内；刷新页面后需重新导入或使用账号池现有的筛选、选择和测试功能。

## RT 更新与按账号保活

Graph 换 Token 的 scope 为 `https://graph.microsoft.com/.default offline_access`，OAuth IMAP 继续携带 `offline_access`，以请求签发新的 RT。每次换取 AT 成功后，系统都会把微软返回的新 RT 加密写回原账号，同时更新该账号的 `last_refresh_at`。未返回新 RT 时保留现有 RT。写回会核对 Client ID 和原 RT，并通过条件更新避免并发旧响应覆盖较新的凭据或手动重新导入的授权。AT 与 RT 不写入操作日志。

定时保活默认周期为 30 天，每天由现有调度器检查一次。每个账号从最近成功使用 RT 的时间独立计时；从未成功使用的账号从创建或重新导入时间开始计算。正常查信、查看详情、权限测试、转发取信中成功使用 RT，也会重置这个账号的周期。一个账号的活动不会推迟其他账号的到期时间。

到期后按账号的协议、authority 和分组代理读取收件箱最多一封邮件，并把成功或失败结果写入现有刷新历史（`scheduled`）。保活不转发邮件，也不修改转发开关或转发游标。“测试全部”等手动权限测试仍执行原有完整权限探测。

明确过期或撤销授权的账号标记为 `token_invalid` 并退出自动保活和转发轮询，之后的定时任务不再查询它。手动重新导入（或编辑为新的 Client ID/RT）后清除旧标记并重新开始 30 天周期；原有“测试本次导入”仍可立即验证授权。临时网络故障仅记录失败，自动保活最早在下一次每日检查重试，不会把网络错误误记为授权过期。

生产原有实现以所有账号的最后一次 `scheduled` 日志统一判断间隔；此逻辑已替换为按账号计算，既有日志仅用于历史查看。不需要数据库结构迁移。

## 取信协议与过期 Token

邮件列表中的每封邮件会记录实际取信来源。Graph 列表使用 Graph 获取详情，OAuth IMAP New/Old 列表使用同一台 IMAP 服务器获取详情；自动回退后不会再把 IMAP UID 交给 Graph 查询。

转发任务只有在账号配置的全部取信路径都明确返回 Refresh Token 已过期或授权已撤销时，才会把账号标记为 `token_invalid`，并从后续定时转发扫描中排除。Graph 临时超时后回退到未授权的 IMAP scope、连接重置和代理故障不会触发该标记。邮件首页会以“Token 过期”标记这类账号；重新导入授权信息后会恢复自动任务，可在账号池立即测试确认。

转发以账号的 `forward_last_checked_at` 为严格起点。账号没有有效游标时只初始化为当前时间，不发送已有邮件；候选邮件时间早于游标或无法解析时直接跳过，因此恢复服务不会补发历史邮件。

## 部署注意事项

部署前备份 `outlook_accounts.db`。数据库新增列不会删除或重写现有账号；如果需要回滚应用代码，可恢复旧镜像，新增列保留也不会影响旧版本读取。

2026-11-28 的 RT 保活改动已部署 PCHK，镜像为 `outlookemail:rt-keepalive-20261128`，ID `sha256:d9eb6f811b4811ec9882c0e8c934fd3586db98019fc7c4df394b88ba0bbdcfee`。已用一个正常账号验证 Graph 返回新 RT、加密保存和轻量查信成功，转发游标保持不变。全量 61 项测试通过，无数据库结构变更。

施工前备份为 `/opt/outlookEmail/backups/20261128-rt-keepalive`，旧镜像保留为 `outlookemail:rollback-before-rt-keepalive-20261128`。如需回退代码，将旧镜像重新标记为 Compose 使用的 `outlookemail:pool-csrf-hotfix-20260727-201428` 并只重建 `outlookemail`。优先保留现有数据库，避免覆盖施工后轮换的新 RT 和用户新导入的信息。
