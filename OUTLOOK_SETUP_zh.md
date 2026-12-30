# 个人 Outlook.com 登录：一次性应用注册

Mail Island 现已接入 Microsoft 官方 OAuth 2.0 设备代码登录。程序不需要你的邮箱密码，也不需要客户端密钥；但 Microsoft 要求每个接入应用有自己的公开 **应用程序(客户端) ID**（一个 UUID）。这个 ID 是公开标识，可以发给维护者；**不要发送密码、客户端密钥、授权码或配置里的 refresh token**。

## 你需要做的一次性准备

个人 Microsoft 账户默认属于 Microsoft 服务目录，通常不能直接在那里注册应用。需要一个你能够管理应用的 Microsoft Entra 租户。官方注册文档列出的前提是 Azure 账户和租户；若你的个人账户打不开 App registrations，可以先开通 Azure 免费账户建立自己的默认目录（可能需要绑卡完成身份验证；是否符合免费条件、是否产生费用由 Microsoft 决定）。如果你已有可注册应用的 Azure/Entra 账户，直接使用它即可。

参考：[Microsoft 官方：注册应用程序](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app) · [官方：IMAP OAuth 登录与权限范围](https://learn.microsoft.com/en-us/exchange/client-developer/legacy-protocols/how-to-authenticate-an-imap-pop-smtp-application-by-using-oauth)

1. 用你的 Microsoft 账户登录 [Microsoft Azure 门户](https://portal.azure.com/) 或 [Microsoft Entra 管理中心](https://entra.microsoft.com/)，确认当前所在的是你自己的目录（如“默认目录”）。
2. 进入 **Microsoft Entra ID → 应用注册 → 新注册**。
   - 名称：例如 `MailIsland-personal`。
   - 支持的账户类型：选择 **仅个人 Microsoft 账户**（Personal Microsoft accounts only），或包含个人账户的“任何组织目录 + 个人 Microsoft 账户”。不要选只限单租户/组织。
   - 重定向 URI：留空。
   - 点击 **注册**。
3. 打开新应用的 **概述**，复制 **应用程序(客户端) ID / Application (client) ID**。形如 `xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx`。**不需要**创建客户端密码或证书。
4. 打开 **管理 → 身份验证 → 高级设置**，把 **允许公共客户端流 / Allow public client flows** 设为 **是**，点击 **保存**。本挂件是原生公共客户端，使用设备代码流。
5. （如界面可选）打开 **管理 → API 权限 → 添加权限 → 我使用的 API → Office 365 Exchange Online → 委托的权限**，勾选 `IMAP.AccessAsUser.All`，点击“添加权限”。仅需读取邮件的委托权限；**不要授予应用程序权限或管理员同意**，不需要 `SMTP.Send`。若某些仅个人账户的应用看不到该 API，可保留默认权限，挂件登录时仍会向 `https://outlook.office.com/IMAP.AccessAsUser.All` 请求用户同意。

把第 3 步的公开客户端 ID 填到挂件的 `Microsoft Client ID` 输入框即可，无需重新下载或打包；如果这个安装已经内置了 ID，保留默认值。也可以把它发给维护者用于内置默认值。**不要填写或发送**密码、客户端密钥、授权码、`refresh_token`，也不要把 `%APPDATA%\MailIsland\config.json` 上传到公共仓库。Client ID 是公开标识，会明文保存在本机配置的 `outlook_client_id` 和对应账号的 `client_id` 中。

## 完成后的登录步骤

1. 双击新版 `MailIsland.exe`，展开后点击底部“邮箱管理”。
2. 服务商选择 **Outlook.com（微软登录）**，填写你的个人 Outlook.com 邮箱地址，并在 `Microsoft Client ID` 中填写第 3 步复制的公开应用 ID（已内置时无需修改）。密码框会禁用；无需填应用专用密码或客户端密钥。
3. 点击 **使用 Microsoft 登录**，稍等出现一次性登录代码。挂件会把代码复制到剪贴板，并用系统默认浏览器打开微软官方登录页。
4. 在微软页面粘贴一次性代码，登录你的微软账户并同意读取邮件。
5. 授权成功并验证邮箱后，弹窗自动关闭；挂件显示“邮箱已连接 · 自动检查未读邮件”，仅预览未读邮件，不标为已读、不删除邮件。配置里保存的是用于续期的 refresh token（明文保存在本机配置），不是密码。如果以后修改密码、撤销授权或长期不用导致续期失效，在设置中重新登录。

## 常见提示

| 现象 / Microsoft 错误代码 | 优先检查 |
| --- | --- |
| 提示应用 ID 格式不正确 / 缺少 Client ID | 输入框和 `outlook_client_id` 应填第 3 步的应用程序(客户端) ID（8-4-4-4-12 的 UUID），不是密码、客户端密钥或租户 ID |
| 提示应用 ID 无效 / `invalid_client`、`AADSTS700016` | Client ID 是否复制完整；应用是否包含个人账户；当前租户是否选错 |
| `unauthorized_client`、`AADSTS7000218` | 应用“身份验证”里是否已开启“允许公共客户端流”并保存；不要使用客户端密钥认证 |
| `AADSTS65001` / 未同意所请求的权限 | 检查 IMAP 委托权限是否添加；个人应用若没有该 API，坚持个人账户类型或重新登录同意 |
| 登录代码过期 / `invalid_grant` | 代码只能用一次且有有效期；关闭弹窗后重新点“使用 Microsoft 登录” |
| Microsoft 显示需要管理员批准 | 使用了组织目录/工作学校账户策略；本挂件只针对个人 Outlook.com，不要拿管理员账号绕过限制 |
| 登录成功但邮箱提示无法连接 / AUTHENTICATE failed | 确认是个人 Outlook.com、该地址就是授权账户，且邮箱可正常收发；应用授权或续期失效时重新登录 |

本说明只针对个人 Outlook.com。Microsoft 365 工作/学校邮箱由各自组织管理员管理权限与策略，不在本次适配范围。
