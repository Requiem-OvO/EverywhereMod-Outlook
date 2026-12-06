# Everywhere Outlook 模组

让 Everywhere 管理你的 Outlook 邮箱与日历。

模组通过 Microsoft Graph 连接一个或多个 Microsoft 账户，并为 Everywhere 助手提供邮件与日历工具。
每项能力都由**每个账户独立**的三态策略管控（**始终允许** / **每次询问** / **始终拒绝**），并在模组内部强制执行，
因此即使宿主的工具审批模式为 *完全访问*，该策略依然生效。

## 功能

- **已连接的账户** —— 可连接任意多个 Microsoft 账户，其中一个为默认账户（工具调用未指定账户时使用）。
- **权限管理** —— 每个账户可独立配置六项能力：

  | 能力 | 默认值 |
  | :--- | :--- |
  | 读取日历 | 始终允许 |
  | 写入/修改日历 | 每次询问 |
  | 读取邮件 | 始终允许 |
  | 发送邮件 | 每次询问 |
  | 写入/修改邮件 | 每次询问 |
  | 删除邮件 | 每次询问 |

- **邮件工具** —— 列出文件夹、列出与搜索邮件、读取邮件、发送邮件、标记已读/未读、设置分类与重要度、
  删除（移到"已删除邮件"，可恢复，**不会**永久删除）。
- **日历工具** —— 按时间范围列出日程、读取日程、创建/修改/删除日程。

## 环境要求

- Everywhere 宿主 `1.0.0-canary` 及以上（模组 API `1.0.0`）。
- Microsoft Entra ID 应用注册需配置**移动和桌面应用程序**平台，并添加重定向 URI `http://localhost`
  （登录时模组会绑定随机回环端口）。

## 登录

登录使用 OAuth 2.0 授权码流 + PKCE，授权端点为
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize`，因此同时支持工作/学校账户与个人 Microsoft 账户。

请求的委托权限：`offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`。
`Mail.ReadWrite` 覆盖邮件的读取/修改/删除，`Calendars.ReadWrite` 覆盖日历的读取/写入；
上表中更细粒度的策略由模组侧强制执行，而非令牌本身。

授权回调由一个仅绑定回环地址的临时监听器接收。访问令牌与刷新令牌通过宿主密钥存储保存在系统凭据管理器中，
**不会**写入模组设置文件。

## 能力与网络披露

- **网络**：模组会向 `login.microsoftonline.com`（登录与刷新令牌）和 `graph.microsoft.com`
  （邮件与日历数据）发起出站 HTTPS 请求；登录期间会打开系统浏览器，并仅在登录期间在 `localhost` 绑定一个回环 TCP 端口。
- **本地文件**：模组只读写自身数据目录下的 `settings.json`；令牌保存在系统凭据存储中。
- **无遥测**：除上述 Microsoft 请求外，模组不收集也不发送任何数据。

## 构建

1. 将 `Everywhere.local.props.example` 复制为 `Everywhere.local.props`，并把 `EverywhereHost` 指向包含
   `mod-host.json` 的 Everywhere 安装目录。
2. 构建并打包：

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. 在 Everywhere 的 **模组** 页面导入生成的
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip`。

## 许可证

AGPL-3.0-only，见 [LICENSE](LICENSE)。