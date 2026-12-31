# OutlookPush-Public

Windows 经典版 Outlook 的轻量级单文件邮件通知工具，支持 PushPlus 手机通知和可选的本地网络 AI 邮件查询及受控回复。

**当前版本：v1.0.16 · 通用公开版**。基于成熟的 OutlookPush v1.0.14 功能整理，公开版具有独立配置、版本历史及签名更新信任根，不内置任何使用者的 Token、网络地址、配对证书或账号。

[下载最新正式版](https://github.com/th2006464/OutlookPush-Public/releases/latest) · [AI 邮件接口接入指南](docs/AI-INTEGRATION.md) · [技术设计](docs/ARCHITECTURE.md) · [版本记录](CHANGELOG.md)

## 支持范围
- Windows 10/11，已安装 .NET Framework 4.8、经典版 Microsoft Outlook（OUTLOOK.EXE），普通用户权限。
- 不支持 New Outlook、Outlook 网页版及 macOS Outlook。工具使用当前 Windows 用户已有 Outlook MAPI 会话，无需邮箱密码或另装邮件服务器。
- 单 EXE，无第三方运行时依赖，具体大小见 Release；Windows 10 若没有 .NET Framework 4.8 需先安装。

## 快速使用
1. 下载 Release 中的 OutlookPush.exe 与 SHA256SUMS；在 PowerShell 用 Get-FileHash .\OutlookPush.exe -Algorithm SHA256 核对。
2. 打开经典版 Outlook，运行 EXE，双击托盘图标进入设置。
3. 登录 [PushPlus](https://www.pushplus.plus)，填写自己的 Token，选择通知内容并测试推送。
4. 按需勾选消息推送、开机启动、守护进程。只需要通知时保持邮件接口及远程回复关闭。
5. 如需让 AI 辅助处理邮件，参阅 [AI 接入指南](docs/AI-INTEGRATION.md)。读取与回复权限彼此独立，默认均关闭。

## 核心功能
- Outlook COM 事件驱动：默认 Inbox 根目录新邮件监听、断开重连、短时间补查、首次运行基线与持久去重。
- 独立推送开关：暂停期间不补推，恢复后只推新邮件。
- 可配置发件人/收件人/抄送/主题/摘要。通知内容由 PushPlus 服务处理，请遵守单位邮件政策。
- Token 由 Windows DPAPI CurrentUser 加密；无编译期内置 Token 或默认共享密钥。
- 可选 TLS 1.2 双向证书校验，限制绑定 IPv4、读取机地址与客户端证书 SHA-256 指纹。
- 查询默认收件箱与已发送，分页、搜索、按需返回正文，不修改已读状态。
- 可选 Outlook 原生 ReplyAll/Reply，先准确预览再逐封确认；安全加粗，默认仅新正文和可核实签名文字（不引用原邮件/图片/附件）；可明确选择原生引用，发送异常不盲目重试。
- 手动检查公开 GitHub 最新正式版，无需 GitHub Token；高级用户可使用独立的本地签名更新目录。

## 本地文件

全部保存在 %APPDATA%\OutlookPush-Public\，不读取其他版本配置。
- config.json：通知和程序设置；Token 用 DPAPI 保护。
- state.json：去重状态；logs\：滚动日志，可能含主题及发件人。
- mail-api-pairing.json：使用者本机与读取机的确切地址、公开证书指纹及端口；没有默认文件。
- reply-attempts\：远程回复防重尝试状态，不保存完整正文。

## 开发与构建
.NET SDK（可用 .NET 8 SDK）、.NET Framework 4.8 Targeting Pack、NuGet Microsoft.Office.Interop.Outlook 15.0.4797.1004。

~~~powershell
dotnet build OutlookPush.sln -c Release
dotnet run --project tests/Contract/Contract.csproj -c Release
~~~

产物 OutlookPush\bin\Release\OutlookPush.exe。WinForms / NoPIA Embedded Interop Types / AnyCPU，Release 不分发 PIA DLL/PDB/额外 config。32 位 Office 若 COM 互操作失败，使用匹配位数的构建，勿改动已签名发布包。

实际 Windows Outlook COM、组织安全软件、DPI、PushPlus 送达与升级重启因环境而异；在目标机器上通过 OutlookPush.exe --selftest 复核，不要未经批准发送真实工作邮件。

## 安全边界
仅在自己获授权的邮箱和可信私有网络使用；不得将邮件接口端口映射公网或公开 Tunnel。AI 必须取得用户对读取和每次回复的授权。不要共享 Token、私钥、完整配置、邮件原文及日志。项目采用 MIT License。

## v1.0.17 · 临时回复附件兼容性

默认 `signature_only` 丢弃所有临时回复附件，不再根据每次 Reply/ReplyAll 对象新生成的附件身份判断邮件变化。仍严格核验真实原邮件正文、账户、完整收件人、主题、签名、附件省略数量和最终无附件的状态。显式 `native` 仍保持原有引用/附件摘要检查；持久防重与独立授权机制不变。拒绝时提供不含邮件正文/地址的字段类型诊断，未添加邮件分类或可见标识。自动化测试与构建通过，真实 Windows 发送仍需验证。
