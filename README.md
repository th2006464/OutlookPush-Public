# OutlookPush-Public

Windows 经典版 Outlook 的轻量级单文件邮件通知工具，支持 PushPlus 手机通知和可选的本地网络 AI 邮件查询及受控回复。

**当前版本：v1.0.23 · 通用公开版**。基于成熟的 OutlookPush v1.0.14 功能整理，公开版具有独立配置、版本历史及签名更新信任根，不内置任何使用者的 Token、网络地址、配对证书或账号。

[下载最新正式版](https://github.com/th2006464/OutlookPush-Public/releases/latest) · [AI 邮件接口接入指南](docs/AI-INTEGRATION.md) · [技术设计](docs/ARCHITECTURE.md) · [版本记录](CHANGELOG.md)

## 支持范围
- Windows 10/11，已安装 .NET Framework 4.8、经典版 Microsoft Outlook（OUTLOOK.EXE），普通用户权限。
- 不支持 New Outlook、Outlook 网页版及 macOS Outlook。工具使用当前 Windows 用户已有 Outlook MAPI 会话，无需邮箱密码或另装邮件服务器。
- 单 EXE，无第三方运行时依赖，具体大小见 Release；Windows 10 若没有 .NET Framework 4.8 需先安装。

## 快速使用
1. 下载 Release 中的 OutlookPush.exe 与 SHA256SUMS；在 PowerShell 用 Get-FileHash .\OutlookPush.exe -Algorithm SHA256 核对。
2. 打开经典版 Outlook，运行 EXE，双击托盘图标打开控制中心；详细配置从「高级设置」进入。
3. 如需消息推送，登录 [PushPlus](https://www.pushplus.plus)，填写自己的 Token，选择通知内容并测试推送。
4. 按需开启消息推送、开机启动、守护进程，常用开关即时生效。只需要通知时保持邮件接口及远程回复关闭。
5. 如需让 AI 辅助处理邮件，右键托盘开启「邮件只读接口」。首次自动生成配对信息，复制给自己的 AI；AI 发起配对后，本机点击允许，即保存设备 IP 和公开证书指纹。无需手工创建 JSON。读取、回复和远程推送管理权限彼此独立，默认均关闭。详见 [AI 接入指南](docs/AI-INTEGRATION.md)。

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
- mail-api-pairing.json：使用者本机与读取机的确切地址、公开证书指纹及端口；首次批准配对后自动创建。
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


## v1.0.18 · 新建邮件与手动启动接管旧版

- 新建邮件接口：`POST /v1/compose/prepare`（`to`、可选 `cc`、`subject`、`body`），`POST /v1/compose/send`（仅一次性 `draftId`）。复用双向 TLS 与主动开启的「远程邮件发送 / 回复」权限；健康检查新增 `composeAvailable`。完整实际发件账号、To/CC、主题、正文逐封确认后提交。默认账号必须唯一对应 Outlook 默认收件箱存储，拒绝地址重定向、BCC、任意 HTML、附件与未批准正文变化。加粗依旧采用安全标记；新建邮件不自动提取签名，如需签名请纳入已批准正文。防重复与结果未知禁止自动重试机制不变。[新邮件配对及调用说明](docs/new-mail-api.md)。
- 手动启动较新版本时，仅在确定为同用户、同会话、同发布签名的旧版之后显示“新版接管”确认。等待已有守护进程协作退出，优先使用协作退出事件，旧版则由 Windows Restart Manager 请求正常退出；严格核对 PID 和启动时间、不强杀、不关闭 Outlook、不覆盖旧文件。若旧版无法自动响应，提示从旧版托盘退出，新版继续等待接管。相同或较新版本已在运行、身份不确定时不停止其他进程。配置与已有邮件权限策略保持不变；重启后需主动开启接口。
- 签名升级清单中仅嵌入早期版本清单用于核验，当前版清单不自引用；私有与公开版本使用各自独立密钥、升级锁和进程识别。自动化测试覆盖新建邮件授权、地址与正文核验、防重和版本接管策略；真实 Windows COM 创建/发送及跨版本实际退出仍需实机测试。

## v1.0.19 · 远程消息推送管理

在 Windows 托盘开启已配对的“邮件只读接口”，再单独勾选“远程消息推送管理”并确认授权。关闭接口、撤销勾选或退出程序即撤销远程写入授权；已保存的 PushPlus 推送开关和恢复时间仍跨重启保留。仅允许已配对 IP 与双向 TLS 证书访问，不可修改邮件读取或发送授权、推送令牌、收件人、TLS 或其他配置。

- GET `/v1/push`：查询 `pushEnabled`（推送开关）、`pushConfigured`（已配置令牌）、`pushManagementEnabled`（远程写权限）、`connected`（Outlook 连接状态）。这些状态不代表 PushPlus 送达成功。
- POST `/v1/push`：仅接受 `Content-Type: application/x-www-form-urlencoded` 和严格的 `enabled=true` 或 `enabled=false`。同一目标重复请求不会重置恢复时间。失败不报告成功；超时后先查询状态。
- 已配对客户端：`python3 tools/dot_reader.py --server-pin <SERVER_SHA256> --push-status`；用户明确要求开启/关闭时使用 `--set-push true` 或 `--set-push false`（公共版本还需传入已配对主机与证书目录）。
- 关闭时取消待处理及重试任务，已被服务端接受的通知无法撤回；重新开启只发送恢复后收到的邮件，不补发之前的历史。无已配置令牌时拒绝远程开启。邮件监控与读取接口独立，不会因关闭消息推送而停用。


## v1.0.20 · 首次设备配对

- 首次开启「邮件只读接口」时自动选择本机私有 IPv4（多个地址时让用户选择），生成短期服务器证书和 5 分钟一次性随机配对信息。
- AI 在自己的读取设备运行 `tools/pair_reader.py`，从标准输入读取复制的配对信息，自动生成或复用自己的客户端证书；TLS 验证服务器指纹后才提交配对码。Windows 仅在本机用户确认真实来源 IP 和客户端指纹后保存配对。拒绝、超时、错误码及保存失败均不授予访问。
- 未配对时禁止所有邮件查询、发送及推送管理；配对后严格限制同一来源 IPv4 与客户端证书，写入权限仍须另行开启。已有配对继续工作；网络或读取设备变化时从托盘重新配对。
- 完成合约、TLS、Python 生成/复用证书、跨语言真实 loopback 握手及模拟批准、失败保护验证。Windows 真实弹窗和企业安全软件兼容性仍须在实际目标机验收。

## v1.0.21 · 面向 AI 学习的只读加速
- 独立快速统计（邮件数量、最早和最新日期）及 Outlook GetTable/GetArray 轻量批量索引；每页最多 250 条、一次创建 5 分钟有效快照，后续稳定分页不再逐封重复查询。范围明确为默认收件箱/已发送中的 IPM.Note 邮件类；旧接口仍保留。
- 指定邮件 ID 读取正文，按 12,000 UTF-16 单元分段、校验完整正文 SHA-256，跨段内容变化则停止并要求重读。可按保守引用边界提示选择仅最新正文；不删除、不修改原文、不读取附件或其他文件夹。
- 新增 tools/learning_reader.py：分页统计、历史增量候选、完整/仅最新正文、已复核本地指纹台账。只在实际学习并整理成功后记录，台账不存正文、主题、姓名、原始 EntryID；不自动发送邮件或改变推送状态。
- 旧版查询、配对、签名更新、远程发送和推送开关维持原权限。通用读取逻辑已在 Windows Outlook 实机验证；公开版编译、合同及 Python 互操作测试通过。不同用户邮箱配置仍需自行实测。详见 [AI 接入指南](docs/AI-INTEGRATION.md)。

**重要升级实测：** 在约 1.4 万封邮件的 Windows Outlook 缓存中，旧版逐封分页约 4 分钟；新版计数约 1 秒以内、完整轻量索引约 4 秒。超过旧版 12,000 字符上限的约 5.7 万 UTF-16 单元长正文，在约 0.4 秒完成分段读取并通过完整 SHA-256 校验。详见 [性能与 AI 学习指南](docs/AI-LEARNING-BENCHMARK.md)，此为匿名化单环境参考，不保证所有机器速度一致。

## v1.0.22 · 现代控制中心
- 双击托盘图标打开原生 WinForms 控制中心。Outlook 连接状态、最后收信时间、消息推送、邮件只读接口、远程发送/回复、远程推送管理、开机启动与守护进程集中显示。
- 常用开关点击立即生效并按实际状态刷新；配对未完成显示待配对，远程写入开关禁用。远程发送和推送管理仍分别需要本机明确授权；关闭接口/退出后授权失效，保留所有原有只读、发送及推送限制。
- 连接信息、重新配对、测试推送、重新连接、检查更新、日志和高级设置直接可达。高级设置保留详细配置、保存及关闭逻辑。停留在控制中心不增加网络请求或 Outlook 邮件扫描。
- Apple 视觉与 OpenUI 数据/事件契约：Outlook 蓝、系统明暗/高对比度、分组、原生开关、键盘焦点、可滚动高 DPI 布局。不新增外部依赖或常驻进程。
- 编译、控制中心状态契约、原有安全和升级回归测试通过；Windows 实际界面、125%/150% DPI 及键盘交互待实机验证。详见 [UI 设计规范](docs/UI-DESIGN.md)。

## v1.0.23 · 单屏紧凑控制中心
- 双击后默认逻辑尺寸 540×405（原 570×680），标题、连接状态、最后收信合并紧凑排列。仅显示消息推送、邮件只读接口、远程发送/回复、远程推送管理四个高频独立开关；低频操作放在「更多」及「高级设置」，普通屏幕目标无需滚动。
- 开机启动与守护进程保留于高级设置；高级设置移除重复消息推送和检查更新入口、没有实际作用的启动后最小化选项。旧配置字段不删除。右键托盘常用入口保留，其他动作归入快捷操作。
- 现有配对、写入确认、推送和读取接口语义不变；小屏幕/高缩放仍提供滚动兜底，真实 Windows 显示待验收。
