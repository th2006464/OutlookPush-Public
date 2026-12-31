# 技术设计

## 运行架构
- C# 7.3、.NET Framework 4.8、Windows Forms / WinExe，AnyCPU；普通用户权限。
- Outlook COM/PIA：已有 MAPI 会话、默认文件夹；STA 线程监听 ItemAdd，查询和回复回到同一 STA。NoPIA 将互操作类型嵌入单 EXE。
- PushPlus：独立异步 HTTPS 请求、TLS 1.2、10 秒超时，最多三次尝试（退避 3/6 秒）；暂停取消请求与重试。通知由外部 PushPlus 服务处理。
- 本地配置：DataContract JSON、原子写入、损坏备份；DPAPI CurrentUser 保护 PushPlus Token；EntryID 内存与跨重启去重。仅默认 Inbox 根目录触发通知，不递归。
- 守护：托盘单实例 Mutex、30 秒守护、自愈、Windows 电源事件和 Outlook 重连。公开版实例、开机启动键、数据目录独立。
- 邮件 API：TcpListener/SslStream/TLS 1.2，确切来源 IPv4 和客户端证书 SHA-256 指纹校验；由读取客户端验证临时服务器 RSA 证书指纹。有限 HTTP 路由、严格参数和大小限制；Outlook STA 访问。详见 [AI 接入指南](AI-INTEGRATION.md)。
- 回复：默认关闭。临时预览 ID、30 分钟有效；原生 ReplyAll/Reply，默认只保留自有签名文字和批准的新正文，不复制历史邮件。按需原生引用时才验证内嵌图像；发送前重新核验实际目标、内容及签名。防重记录先落盘再执行 Outlook Send；不确定结果禁止自动重试。
- 更新：公开 GitHub API 用于主动检查版本，不读取浏览器凭据，不联网自动安装。高级本地升级可将已验证的版本化 EXE 和对应 manifest 置于 D:\OutlookPush-Public-Updates，将 manifest 保存为 current.manifest；用户确认后，独立 helper 等待托盘/守护退出、原子替换、备份与重启。manifest 文件字段要求 OutlookPush-<version>.exe，Release 的 OutlookPush.exe 核验后的副本需要命名一致。公开版独立 RSA 签名验证根和 SHA256，以免接受其他版本签名包；没有 D 盘或签名包时手工更新。签名不是 Windows Authenticode 代码签名。
- 发布：tools/sign_update.py 仅本地签名，不联网或远程写入。源码只有公开验证密钥；签名私钥留在维护设备之外的安全位置。

## 测试与局限
.NET 8 合同测试使用合成数据、临时证书和模拟 Outlook 回调，覆盖配对、TLS、参数、逐封回复、防重、附件/图片、签名更新和推送开关。Windows 目标框架构建与合成测试不替代目标 Windows 的 COM 和安全软件验收。

## 目录
- OutlookPush/Configuration：设置、DPAPI、通知开关。
- OutlookPush/Outlook：监控与消息模型。
- OutlookPush/MailApi：配对、TLS、查询、回复、格式。
- OutlookPush/Services：日志、去重、自启、签名、更新事务。
- OutlookPush/UI：托盘、WinForms 设置。
- tools/dot_reader.py：通用 Python HTTPS 客户端；tools/sign_update.py：本地发布签名。
- tests/Contract：协议和行为合约测试。

## 首次配对（v1.0.20）

首次启用时临时监听选定的私有 IPv4。未配对连接通过双向 TLS 证明客户端证书私钥持有，且只能提交严格的 POST /v1/pair；一次性随机码限时、限次且成功申请后消费。本机 STA 窗口显示真实连接来源 IP 及证书指纹，由操作人确定授权，服务器在授权返回且未超时后原子保存配置，保存成功才允许邮箱路由。无状态写入权限或远程推送管理不会自动开启。
