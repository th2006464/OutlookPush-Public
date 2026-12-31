# 新邮件接口

复用已有配对 mTLS 和用户主动启用的「远程邮件发送 / 回复」权限。健康接口 composeAvailable 表示支持功能，replyEnabled 表示当前权限。独立 POST 路由 /v1/compose/prepare（表单 to、可选 cc、subject、body）和 /v1/compose/send（仅 draftId）。收件人以分号分隔，必须明确 SMTP 地址，不支持 BCC、组成员展开、附件、任意 HTML 或其他邮件头。

新邮件默认发件账号必须唯一对应 Outlook 默认收件箱存储；Outlook 实际解析的地址必须与请求相同，不允许静默重定向。预览包含完整实际 from/to/cc/subject、正文、加粗渲染结果。新建邮件不自动添加签名（不从任何原邮件获取）；若需要，用户应确认包含签名的正文。预览有效期 30 分钟，确认后才能提交，重新核对原预览和实际发件账号、地址、主题、正文，拒绝附件或 BCC。持久防重绑定实际发件账号、收件/抄送、主题及可见正文；结果未知不要重试，先查看已发送邮件。

    python3 tools/dot_reader.py --host YOUR_PAIRED_HOST --server-pin PIN --prepare-new --to "recipient@example.invalid" --cc "team@example.invalid" --subject "Subject" --reply-file -
    python3 tools/dot_reader.py --host YOUR_PAIRED_HOST --server-pin PIN --send-new APPROVED_DRAFT_ID --confirm-approved

第二条命令仅在用户对准确收件人、抄送、主题、正文和签名明确确认后执行。真实 Windows Outlook COM 行为需要用户授权实机验证，合成测试不发送真实邮件。
