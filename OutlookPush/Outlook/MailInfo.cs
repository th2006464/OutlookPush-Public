using System;
using System.Text;
using OL = Microsoft.Office.Interop.Outlook;

namespace OutlookPush.Outlook
{
    /// <summary>
    /// 从 COM 对象中提取出来的纯数据快照。
    /// 关键点：COM 事件线程上必须尽快把 MailItem 转成这个 POCO 并释放 COM 引用，
    /// 后续所有处理都不再触碰 Outlook COM 对象。
    /// </summary>
    public sealed class MailInfo
    {
        public string EntryId { get; set; }
        public string Subject { get; set; }
        public string SenderName { get; set; }
        public string SenderAddress { get; set; }
        public DateTime ReceivedTime { get; set; }
        public string BodyPreview { get; set; }

        /// <summary>收件人（To）展示串（「名称 &lt;邮箱&gt;; …」），无收件人时为空。</summary>
        public string ToDisplay { get; set; }

        /// <summary>抄送收件人展示串（「名称 &lt;邮箱&gt;; …」），无抄送时为空。</summary>
        public string CcDisplay { get; set; }

        public MailInfo()
        {
            EntryId = string.Empty;
            Subject = string.Empty;
            SenderName = string.Empty;
            SenderAddress = string.Empty;
            BodyPreview = string.Empty;
            ToDisplay = string.Empty;
            CcDisplay = string.Empty;
        }

        /// <summary>展示用的发件人：有邮箱就拼成「名称 &lt;邮箱&gt;」，否则只显示名称。</summary>
        public string DisplaySender
        {
            get
            {
                var name = (SenderName ?? string.Empty).Trim();
                var addr = (SenderAddress ?? string.Empty).Trim();

                if (name.Length > 0 && addr.Length > 0)
                {
                    if (string.Equals(name, addr, StringComparison.OrdinalIgnoreCase)) return addr;
                    return name + " <" + addr + ">";
                }
                if (addr.Length > 0) return addr;
                if (name.Length > 0) return name;
                return "(未知发件人)";
            }
        }
    }

    /// <summary>
    /// MailItem -> MailInfo 的读取器。
    /// 每一个属性都单独 try：Outlook 对象在断线/权限受限时个别属性可能抛异常，
    /// 单封邮件读取失败绝不能影响整体流程。
    /// </summary>
    public static class MailReader
    {
        // MAPI 属性标记：用 PropertyAccessor 读取可绕过 Outlook 对象模型保护（不弹安全警告）
        private const string PR_SENDER_SMTP_ADDRESS =
            "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";

        private const string PR_SENT_REPRESENTING_SMTP_ADDRESS =
            "http://schemas.microsoft.com/mapi/proptag/0x5D02001F";

        private const string PR_RECIPIENT_SMTP_ADDRESS =
            "http://schemas.microsoft.com/mapi/proptag/0x39FE001F";

        private const int MaxSubjectLength = 500;
        private const int MaxRecipientsPerField = 10;

        public static MailInfo Read(OL.MailItem mail, Configuration.AppConfig config)
        {
            if (mail == null) return null;

            var info = new MailInfo();

            try { info.EntryId = mail.EntryID ?? string.Empty; }
            catch { info.EntryId = string.Empty; }

            try { info.ReceivedTime = mail.ReceivedTime; }
            catch { info.ReceivedTime = DateTime.Now; }

            try
            {
                var subject = mail.Subject;
                info.Subject = string.IsNullOrEmpty(subject) ? "(无主题)" : subject;
            }
            catch { info.Subject = "(无主题)"; }

            if (info.Subject.Length > MaxSubjectLength)
                info.Subject = info.Subject.Substring(0, MaxSubjectLength) + "…";

            try { info.SenderName = mail.SenderName ?? string.Empty; }
            catch { info.SenderName = string.Empty; }

            info.SenderAddress = ReadSenderSmtpAddress(mail);

            string toDisplay;
            string ccDisplay;
            try { ReadRecipientDisplay(mail, out toDisplay, out ccDisplay); }
            catch
            {
                toDisplay = string.Empty;
                ccDisplay = string.Empty;
            }
            info.ToDisplay = toDisplay;
            info.CcDisplay = ccDisplay;

            bool needPreview = config == null || config.ShowPreview;
            if (needPreview)
            {
                int maxLen = config == null ? 300 : config.PreviewLength;
                if (maxLen > 0)
                {
                    try
                    {
                        string body = mail.Body;
                        body = StripExternalBanner(body);
                        info.BodyPreview = MakePreview(body, maxLen);
                    }
                    catch
                    {
                        info.BodyPreview = string.Empty;
                    }
                }
            }

            return info;
        }

        /// <summary>
        /// 读取收件人（To）与抄送（CC）列表，各字段最多取 <see cref="MaxRecipientsPerField"/> 个。
        /// 一次遍历同时分类，减少对 COM Recipients 集合的往返；
        /// 逐个收件人独立容错：单个解析失败不影响其余。
        /// </summary>
        private static void ReadRecipientDisplay(OL.MailItem mail, out string toDisplay, out string ccDisplay)
        {
            OL.Recipients recipients = null;
            var toParts = new System.Collections.Generic.List<string>();
            var ccParts = new System.Collections.Generic.List<string>();

            try
            {
                recipients = mail.Recipients;
                if (recipients != null)
                {
                    for (int i = 1; i <= recipients.Count; i++)
                    {
                        if (toParts.Count >= MaxRecipientsPerField && ccParts.Count >= MaxRecipientsPerField)
                            break;

                        OL.Recipient r = null;
                        try
                        {
                            r = recipients[i];
                            if (r == null) continue;

                            // olTo = 1，olCC = 2；BCC 在已收邮件中通常不可见，直接归入「无」
                            int type = 0;
                            try { type = (int)r.Type; }
                            catch { }

                            if (type != (int)OL.OlMailRecipientType.olTo &&
                                type != (int)OL.OlMailRecipientType.olCC) continue;

                            var parts = type == (int)OL.OlMailRecipientType.olTo ? toParts : ccParts;
                            if (parts.Count >= MaxRecipientsPerField) continue;

                            string name = null;
                            try { name = r.Name; }
                            catch { }

                            string addr = null;
                            try
                            {
                                var entry = r.AddressEntry;
                                if (entry != null)
                                {
                                    try
                                    {
                                        var v = entry.PropertyAccessor.GetProperty(PR_RECIPIENT_SMTP_ADDRESS);
                                        addr = v as string;
                                    }
                                    catch { }
                                    ReleaseCom(entry);
                                }
                            }
                            catch { }

                            if (!IsEmail(addr))
                            {
                                try { addr = r.Address; }
                                catch { }
                            }

                            var disp = BuildDisplay(name, addr);
                            if (disp.Length > 0) parts.Add(disp);
                        }
                        finally
                        {
                            ReleaseCom(r);
                        }
                    }
                }
            }
            finally
            {
                ReleaseCom(recipients);
            }

            toDisplay = string.Join("; ", toParts);
            ccDisplay = string.Join("; ", ccParts);
        }

        private static string BuildDisplay(string name, string addr)
        {
            name = (name ?? string.Empty).Trim();
            addr = (addr ?? string.Empty).Trim();

            if (name.Length > 0 && addr.Length > 0)
            {
                if (string.Equals(name, addr, StringComparison.OrdinalIgnoreCase)) return addr;
                return name + " <" + addr + ">";
            }
            if (addr.Length > 0) return addr;
            if (name.Length > 0) return name;
            return string.Empty;
        }

        private static void ReleaseCom(object o)
        {
            if (o == null) return;
            try
            {
                if (System.Runtime.InteropServices.Marshal.IsComObject(o))
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(o);
            }
            catch
            {
            }
        }

        // 企业外发邮件警示横幅关键词（命中任一即视为横幅行，从摘要中剔除）。
        // 大小写不敏感、按整行匹配。
        private static readonly string[] BannerMarkers =
        {
            "WASPADA",
            "PESAN INI DARI LUAR PERUSAHAAN",
            "EXTERNAL SENDER",
            "THIS MESSAGE IS FROM AN EXTERNAL",
            "CAUTION:"
        };

        /// <summary>
        /// 去掉企业外发警示横幅（如 WASPADA/CAUTION/EXTERNAL SENDER 整行），
        /// 避免推送摘要被固定横幅占满。默认启用，无配置项。
        /// </summary>
        public static string StripExternalBanner(string body)
        {
            if (string.IsNullOrEmpty(body)) return body;

            var lines = body.Split('\n');
            var sb = new StringBuilder(body.Length);

            for (int i = 0; i < lines.Length; i++)
            {
                var line = lines[i].Trim();

                if (line.Length > 0)
                {
                    bool isBanner = false;
                    foreach (var marker in BannerMarkers)
                    {
                        if (line.IndexOf(marker, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            isBanner = true;
                            break;
                        }
                    }
                    if (isBanner) continue;
                }

                if (sb.Length > 0) sb.Append('\n');
                sb.Append(lines[i]);
            }

            return sb.ToString();
        }

        /// <summary>
        /// 优先用 PropertyAccessor 读 MAPI 属性（不会触发 Outlook 的“某程序正在访问你的邮箱”安全提示），
        /// 失败再退回 SenderEmailAddress。
        /// </summary>
        private static string ReadSenderSmtpAddress(OL.MailItem mail)
        {
            try
            {
                var pa = mail.PropertyAccessor;
                if (pa != null)
                {
                    object v = pa.GetProperty(PR_SENDER_SMTP_ADDRESS);
                    var s = v as string;
                    if (IsEmail(s)) return s;

                    v = pa.GetProperty(PR_SENT_REPRESENTING_SMTP_ADDRESS);
                    s = v as string;
                    if (IsEmail(s)) return s;
                }
            }
            catch
            {
                // Exchange 内部邮件可能没有这些属性，继续走下面的兜底
            }

            try
            {
                var s = mail.SenderEmailAddress;
                if (IsEmail(s)) return s;
            }
            catch
            {
            }

            return string.Empty;
        }

        private static bool IsEmail(string s)
        {
            return !string.IsNullOrEmpty(s) && s.IndexOf('@') > 0;
        }

        /// <summary>把正文压成单行摘要，去空白冗余，避免推送内容过长。</summary>
        public static string MakePreview(string body, int maxLength)
        {
            if (string.IsNullOrEmpty(body) || maxLength <= 0) return string.Empty;

            var sb = new StringBuilder(maxLength + 8);
            bool lastWasSpace = false;

            for (int i = 0; i < body.Length; i++)
            {
                char c = body[i];

                // 过滤掉控制字符，保留普通换行转空格
                if (c == '\r' || c == '\n' || c == '\t' || c == ' ')
                {
                    if (!lastWasSpace && sb.Length > 0)
                    {
                        sb.Append(' ');
                        lastWasSpace = true;
                    }
                    continue;
                }

                if (char.IsControl(c)) continue;

                sb.Append(c);
                lastWasSpace = false;

                if (sb.Length >= maxLength) break;
            }

            var text = sb.ToString().TrimEnd();
            if (body.Length > maxLength && text.Length > 0) text += "…";
            return text;
        }
    }
}
