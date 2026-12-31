using System;
using System.IO;
using System.Net.Http;
using System.Net;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using OutlookPush.Services;

namespace OutlookPush.Push
{
    public sealed class PushResult
    {
        public bool Success { get; private set; }
        public string Message { get; private set; }

        private PushResult(bool success, string message)
        {
            Success = success;
            Message = message ?? string.Empty;
        }

        public static readonly PushResult Ok = new PushResult(true, "success");

        public static PushResult Fail(string message)
        {
            return new PushResult(false, message);
        }
    }

    [DataContract]
    internal sealed class PushPlusRequest
    {
        [DataMember(Name = "token", EmitDefaultValue = false)]
        public string token { get; set; }

        [DataMember(Name = "title", EmitDefaultValue = false)]
        public string title { get; set; }

        [DataMember(Name = "content", EmitDefaultValue = false)]
        public string content { get; set; }

        [DataMember(Name = "template", EmitDefaultValue = false)]
        public string template { get; set; }

        [DataMember(Name = "topic", EmitDefaultValue = false)]
        public string topic { get; set; }
    }

    [DataContract]
    internal sealed class PushPlusResponse
    {
        [DataMember(Name = "code")]
        public int code { get; set; }

        [DataMember(Name = "msg")]
        public string msg { get; set; }
    }

    /// <summary>
    /// PushPlus 推送客户端。
    /// 强制 HTTPS、10 秒超时、最多 3 次尝试（1 次 + 2 次重试，带退避间隔）、
    /// 全程异步，绝不阻塞 Outlook COM 事件线程。
    /// Token 只存在于内存与本地配置文件中，不写入日志。
    /// </summary>
    public sealed class PushPlusClient : IDisposable
    {
        public const string Endpoint = "https://www.pushplus.plus/send";

        private const int TimeoutSeconds = 10;
        private const int MaxAttempts = 3;

        private readonly HttpClient _http;

        public PushPlusClient()
        {
            // .NET Framework 4.8 默认协议可能不含 TLS1.2，PushPlus 需要 TLS1.2+
            try { ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; }
            catch { }

            try { ServicePointManager.DefaultConnectionLimit = 4; }
            catch { }

            var handler = new HttpClientHandler();
            handler.AllowAutoRedirect = true;
            handler.MaxAutomaticRedirections = 3;

            _http = new HttpClient(handler);
            _http.Timeout = TimeSpan.FromSeconds(TimeoutSeconds);
            _http.DefaultRequestHeaders.ExpectContinue = false;
            _http.DefaultRequestHeaders.UserAgent.ParseAdd("OutlookPush/1.0");
        }

        public Task<PushResult> SendAsync(string token, string title, string content)
        {
            return SendAsync(token, title, content, null, CancellationToken.None);
        }

        public async Task<PushResult> SendAsync(string token, string title, string content,
            string topic, CancellationToken cancellationToken)
        {
            if (cancellationToken.IsCancellationRequested)
                return PushResult.Fail("推送已取消");

            if (string.IsNullOrWhiteSpace(token))
                return PushResult.Fail("PushPlus Token 未配置");

            if (string.IsNullOrWhiteSpace(content))
                return PushResult.Fail("推送内容为空");

            var request = new PushPlusRequest
            {
                token = token,
                title = Truncate(title, 100),
                content = content,
                template = "html",
                topic = string.IsNullOrWhiteSpace(topic) ? null : topic.Trim()
            };

            string json;
            try { json = Serialize(request); }
            catch (Exception ex)
            {
                return PushResult.Fail("构造请求失败：" + ex.Message);
            }

            string lastError = "未知错误";

            for (int attempt = 1; attempt <= MaxAttempts; attempt++)
            {
                if (cancellationToken.IsCancellationRequested) return PushResult.Fail("推送已取消");
                if (attempt > 1)
                {
                    // 退避重试：3s、6s。禁止无限重试。
                    int delayMs = 3000 * (attempt - 1);
                    LogService.Warn("PushPlus 第 " + attempt + " 次尝试，等待 " + (delayMs / 1000) + "s（上次失败：" + lastError + "）");
                    try { await Task.Delay(delayMs, cancellationToken).ConfigureAwait(false); }
                    catch (TaskCanceledException) { return PushResult.Fail("推送已取消"); }
                }

                if (cancellationToken.IsCancellationRequested) return PushResult.Fail("推送已取消");
                try
                {
                    using (var body = new StringContent(json, Encoding.UTF8, "application/json"))
                    using (var response = await _http.PostAsync(Endpoint, body, cancellationToken).ConfigureAwait(false))
                    {
                        string responseText = await response.Content.ReadAsStringAsync().ConfigureAwait(false);

                        if (!response.IsSuccessStatusCode)
                        {
                            // HTTP 层失败可能是暂时的，值得重试
                            lastError = "HTTP " + (int)response.StatusCode;
                            continue;
                        }

                        var parsed = TryParse(responseText);
                        if (parsed == null)
                        {
                            return PushResult.Fail("无法解析 PushPlus 响应：" + Truncate(responseText, 120));
                        }

                        if (parsed.code == 200)
                            return PushResult.Ok;

                        // API 明确返回失败（如 Token 错误），重试没有意义
                        return PushResult.Fail("PushPlus 返回 code=" + parsed.code + " " + (parsed.msg ?? ""));
                    }
                }
                catch (TaskCanceledException)
                {
                    if (cancellationToken.IsCancellationRequested) return PushResult.Fail("推送已取消");
                    lastError = "请求超时（" + TimeoutSeconds + "s）";
                }
                catch (HttpRequestException ex)
                {
                    lastError = "网络异常：" + ex.Message;
                }
                catch (WebException ex)
                {
                    lastError = "网络异常：" + ex.Message;
                }
                catch (IOException ex)
                {
                    lastError = "网络异常：" + ex.Message;
                }
                catch (Exception ex)
                {
                    return PushResult.Fail("推送异常：" + ex.Message);
                }
            }

            return PushResult.Fail(lastError + "（已重试 " + (MaxAttempts - 1) + " 次）");
        }

        private static PushPlusResponse TryParse(string text)
        {
            try
            {
                var serializer = new DataContractJsonSerializer(typeof(PushPlusResponse));
                using (var ms = new MemoryStream(Encoding.UTF8.GetBytes(text)))
                {
                    return serializer.ReadObject(ms) as PushPlusResponse;
                }
            }
            catch
            {
                // 兜底：只从文本里抠 code，避免 data 字段类型变化导致整体解析失败
                try
                {
                    int idx = text.IndexOf("\"code\"", StringComparison.Ordinal);
                    if (idx < 0) return null;
                    int colon = text.IndexOf(':', idx);
                    if (colon < 0) return null;

                    int start = colon + 1;
                    int end = start;
                    while (end < text.Length && char.IsDigit(text[end])) end++;
                    if (end == start) return null;

                    return new PushPlusResponse
                    {
                        code = int.Parse(text.Substring(start, end - start)),
                        msg = string.Empty
                    };
                }
                catch
                {
                    return null;
                }
            }
        }

        private static string Serialize<T>(T obj)
        {
            var serializer = new DataContractJsonSerializer(typeof(T));
            using (var ms = new MemoryStream())
            {
                serializer.WriteObject(ms, obj);
                return Encoding.UTF8.GetString(ms.ToArray());
            }
        }

        private static string Truncate(string text, int max)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text.Length <= max ? text : text.Substring(0, max);
        }

        #region 内容构造

        /// <summary>构造推送正文（HTML 模板）。所有邮件内容都做 HTML 转义，避免注入与错乱。</summary>
        public static string BuildContent(Outlook.MailInfo mail, Configuration.AppConfig config)
        {
            var sb = new StringBuilder(512);
            sb.Append("📧 Outlook 新邮件<br><br>");

            if (config.ShowSender)
                sb.Append("发件人：").Append(HtmlEncode(mail.DisplaySender)).Append("<br>");

            if (config.ShowTo && !string.IsNullOrEmpty(mail.ToDisplay))
                sb.Append("收件人：").Append(HtmlEncode(mail.ToDisplay)).Append("<br>");

            if (config.ShowCc && !string.IsNullOrEmpty(mail.CcDisplay))
                sb.Append("抄送：").Append(HtmlEncode(mail.CcDisplay)).Append("<br>");

            if (config.ShowSubject)
                sb.Append("主题：").Append(HtmlEncode(mail.Subject)).Append("<br>");

            sb.Append("时间：").Append(HtmlEncode(mail.ReceivedTime.ToString("yyyy-MM-dd HH:mm"))).Append("<br>");

            if (config.ShowPreview && !string.IsNullOrEmpty(mail.BodyPreview))
            {
                sb.Append("<br>正文：<br>").Append(HtmlEncode(mail.BodyPreview));
            }

            return sb.ToString();
        }

        public static string BuildTitle(Outlook.MailInfo mail, Configuration.AppConfig config)
        {
            if (config != null && config.ShowSubject && !string.IsNullOrEmpty(mail.Subject))
            {
                var s = mail.Subject.Replace('\r', ' ').Replace('\n', ' ').Trim();
                if (s.Length > 60) s = s.Substring(0, 60) + "…";
                if (s.Length > 0) return s;
            }
            return "Outlook 新邮件";
        }

        /// <summary>最小实现的 HTML 转义，避免为 System.Web 引入额外依赖。</summary>
        public static string HtmlEncode(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;

            var sb = new StringBuilder(text.Length + 16);
            foreach (char c in text)
            {
                switch (c)
                {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    case '\'': sb.Append("&#39;"); break;
                    default: sb.Append(c); break;
                }
            }
            return sb.ToString();
        }

        #endregion

        public void Dispose()
        {
            try { _http.Dispose(); } catch { }
        }
    }
}
