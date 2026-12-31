using System;
using System.IO;
using System.Text;

namespace OutlookPush.Services
{
    /// <summary>
    /// 极简日志：按日期滚动、限制保留天数、写入失败静默降级。
    /// 绝不记录 PushPlus Token，默认也不记录完整邮件正文。
    /// </summary>
    public static class LogService
    {
        private static readonly object SyncRoot = new object();
        private static string _logDir;
        private static bool _enabled = true;
        private static int _retentionDays = 7;
        private static DateTime _lastPurgeDate = DateTime.MinValue;
        private static bool _warnedUnwritable;

        public static void Configure(bool enabled, int retentionDays, string logDir)
        {
            lock (SyncRoot)
            {
                _enabled = enabled;
                _retentionDays = retentionDays < 1 ? 1 : retentionDays;
                _logDir = string.IsNullOrWhiteSpace(logDir)
                    ? Path.Combine(Path.GetTempPath(), "OutlookPush-Public")
                    : logDir;
                _warnedUnwritable = false;
            }
        }

        public static void Info(string message) { Write("INFO", message, null); }
        public static void Warn(string message) { Write("WARN", message, null); }
        public static void Error(string message) { Write("ERROR", message, null); }
        public static void Error(string message, Exception ex) { Write("ERROR", message, ex); }

        private static void Write(string level, string message, Exception ex)
        {
            if (!_enabled) return;
            if (string.IsNullOrEmpty(message) && ex == null) return;

            var sb = new StringBuilder(128);
            sb.Append(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
            sb.Append(" [").Append(level).Append("] ");
            sb.Append(message ?? string.Empty);

            if (ex != null)
            {
                sb.Append(" | ").Append(ex.GetType().Name).Append(": ").Append(ex.Message);
                var com = ex as System.Runtime.InteropServices.COMException;
                if (com != null) sb.Append(" (0x").Append(com.ErrorCode.ToString("X8")).Append(')');
            }

            string line = sb.ToString();

            lock (SyncRoot)
            {
                if (!_enabled) return;
                try
                {
                    string dir = _logDir;
                    if (string.IsNullOrEmpty(dir)) return;

                    Directory.CreateDirectory(dir);
                    string file = Path.Combine(dir, DateTime.Now.ToString("yyyy-MM-dd") + ".log");
                    File.AppendAllText(file, line + Environment.NewLine, new UTF8Encoding(false));

                    MaybePurge(dir);
                    _warnedUnwritable = false;
                }
                catch (Exception writeEx)
                {
                    // 日志目录不可写：只提示一次，之后彻底静默，绝不影响主流程
                    if (!_warnedUnwritable)
                    {
                        _warnedUnwritable = true;
                        try
                        {
                            System.Diagnostics.Debug.WriteLine("日志写入失败，已禁用日志：" + writeEx.Message);
                        }
                        catch
                        {
                        }
                    }
                }
            }
        }

        private static void MaybePurge(string dir)
        {
            DateTime today = DateTime.Today;
            if (_lastPurgeDate == today) return;
            _lastPurgeDate = today;

            try
            {
                var cutoff = today.AddDays(-_retentionDays);
                foreach (var f in Directory.GetFiles(dir, "????-??-??.log"))
                {
                    try
                    {
                        string name = Path.GetFileNameWithoutExtension(f);
                        DateTime d;
                        if (DateTime.TryParseExact(name, "yyyy-MM-dd",
                                System.Globalization.CultureInfo.InvariantCulture,
                                System.Globalization.DateTimeStyles.None, out d))
                        {
                            if (d < cutoff) File.Delete(f);
                        }
                    }
                    catch
                    {
                        // 单个文件删不掉不影响其它文件
                    }
                }
            }
            catch
            {
            }
        }

        public static string CurrentLogDir { get { return _logDir; } }
    }
}
