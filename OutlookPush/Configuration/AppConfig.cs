using System;
using System.Runtime.Serialization;

namespace OutlookPush.Configuration
{
    /// <summary>
    /// 本地配置。序列化到 %APPDATA%\OutlookPush\config.json。
    /// PushPlusToken 在落盘时用 DPAPI 加密（见 TokenProtector）：
    /// 明文只存在于内存中，绝不写进配置文件、绝不写进日志。
    /// 仓库里不应出现任何真实 Token —— 配置密文即使外泄也只在当前机器上可解。
    /// </summary>
    [DataContract]
    public sealed class AppConfig
    {
        /// <summary>
        /// 运行期使用的明文 Token。仅存在于内存中，永不落盘、永不写日志。
        /// 落盘形式见 <see cref="PushPlusTokenWire"/>，由 DPAPI 加密。
        /// </summary>
        [IgnoreDataMember]
        public string PushPlusToken { get; set; }

        /// <summary>
        /// 磁盘上的表示。序列化前由 <see cref="TokenProtector"/> 加密成 "DPAPI:..." ，
        /// 反序列化后立刻解密回 <see cref="PushPlusToken"/> 并清空自身。
        /// 读取旧版明文配置时自动兼容，下次保存即升级为密文。
        /// </summary>
        [DataMember(Name = "PushPlusToken")]
        private string PushPlusTokenWire { get; set; }

        [OnSerializing]
        private void OnSerializing(StreamingContext context)
        {
            PushPlusTokenWire = TokenProtector.Protect(PushPlusToken);
        }

        [OnSerialized]
        private void OnSerialized(StreamingContext context)
        {
            PushPlusTokenWire = null;
        }

        [OnDeserialized]
        private void OnDeserialized(StreamingContext context)
        {
            PushPlusToken = TokenProtector.Unprotect(PushPlusTokenWire);
            PushPlusTokenWire = null;
        }

        [DataMember(Name = "ShowSender")]
        public bool ShowSender { get; set; }

        /// <summary>推送内容是否包含收件人（默认 true）。</summary>
        [DataMember(Name = "ShowTo")]
        public bool ShowTo { get; set; }

        /// <summary>推送内容是否包含抄送人（默认 true）。</summary>
        [DataMember(Name = "ShowCc")]
        public bool ShowCc { get; set; }

        [DataMember(Name = "ShowSubject")]
        public bool ShowSubject { get; set; }

        [DataMember(Name = "ShowPreview")]
        public bool ShowPreview { get; set; }

        [DataMember(Name = "PreviewLength")]
        public int PreviewLength { get; set; }

        [DataMember(Name = "AutoStart")]
        public bool AutoStart { get; set; }

        [DataMember(Name = "StartMinimized")]
        public bool StartMinimized { get; set; }

        [DataMember(Name = "SaveLog")]
        public bool SaveLog { get; set; }

        [DataMember(Name = "LogRetentionDays")]
        public int LogRetentionDays { get; set; }

        /// <summary>Outlook 未运行时是否由本程序拉起（默认 false，避免开机自动打开 Outlook）。</summary>
        [DataMember(Name = "LaunchOutlookIfNotRunning")]
        public bool LaunchOutlookIfNotRunning { get; set; }

        /// <summary>启动/重连后向前补查的分钟数。</summary>
        [DataMember(Name = "CatchUpMinutes")]
        public int CatchUpMinutes { get; set; }

        /// <summary>断线后重连间隔（秒）。</summary>
        [DataMember(Name = "ReconnectSeconds")]
        public int ReconnectSeconds { get; set; }

        /// <summary>PushPlus 群组编码（可选，留空则推送到默认通道）。</summary>
        [DataMember(Name = "TopicCode")]
        public string TopicCode { get; set; }

        /// <summary>
        /// 是否启用守护进程（崩溃自重启 + 30 秒级拉起）。默认 true；
        /// 旧配置文件中没有该字段时也视为 true（用可空 backing 区分「未设置」与「显式 false」）。
        /// </summary>
        private bool? _guardEnabled;

        [IgnoreDataMember]
        public bool GuardEnabled
        {
            get { return _guardEnabled ?? true; }
            set { _guardEnabled = value; }
        }

        [DataMember(Name = "GuardEnabled", EmitDefaultValue = false)]
        private bool? GuardEnabledWire
        {
            get { return _guardEnabled; }
            set { _guardEnabled = value; }
        }

        // As with GuardEnabled, missing fields in old configs must preserve
        // the previous behavior; an explicit false must round-trip.
        private bool? _pushEnabled;

        [IgnoreDataMember]
        public bool PushEnabled
        {
            get { return _pushEnabled ?? true; }
            set { _pushEnabled = value; }
        }

        [DataMember(Name = "PushEnabled", EmitDefaultValue = false)]
        private bool? PushEnabledWire
        {
            get { return _pushEnabled; }
            set { _pushEnabled = value; }
        }

        // A persisted, UTC delivery boundary prevents catch-up on reconnect
        // or restart from notifying about messages that arrived while paused.
        [DataMember(Name = "PushResumeUtc", EmitDefaultValue = false)]
        public DateTime? PushResumeUtc { get; private set; }

        internal void PreservePushBoundary(AppConfig previous, DateTime utcNow)
        {
            PushResumeUtc = previous.PushResumeUtc;
            if (PushEnabled && !previous.PushEnabled)
                PushResumeUtc = utcNow.ToUniversalTime();
        }

        internal bool IsAfterPushResume(DateTime receivedTime)
        {
            return !PushResumeUtc.HasValue ||
                receivedTime.ToUniversalTime() > PushResumeUtc.Value.ToUniversalTime();
        }

        public static AppConfig CreateDefault()
        {
            return new AppConfig
            {
                PushPlusToken = string.Empty,
                ShowSender = true,
                ShowTo = true,
                ShowCc = true,
                ShowSubject = true,
                ShowPreview = true,
                PreviewLength = 300,
                AutoStart = false,
                StartMinimized = true,
                SaveLog = true,
                LogRetentionDays = 7,
                LaunchOutlookIfNotRunning = false,
                CatchUpMinutes = 10,
                ReconnectSeconds = 30,
                TopicCode = string.Empty,
                GuardEnabled = true,
                PushEnabled = true
            };
        }

        /// <summary>把越界/非法值拉回安全范围，保证读取端不需要到处判空校验。</summary>
        public void Normalize()
        {
            PushPlusToken = (PushPlusToken ?? string.Empty).Trim();
            TopicCode = (TopicCode ?? string.Empty).Trim();

            if (PreviewLength < 0) PreviewLength = 0;
            if (PreviewLength > 2000) PreviewLength = 2000;

            if (LogRetentionDays < 1) LogRetentionDays = 1;
            if (LogRetentionDays > 90) LogRetentionDays = 90;

            if (CatchUpMinutes < 1) CatchUpMinutes = 1;
            if (CatchUpMinutes > 1440) CatchUpMinutes = 1440;

            if (ReconnectSeconds < 10) ReconnectSeconds = 10;
            if (ReconnectSeconds > 600) ReconnectSeconds = 600;
        }

        public bool HasToken
        {
            get { return !string.IsNullOrWhiteSpace(PushPlusToken); }
        }

        public AppConfig Clone()
        {
            return (AppConfig)MemberwiseClone();
        }

        public void CopyFrom(AppConfig other)
        {
            if (other == null) return;
            PushPlusToken = other.PushPlusToken;
            ShowSender = other.ShowSender;
            ShowTo = other.ShowTo;
            ShowCc = other.ShowCc;
            ShowSubject = other.ShowSubject;
            ShowPreview = other.ShowPreview;
            PreviewLength = other.PreviewLength;
            AutoStart = other.AutoStart;
            StartMinimized = other.StartMinimized;
            SaveLog = other.SaveLog;
            LogRetentionDays = other.LogRetentionDays;
            LaunchOutlookIfNotRunning = other.LaunchOutlookIfNotRunning;
            CatchUpMinutes = other.CatchUpMinutes;
            ReconnectSeconds = other.ReconnectSeconds;
            TopicCode = other.TopicCode;
            GuardEnabled = other.GuardEnabled;
            PushEnabled = other.PushEnabled;
            PushResumeUtc = other.PushResumeUtc;
        }
    }
}
