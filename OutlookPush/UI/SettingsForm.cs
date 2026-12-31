using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;
using OutlookPush.Configuration;
using OutlookPush.Outlook;

namespace OutlookPush.UI
{
    /// <summary>
    /// 设置界面。全部用代码布局，不依赖设计器文件。
    /// 布局策略：值控件的水平位置按标题文字的实际渲染宽度动态计算（TextRenderer.MeasureText），
    /// 避免高 DPI 缩放下 AutoSize 标签与固定坐标错位导致文字重叠/被裁剪。
    /// 提示文字手动用 \n 分行（AutoSize 标签不会自动折行）。
    /// 保存后通过回调通知 MainContext 重新应用配置（日志开关、开机启动、监听参数等）。
    /// </summary>
    public sealed class SettingsForm : Form
    {
        private readonly AppConfig _config;
        private readonly OutlookMonitor _monitor;
        private readonly Func<DateTime> _lastMailTimeProvider;
        private readonly Action<AppConfig> _onSaved;
        private readonly Action _onTestPush;
        private readonly Action _onCheckUpdates;

        // PushPlus
        private CheckBox _chkPushEnabled;
        private TextBox _txtToken;
        private CheckBox _chkShowToken;
        private Button _btnTest;
        private CheckBox _chkSender;
        private CheckBox _chkTo;
        private CheckBox _chkCc;
        private CheckBox _chkSubject;
        private CheckBox _chkPreview;
        private NumericUpDown _numPreviewLen;

        // Outlook
        private Label _lblOutlookState;
        private Label _lblFolder;
        private Label _lblLastMail;
        private CheckBox _chkLaunchOutlook;
        private NumericUpDown _numCatchUp;
        private NumericUpDown _numReconnect;

        // 程序
        private CheckBox _chkAutoStart;
        private CheckBox _chkStartMinimized;
        private CheckBox _chkGuard;
        private CheckBox _chkSaveLog;
        private NumericUpDown _numLogDays;

        private readonly Timer _refreshTimer;

        public SettingsForm(AppConfig config, OutlookMonitor monitor,
            Func<DateTime> lastMailTimeProvider, Action<AppConfig> onSaved, Action onTestPush, Action onCheckUpdates)
        {
            _config = config ?? AppConfig.CreateDefault();
            _monitor = monitor;
            _lastMailTimeProvider = lastMailTimeProvider;
            _onSaved = onSaved;
            _onTestPush = onTestPush;
            _onCheckUpdates = onCheckUpdates;

            Text = "Outlook Push · 高级设置 v" + AppInfo.Version;
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MinimumSize = new Size(500, 360);
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            Font = new Font("Microsoft YaHei UI", 9f);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(640, 440);

            try
            {
                Icon = AppIcon.Load();
            }
            catch { }

            BuildUi();
            ApplyVisualStyle(this,ControlCenterPalette.Create());
            LoadFromConfig();
            RefreshOutlookStatus();

            _refreshTimer = new Timer();
            _refreshTimer.Interval = 2000;
            _refreshTimer.Tick += (s, e) => RefreshOutlookStatus();
            _refreshTimer.Start();
            Shown+=(s,e)=>{
                var area=Screen.FromControl(this).WorkingArea;
                var fit=new Size(Math.Min(Width,Math.Max(350,area.Width-30)),Math.Min(Height,Math.Max(350,area.Height-30)));
                if(Size!=fit){MinimumSize=new Size(Math.Min(MinimumSize.Width,fit.Width),Math.Min(MinimumSize.Height,fit.Height));Size=fit;}
            };
        }

        private void BuildUi()
        {
            // Real layout containers use the measured control sizes instead
            // of overlapping fixed X coordinates at non-default Windows DPI.
            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2,
                Padding = new Padding(12), Margin = Padding.Empty
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(root);

            var tabs = new TabControl { Dock = DockStyle.Fill, Margin = Padding.Empty };
            root.Controls.Add(tabs, 0, 0);
            tabs.TabPages.Add(BuildPushPlusTab());
            tabs.TabPages.Add(BuildOutlookTab());
            tabs.TabPages.Add(BuildProgramTab());

            var footer = new TableLayoutPanel
            {
                Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2, RowCount = 1, Margin = new Padding(0, 8, 0, 0),
                Padding = Padding.Empty
            };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            root.Controls.Add(footer, 0, 1);

            var left = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true, FlowDirection = FlowDirection.LeftToRight,
                Margin = Padding.Empty, Padding = Padding.Empty
            };
            footer.Controls.Add(left, 0, 0);

            var btnOpenDir = FooterButton("打开配置目录", 112, 10);
            btnOpenDir.Click += (s, e) => OpenFolder(ConfigManager.AppDataDir);
            left.Controls.Add(btnOpenDir);

            var updateButton = FooterButton("检查更新 / 升级", 132, 10);
            updateButton.Click += (s, e) => { if (_onCheckUpdates != null) _onCheckUpdates(); };
            left.Controls.Add(updateButton);

            var currentVersion = new Label
            {
                Text = "v" + AppInfo.Version, AutoSize = true, Margin = new Padding(2, 7, 0, 0)
            };
            left.Controls.Add(currentVersion);

            var right = new FlowLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Anchor = AnchorStyles.Right, WrapContents = false, FlowDirection = FlowDirection.LeftToRight,
                Margin = Padding.Empty, Padding = Padding.Empty
            };
            footer.Controls.Add(right, 1, 0);
            var btnSave = FooterButton("保存", 92, 10);
            btnSave.Click += OnSaveClick;
            right.Controls.Add(btnSave);

            var btnCancel = FooterButton("关闭", 92, 0);
            btnCancel.Click += (s, e) => Close();
            right.Controls.Add(btnCancel);

            AcceptButton = btnSave;
            CancelButton = btnCancel;
        }

        private static Button FooterButton(string text, int width, int rightMargin)
        {
            return new Button
            {
                Text = text, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(width, 30), Margin = new Padding(0, 0, rightMargin, 0)
            };
        }

        /// <summary>计算「标题：」列之后的值控件水平位置：标题实际宽度 + 间距。</summary>
        private int ValueX(string caption)
        {
            return TextRenderer.MeasureText(caption, Font).Width + 24;
        }

        #region Tab 1：PushPlus

        private TabPage BuildPushPlusTab()
        {
            var page = new TabPage("PushPlus") { AutoScroll = true };
            int y = 14;
            _chkPushEnabled = new CheckBox
            {
                Text = "启用消息推送", Location = new Point(12, y), AutoSize = true
            };
            _chkPushEnabled.CheckedChanged += (s, e) => RefreshPushControls();
            page.Controls.Add(_chkPushEnabled);
            int hintX = ValueX("启用消息推送") + 20;
            page.Controls.Add(Hint("关闭后仍可读取或回复邮件", hintX, y + 3));

            y += 34;
            int vx = ValueX("Token：");

            page.Controls.Add(Label("Token：", 12, y + 3));

            _txtToken = new TextBox
            {
                Location = new Point(vx, y),
                Size = new Size(380, 24),
                UseSystemPasswordChar = true,
                MaxLength = 200
            };
            page.Controls.Add(_txtToken);

            _chkShowToken = new CheckBox { Text = "显示", Location = new Point(vx + 388, y + 3), AutoSize = true };
            _chkShowToken.CheckedChanged += (s, e) => _txtToken.UseSystemPasswordChar = !_chkShowToken.Checked;
            page.Controls.Add(_chkShowToken);

            y += 36;
            _btnTest = new Button { Text = "测试推送", Location = new Point(vx, y), Size = new Size(100, 28), AutoSize = true };
            _btnTest.Click += OnTestPushClick;
            page.Controls.Add(_btnTest);

            y += 38;
            page.Controls.Add(Hint("还没有 Token？到 pushplus.plus 微信扫码登录即可免费获取。", 12, y));

            y += 26;
            // Two aligned columns leave room for the new master switch
            // without making the settings window larger.
            int rightX = Math.Max(260, ValueX("推送内容包含正文摘要") + 32);
            _chkSender = new CheckBox { Text = "推送内容包含发件人", Location = new Point(12, y), AutoSize = true };
            page.Controls.Add(_chkSender);

            _chkTo = new CheckBox { Text = "推送内容包含收件人", Location = new Point(rightX, y), AutoSize = true };
            page.Controls.Add(_chkTo);

            y += 28;
            _chkCc = new CheckBox { Text = "推送内容包含抄送人", Location = new Point(12, y), AutoSize = true };
            page.Controls.Add(_chkCc);

            _chkSubject = new CheckBox { Text = "推送内容包含主题", Location = new Point(rightX, y), AutoSize = true };
            page.Controls.Add(_chkSubject);

            y += 28;
            _chkPreview = new CheckBox { Text = "推送内容包含正文摘要", Location = new Point(12, y), AutoSize = true };
            page.Controls.Add(_chkPreview);

            y += 32;
            const string previewCaption = "摘要最大长度：";
            vx = ValueX(previewCaption);
            page.Controls.Add(Label(previewCaption, 12, y + 3));
            _numPreviewLen = new NumericUpDown
            {
                Location = new Point(vx, y),
                Size = new Size(80, 24),
                Minimum = 0,
                Maximum = 2000,
                Increment = 50
            };
            page.Controls.Add(_numPreviewLen);
            page.Controls.Add(Label("字符（建议 200~500，0 为不限制）", vx + 88, y + 3));

            y += 32;
            page.Controls.Add(Hint("重新启用后不会补推关闭期间的邮件。\n外部邮件警示横幅（WASPADA/CAUTION 等）已自动从摘要中过滤。", 12, y));

            return page;
        }

        #endregion

        #region Tab 2：Outlook

        private TabPage BuildOutlookTab()
        {
            var page = new TabPage("Outlook") { AutoScroll = true };
            int y = 18;

            int vx = ValueX("最后收到邮件："); // 三行状态共用最宽标题，保证值对齐

            page.Controls.Add(Label("连接状态：", 12, y + 3));
            _lblOutlookState = Label("—", vx, y + 3);
            page.Controls.Add(_lblOutlookState);

            y += 30;
            page.Controls.Add(Label("监控文件夹：", 12, y + 3));
            _lblFolder = Label("Inbox（仅根目录）", vx, y + 3);
            page.Controls.Add(_lblFolder);

            y += 30;
            page.Controls.Add(Label("最后收到邮件：", 12, y + 3));
            _lblLastMail = Label("—", vx, y + 3);
            page.Controls.Add(_lblLastMail);

            y += 36;
            var btnReconnect = new Button { Text = "重新连接 Outlook", Location = new Point(12, y), Size = new Size(150, 28), AutoSize = true };
            btnReconnect.Click += (s, e) =>
            {
                if (_monitor != null) _monitor.Reconnect();
                RefreshOutlookStatus();
            };
            page.Controls.Add(btnReconnect);

            y += 42;
            _chkLaunchOutlook = new CheckBox
            {
                Text = "Outlook 未运行时由本程序启动它",
                Location = new Point(12, y),
                AutoSize = true
            };
            page.Controls.Add(_chkLaunchOutlook);

            y += 32;
            const string catchUpCaption = "补查最近邮件：";
            vx = ValueX(catchUpCaption);
            page.Controls.Add(Label(catchUpCaption, 12, y + 3));
            _numCatchUp = new NumericUpDown
            {
                Location = new Point(vx, y), Size = new Size(70, 24),
                Minimum = 1, Maximum = 1440, Increment = 5
            };
            page.Controls.Add(_numCatchUp);
            page.Controls.Add(Label("分钟（启动/重连/唤醒时补偿）", vx + 78, y + 3));

            y += 34;
            const string reconnectCaption = "重连间隔：";
            vx = ValueX(reconnectCaption);
            page.Controls.Add(Label(reconnectCaption, 12, y + 3));
            _numReconnect = new NumericUpDown
            {
                Location = new Point(vx, y), Size = new Size(70, 24),
                Minimum = 10, Maximum = 600, Increment = 10
            };
            page.Controls.Add(_numReconnect);
            page.Controls.Add(Label("秒（Outlook 断线后的重试间隔）", vx + 78, y + 3));

            y += 36;
            page.Controls.Add(Hint(
                "说明：只监听 Inbox 根目录，通过 Outlook 规则投递到\n" +
                "Inbox 子文件夹的邮件不会触发推送。",
                12, y));

            return page;
        }

        #endregion

        #region Tab 3：程序

        private TabPage BuildProgramTab()
        {
            var page = new TabPage("程序") { AutoScroll = true };
            int y = 18;

            _chkAutoStart = new CheckBox { Text = "开机自动启动", Location = new Point(12, y), AutoSize = true };
            page.Controls.Add(_chkAutoStart);

            y += 28;
            _chkStartMinimized = new CheckBox { Text = "启动后最小化到系统托盘", Location = new Point(12, y), AutoSize = true };
            page.Controls.Add(_chkStartMinimized);

            y += 28;
            _chkGuard = new CheckBox
            {
                Text = "启用守护进程（崩溃后自动重启/拉起）",
                Location = new Point(12, y),
                AutoSize = true
            };
            page.Controls.Add(_chkGuard);

            y += 28;
            _chkSaveLog = new CheckBox { Text = "保存运行日志", Location = new Point(12, y), AutoSize = true };
            page.Controls.Add(_chkSaveLog);

            y += 32;
            const string logCaption = "日志保留：";
            int vx = ValueX(logCaption);
            page.Controls.Add(Label(logCaption, 12, y + 3));
            _numLogDays = new NumericUpDown
            {
                Location = new Point(vx, y), Size = new Size(70, 24),
                Minimum = 1, Maximum = 90, Increment = 1
            };
            page.Controls.Add(_numLogDays);
            page.Controls.Add(Label("天", vx + 78, y + 3));

            y += 36;
            var btnLog = new Button { Text = "查看日志目录", Location = new Point(12, y), Size = new Size(130, 28), AutoSize = true };
            btnLog.Click += (s, e) => OpenFolder(ConfigManager.LogDir);
            page.Controls.Add(btnLog);

            y += 42;
            page.Controls.Add(Hint(
                "当前版本：v" + AppInfo.Version + "\n" +
                "守护进程会在托盘异常消失后约 30 秒内自动拉起；取消勾选并保存后，\n" +
                "守护进程同样会在 30 秒内自行退出，便于测试托盘被结束后「不再复活」。\n" +
                "日志默认不记录完整邮件正文，也绝不记录 PushPlus Token。\n" +
                "配置文件：" + ConfigManager.ConfigFilePath,
                12, y));

            return page;
        }

        #endregion

        #region 数据绑定

        private void LoadFromConfig()
        {
            _chkPushEnabled.Checked = _config.PushEnabled;
            RefreshPushControls();
            _txtToken.Text = _config.PushPlusToken;
            _chkSender.Checked = _config.ShowSender;
            _chkTo.Checked = _config.ShowTo;
            _chkCc.Checked = _config.ShowCc;
            _chkSubject.Checked = _config.ShowSubject;
            _chkPreview.Checked = _config.ShowPreview;
            _numPreviewLen.Value = Clamp(_config.PreviewLength, 0, 2000);

            _chkLaunchOutlook.Checked = _config.LaunchOutlookIfNotRunning;
            _numCatchUp.Value = Clamp(_config.CatchUpMinutes, 1, 1440);
            _numReconnect.Value = Clamp(_config.ReconnectSeconds, 10, 600);

            _chkAutoStart.Checked = _config.AutoStart;
            _chkStartMinimized.Checked = _config.StartMinimized;
            _chkGuard.Checked = _config.GuardEnabled;
            _chkSaveLog.Checked = _config.SaveLog;
            _numLogDays.Value = Clamp(_config.LogRetentionDays, 1, 90);
        }

        private void SaveToConfig()
        {
            _config.PushEnabled = _chkPushEnabled.Checked;
            _config.PushPlusToken = _txtToken.Text.Trim();
            _config.ShowSender = _chkSender.Checked;
            _config.ShowTo = _chkTo.Checked;
            _config.ShowCc = _chkCc.Checked;
            _config.ShowSubject = _chkSubject.Checked;
            _config.ShowPreview = _chkPreview.Checked;
            _config.PreviewLength = (int)_numPreviewLen.Value;

            _config.LaunchOutlookIfNotRunning = _chkLaunchOutlook.Checked;
            _config.CatchUpMinutes = (int)_numCatchUp.Value;
            _config.ReconnectSeconds = (int)_numReconnect.Value;

            _config.AutoStart = _chkAutoStart.Checked;
            _config.StartMinimized = _chkStartMinimized.Checked;
            _config.GuardEnabled = _chkGuard.Checked;
            _config.SaveLog = _chkSaveLog.Checked;
            _config.LogRetentionDays = (int)_numLogDays.Value;

            _config.Normalize();
        }

        // When the tray switch changes while this editor is open, update
        // just its matching control; other unsaved settings are not lost.
        public void UpdatePushEnabled(bool enabled)
        {
            if (IsDisposed) return;
            _config.PushEnabled = enabled;
            _chkPushEnabled.Checked = enabled;
            RefreshPushControls();
        }

        public void UpdateAutoStart(bool enabled)
        {if(!IsDisposed){_config.AutoStart=enabled;_chkAutoStart.Checked=enabled;}}
        public void UpdateGuardEnabled(bool enabled)
        {if(!IsDisposed){_config.GuardEnabled=enabled;_chkGuard.Checked=enabled;}}

        private static void ApplyVisualStyle(Control root,ControlCenterPalette palette)
        {
            bool subtle=root is Label&&root.ForeColor==Color.FromArgb(0x60,0x60,0x60);
            root.ForeColor=palette.Text;
            if(root is Form||root is TableLayoutPanel||root is FlowLayoutPanel)root.BackColor=palette.Background;
            if(root is TabPage){root.BackColor=palette.Surface;((TabPage)root).UseVisualStyleBackColor=false;}
            if(subtle)root.ForeColor=palette.Secondary;
            if(root is TextBox||root is NumericUpDown){root.BackColor=palette.Surface;root.ForeColor=palette.Text;}
            if(root is Button b){b.FlatStyle=FlatStyle.Flat;b.UseVisualStyleBackColor=false;
                bool primary=b.Text=="保存";b.BackColor=primary?palette.Accent:palette.ButtonBackground;
                b.ForeColor=primary?palette.OnKnob:palette.Text;b.FlatAppearance.BorderColor=primary?palette.Accent:palette.Border;}
            foreach(Control child in root.Controls)ApplyVisualStyle(child,palette);
        }
        private void RefreshPushControls()
        {
            if (_btnTest != null)
                _btnTest.Enabled = _chkPushEnabled.Checked;
        }

        public void RefreshOutlookStatus()
        {
            if (IsDisposed || !IsHandleCreated) return;

            try
            {
                if (_monitor == null)
                {
                    _lblOutlookState.Text = "未连接";
                    return;
                }

                switch (_monitor.State)
                {
                    case MonitorState.Connected:
                        _lblOutlookState.Text = "已连接";
                        _lblOutlookState.ForeColor = Color.FromArgb(0x1B, 0x7F, 0x3B);
                        break;
                    case MonitorState.Connecting:
                        _lblOutlookState.Text = "连接中…";
                        _lblOutlookState.ForeColor = Color.FromArgb(0xB0, 0x6A, 0x00);
                        break;
                    default:
                        _lblOutlookState.Text = "未连接";
                        _lblOutlookState.ForeColor = Color.FromArgb(0xC0, 0x30, 0x2B);
                        break;
                }

                _lblFolder.Text = _monitor.MonitoredFolder + "（仅根目录）";

                var t = _monitor.LastMailTime;
                if (_lastMailTimeProvider != null)
                {
                    var alt = _lastMailTimeProvider();
                    if (alt > t) t = alt;
                }
                _lblLastMail.Text = t == DateTime.MinValue ? "—" : t.ToString("yyyy-MM-dd HH:mm:ss");
            }
            catch
            {
            }
        }

        #endregion

        #region 事件

        private void OnSaveClick(object sender, EventArgs e)
        {
            SaveToConfig();

            var handler = _onSaved;
            if (handler != null)
            {
                try { handler(_config); }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "应用配置失败：" + ex.Message, "Outlook Push",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }

            MessageBox.Show(this, "设置已保存。", "Outlook Push",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void OnTestPushClick(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_txtToken.Text.Trim()))
            {
                MessageBox.Show(this, "请先填写 PushPlus Token。", "Outlook Push",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtToken.Focus();
                return;
            }

            // 测试用当前界面上的最新值，不要求先保存
            _config.PushPlusToken = _txtToken.Text.Trim();

            _btnTest.Enabled = false;
            _btnTest.Text = "发送中…";

            var handler = _onTestPush;
            if (handler != null)
            {
                try { handler(); }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "测试推送失败：" + ex.Message, "Outlook Push",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            _btnTest.Enabled = true;
            _btnTest.Text = "测试推送";
        }

        #endregion

        #region 辅助

        private static Label Label(string text, int x, int y)
        {
            return new Label { Text = text, Location = new Point(x, y), AutoSize = true };
        }

        private static Label Hint(string text, int x, int y)
        {
            // 多行提示用 \n 手动分行；AutoSize 标签不会自动折行，
            // 单行长文字会在高 DPI 下超出窗体被裁剪（本次修复的根因之一）
            return new Label
            {
                Text = text,
                Location = new Point(x, y),
                AutoSize = true,
                ForeColor = Color.FromArgb(0x60, 0x60, 0x60)
            };
        }

        private static decimal Clamp(int value, int min, int max)
        {
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }

        private static void OpenFolder(string path)
        {
            try
            {
                System.IO.Directory.CreateDirectory(path);
                Process.Start(new ProcessStartInfo("explorer.exe", path) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show("无法打开目录：" + ex.Message, "Outlook Push",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        #endregion

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_refreshTimer != null)
                {
                    _refreshTimer.Stop();
                    _refreshTimer.Dispose();
                }
            }
            base.Dispose(disposing);
        }
    }
}
