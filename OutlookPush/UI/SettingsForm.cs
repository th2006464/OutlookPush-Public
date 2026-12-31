using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;
using OutlookPush.Configuration;
using OutlookPush.Outlook;

namespace OutlookPush.UI
{
    /// <summary>功能分组使用自适应行列布局，避免固定坐标和超宽提示造成高 DPI 裁切。配置仍由原回调应用。</summary>
    public sealed class SettingsForm : Form
    {
        private readonly AppConfig _config;
        private readonly OutlookMonitor _monitor;
        private readonly Func<DateTime> _lastMailTimeProvider;
        private readonly Action<AppConfig> _onSaved;
        private readonly Action _onTestPush;

        // PushPlus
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
        private CheckBox _chkGuard;
        private CheckBox _chkSaveLog;
        private NumericUpDown _numLogDays;

        private readonly Timer _refreshTimer;

        public SettingsForm(AppConfig config, OutlookMonitor monitor,
            Func<DateTime> lastMailTimeProvider, Action<AppConfig> onSaved, Action onTestPush)
        {
            _config = config ?? AppConfig.CreateDefault();
            _monitor = monitor;
            _lastMailTimeProvider = lastMailTimeProvider;
            _onSaved = onSaved;
            _onTestPush = onTestPush;

            Text = "Outlook Push · 高级设置 v" + AppInfo.Version;
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MinimumSize = new Size(560, 400);
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            Font = new Font("Microsoft YaHei UI", 9f);
            AutoScaleDimensions = new SizeF(96F,96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(640, 430);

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

            // A single measured footer row; no nested wrapping flow panels.
            var footer=new TableLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,ColumnCount=3,RowCount=1,Margin=new Padding(0,8,0,0)};
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var btnOpenDir=FooterButton("打开配置目录",112,6);btnOpenDir.Anchor=AnchorStyles.Left;btnOpenDir.Click+=(s,e)=>OpenFolder(ConfigManager.AppDataDir);
            var btnSave=FooterButton("保存",88,6);btnSave.Click+=OnSaveClick;
            var btnCancel=FooterButton("关闭",88,0);btnCancel.Click+=(s,e)=>Close();
            footer.Controls.Add(btnOpenDir,0,0);footer.Controls.Add(btnSave,1,0);footer.Controls.Add(btnCancel,2,0);
            root.Controls.Add(footer,0,1);AcceptButton=btnSave;CancelButton=btnCancel;
        }

        private static Button FooterButton(string text,int width,int rightMargin)
        {
            return new Button{Text=text,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,
                MinimumSize=new Size(width,30),Margin=new Padding(0,0,rightMargin,0)};
        }
        private TableLayoutPanel PageLayout(string title,out TabPage page)
        {
            page=new TabPage(title){AutoScroll=false,Padding=new Padding(14,10,14,8)};
            var body=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,
                Margin=Padding.Empty,Padding=Padding.Empty};
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));page.Controls.Add(body);return body;
        }
        private static void AddSettingRow(TableLayoutPanel body,Control control)
        {
            int row=body.RowCount;body.RowCount=row+1;body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            control.Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Right;control.Margin=new Padding(0,3,0,3);
            body.Controls.Add(control,0,row);
        }
        private static Label FormText(string text,bool secondary=false)
        {
            var l=new Label{Text=text,AutoSize=true,Margin=new Padding(0,2,8,2),Anchor=AnchorStyles.Left};
            if(secondary)l.ForeColor=Color.FromArgb(0x60,0x60,0x60);return l;
        }
        // Labels are deliberately short; allow a normal reflow without horizontal scrolling.
        private static void AddHint(TableLayoutPanel body,string text)
        {
            var l=FormText(text,true);AddSettingRow(body,l);
            Action wrap=()=>l.MaximumSize=new Size(Math.Max(80,body.ClientSize.Width-12),0);
            body.ClientSizeChanged+=(s,e)=>wrap();wrap();
        }
        private static CheckBox Option(string caption)
        {return new CheckBox{Text=caption,AutoSize=true,Anchor=AnchorStyles.Left,Margin=new Padding(0,3,8,3)};}
        private static NumericUpDown Number(int min,int max,int step)
        {return new NumericUpDown{Width=76,Minimum=min,Maximum=max,Increment=step,Anchor=AnchorStyles.Left,Margin=new Padding(0,2,8,2)};}
        private static TableLayoutPanel FieldRow(string caption,Control value,string units=null)
        {
            var row=new TableLayoutPanel{ColumnCount=3,RowCount=1,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Margin=Padding.Empty};
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            row.Controls.Add(FormText(caption),0,0);row.Controls.Add(value,1,0);
            if(!string.IsNullOrEmpty(units))row.Controls.Add(FormText(units,true),2,0);
            return row;
        }

        #region Tab 1：PushPlus
        private TabPage BuildPushPlusTab()
        {
            var body=PageLayout("PushPlus",out var page);
            var token=new TableLayoutPanel{ColumnCount=4,RowCount=1,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Margin=Padding.Empty};
            token.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));token.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            token.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));token.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            token.Controls.Add(FormText("Token"),0,0);
            _txtToken=new TextBox{UseSystemPasswordChar=true,MaxLength=200,Anchor=AnchorStyles.Left|AnchorStyles.Right,Margin=new Padding(2,3,8,3)};
            token.Controls.Add(_txtToken,1,0);
            _chkShowToken=Option("显示");_chkShowToken.CheckedChanged+=(s,e)=>_txtToken.UseSystemPasswordChar=!_chkShowToken.Checked;
            token.Controls.Add(_chkShowToken,2,0);
            _btnTest=FooterButton("测试推送",82,0);_btnTest.Click+=OnTestPushClick;token.Controls.Add(_btnTest,3,0);AddSettingRow(body,token);
            AddHint(body,"先保存 Token，再测试推送。");
            AddSettingRow(body,FormText("推送内容"));
            var fields=new TableLayoutPanel{ColumnCount=3,RowCount=2,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Margin=Padding.Empty};
            for(int i=0;i<3;i++)fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100f/3));
            _chkSender=Option("发件人");_chkTo=Option("收件人");_chkCc=Option("抄送人");_chkSubject=Option("主题");_chkPreview=Option("正文摘要");
            var options=new[]{_chkSender,_chkTo,_chkCc,_chkSubject,_chkPreview};
            for(int i=0;i<options.Length;i++)fields.Controls.Add(options[i],i%3,i/3);
            AddSettingRow(body,fields);
            _numPreviewLen=Number(0,2000,50);AddSettingRow(body,FieldRow("摘要长度",_numPreviewLen,"字符（0 不限制）"));
            AddHint(body,"在控制中心开启或暂停推送；暂停期间不补发。");
            AddHint(body,"PushPlus Token 可在 pushplus.plus 获取。");
            return page;
        }
        #endregion

        #region Tab 2：Outlook
        private TabPage BuildOutlookTab()
        {
            var body=PageLayout("Outlook",out var page);
            var statuses=new TableLayoutPanel{ColumnCount=2,RowCount=3,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Margin=Padding.Empty};
            statuses.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));statuses.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            _lblOutlookState=FormText("—");_lblFolder=FormText("Inbox（仅根目录）");_lblLastMail=FormText("—");
            string[] captions={"连接状态","监控文件夹","最后收信"};Label[] labels={_lblOutlookState,_lblFolder,_lblLastMail};
            for(int i=0;i<3;i++){statuses.Controls.Add(FormText(captions[i]),0,i);statuses.Controls.Add(labels[i],1,i);}
            AddSettingRow(body,statuses);
            var reconnect=FooterButton("重新连接 Outlook",140,0);reconnect.Click+=(s,e)=>{_monitor?.Reconnect();RefreshOutlookStatus();};
            var action=new TableLayoutPanel{ColumnCount=2,RowCount=1,AutoSize=true,Margin=Padding.Empty};
            action.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));action.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));action.Controls.Add(reconnect,0,0);AddSettingRow(body,action);
            _chkLaunchOutlook=Option("Outlook 未运行时自动启动");AddSettingRow(body,_chkLaunchOutlook);
            _numCatchUp=Number(1,1440,5);AddSettingRow(body,FieldRow("补查最近邮件",_numCatchUp,"分钟"));
            _numReconnect=Number(10,600,10);AddSettingRow(body,FieldRow("断线重连间隔",_numReconnect,"秒"));
            AddHint(body,"仅监听 Inbox 根目录；子文件夹不触发推送。");
            return page;
        }
        #endregion

        #region Tab 3：程序
        private TabPage BuildProgramTab()
        {
            var body=PageLayout("程序",out var page);
            _chkAutoStart=Option("开机自动启动");AddSettingRow(body,_chkAutoStart);
            _chkGuard=Option("启用守护进程");AddSettingRow(body,_chkGuard);
            _chkSaveLog=Option("保存运行日志");AddSettingRow(body,_chkSaveLog);
            _numLogDays=Number(1,90,1);AddSettingRow(body,FieldRow("日志保留",_numLogDays,"天"));
            AddHint(body,"守护进程在异常退出后约 30 秒自动恢复。");
            AddHint(body,"日志不记录完整邮件正文或 PushPlus Token。");
            AddHint(body,"配置文件请通过下方「打开配置目录」查看。");
            return page;
        }
        #endregion

        #region 数据绑定

        private void LoadFromConfig()
        {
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
            _chkGuard.Checked = _config.GuardEnabled;
            _chkSaveLog.Checked = _config.SaveLog;
            _numLogDays.Value = Clamp(_config.LogRetentionDays, 1, 90);
        }

        private void SaveToConfig()
        {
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
                _btnTest.Enabled = _config.PushEnabled;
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

            // Test the active saved configuration, not an unsaved draft token.
            if(!string.Equals(_txtToken.Text.Trim(),_config.PushPlusToken??"",StringComparison.Ordinal))
            {
                MessageBox.Show(this,"请先保存新 Token，再测试推送。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Information);
                return;
            }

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
