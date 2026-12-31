using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Linq;
using System.Net;
using System.Net.NetworkInformation;
using System.Net.Sockets;
using System.Windows.Forms;
using OutlookPush.Configuration;
using OutlookPush.Outlook;
using OutlookPush.Push;
using OutlookPush.Services;
using OutlookPush.UI;
using WinTimer = System.Windows.Forms.Timer;

namespace OutlookPush
{
    /// <summary>
    /// 托盘宿主上下文。程序不显示主窗口，只驻留托盘。
    /// </summary>
    public sealed class MainContext : ApplicationContext
    {
        private volatile AppConfig _config;
        private readonly PushDeliveryGate _pushGate;
        private readonly DeduplicationService _dedupe;
        private readonly OutlookMonitor _monitor;
        private readonly PushPlusClient _pusher;

        private readonly NotifyIcon _tray;
        private readonly ContextMenuStrip _menu;
        private readonly ToolStripMenuItem _mStatusOutlook;
        private readonly ToolStripMenuItem _mStatusPush;
        private readonly ToolStripMenuItem _mPushEnabled;
        private readonly ToolStripMenuItem _mTestPush;
        private readonly ToolStripMenuItem _mAutoStart;
        private readonly WinTimer _housekeepingTimer;
        private MailApi.MailApiServer _mailApi;
        private MailApi.MailApiPairing _activePairing;
        private ToolStripMenuItem _mMailApi;
        private ToolStripMenuItem _mMailReply;
        private ToolStripMenuItem _mRemotePush;
        private ToolStripMenuItem _mCheckUpdates;
        private bool _checkingUpdates;
        private UpgradeLease _upgradeLease;

        private SettingsForm _settingsForm;
        private ControlCenterForm _controlCenter;
        private bool _primingBaseline;
        private bool _needBaseline;

        public MainContext()
        {
            ConfigManager.EnsureDirectories();

            _config = ConfigManager.Load();
            _pushGate = new PushDeliveryGate(_config);

            // 首次运行落一份默认配置，方便用户直接找到文件查看/编辑
            try
            {
                if (!File.Exists(ConfigManager.ConfigFilePath))
                {
                    ConfigManager.Save(_config);
                    LogService.Info("已生成默认配置文件：" + ConfigManager.ConfigFilePath);
                }
            }
            catch (Exception ex)
            {
                LogService.Error("生成默认配置文件失败。", ex);
            }

            _dedupe = DeduplicationService.Load();
            _needBaseline = !_dedupe.Initialized;

            LogService.Configure(_config.SaveLog, _config.LogRetentionDays, ConfigManager.LogDir);
            LogService.Info("Application started (v" + AppInfo.Version + ")");

            _pusher = new PushPlusClient();

            _monitor = new OutlookMonitor(() => _config);
            _monitor.MailReceived += OnMailReceived;
            _monitor.StateChanged += OnMonitorStateChanged;
            _monitor.CatchUpStarted += OnCatchUpStarted;
            _monitor.CatchUpFinished += OnCatchUpFinished;

            if (_dedupe.LastMailTime != DateTime.MinValue)
                LogService.Info("上次收到邮件：" + _dedupe.LastMailTime.ToString("yyyy-MM-dd HH:mm:ss"));

            #region 托盘

            _tray = new NotifyIcon();
            try { _tray.Icon = AppIcon.Load(); }
            catch { _tray.Icon = SystemIcons.Application; }
            _tray.Text = "Outlook Push v" + AppInfo.Version;
            _tray.Visible = true;
            _tray.DoubleClick += (s, e) => OpenControlCenter();
            _tray.BalloonTipTitle = "Outlook Push v" + AppInfo.Version;

            _menu = new ContextMenuStrip { ShowCheckMargin = true, ShowImageMargin = false };

            var title = new ToolStripMenuItem("Outlook Push v" + AppInfo.Version) { Enabled = false };
            title.Font = new System.Drawing.Font(title.Font, System.Drawing.FontStyle.Bold);
            _menu.Items.Add(title);
            _menu.Items.Add(new ToolStripSeparator());

            _mStatusOutlook = new ToolStripMenuItem("○ Outlook：未连接") { Enabled = false };
            _mStatusPush = new ToolStripMenuItem("○ PushPlus：未配置") { Enabled = false };
            _menu.Items.Add(_mStatusOutlook);
            _menu.Items.Add(_mStatusPush);

            _menu.Items.Add(MenuItem("打开控制中心", (s, e) => OpenControlCenter()));
            _menu.Items.Add(MenuItem("高级设置", (s, e) => OpenSettings()));
            var shortcuts=new ToolStripMenuItem("快捷操作");
            _menu.Items.Add(shortcuts);
            _mPushEnabled = MenuItem("启用消息推送", (s, e) => TogglePushNotifications());
            _mPushEnabled.CheckOnClick = false;
            shortcuts.DropDownItems.Add(_mPushEnabled);
            _mTestPush = MenuItem("测试 PushPlus", (s, e) => TestPush());
            shortcuts.DropDownItems.Add(_mTestPush);
            shortcuts.DropDownItems.Add(MenuItem("重新连接 Outlook", (s, e) =>
            {
                LogService.Info("用户手动请求重新连接 Outlook");
                _monitor.Reconnect();
            }));
            shortcuts.DropDownItems.Add(MenuItem("查看日志", (s, e) => OpenLogFolder()));
            _mMailApi = MenuItem("邮件只读接口", (s,e) => ToggleMailApi());
            _mMailApi.CheckOnClick = false;
            shortcuts.DropDownItems.Add(_mMailApi);
            _mMailReply = MenuItem("远程邮件发送 / 回复",(s,e)=>ToggleMailReply());
            _mMailReply.CheckOnClick = false;
            shortcuts.DropDownItems.Add(_mMailReply);
            _mRemotePush = MenuItem("远程消息推送管理",(s,e)=>ToggleRemotePush());
            _mRemotePush.CheckOnClick=false;
            shortcuts.DropDownItems.Add(_mRemotePush);
            shortcuts.DropDownItems.Add(MenuItem("查看邮件接口连接信息", (s,e) => ShowMailApiInfo()));
            shortcuts.DropDownItems.Add(MenuItem("重新配对读取设备", (s,e) => RePairMailApi()));
            _mCheckUpdates = MenuItem("检查更新", async (s,e)=> await CheckUpdatesAsync());
            _menu.Items.Add(_mCheckUpdates);


            shortcuts.DropDownItems.Add(new ToolStripSeparator());

            _mAutoStart = new ToolStripMenuItem("开机自动启动") { CheckOnClick = false };
            _mAutoStart.Click += OnAutoStartClick;
            shortcuts.DropDownItems.Add(_mAutoStart);

            _menu.Items.Add(new ToolStripSeparator());
            _menu.Items.Add(MenuItem("退出", (s, e) => ExitApplication()));

            _tray.ContextMenuStrip = _menu;
            _menu.Opening += OnMenuOpening;

            #endregion

            _housekeepingTimer = new WinTimer();
            _housekeepingTimer.Interval = 15000;
            _housekeepingTimer.Tick += OnHousekeeping;
            _housekeepingTimer.Start();

            RefreshMenu();

            if (_config.AutoStart)
            {
                // 保证注册表项与当前 EXE 路径一致（例如程序被移动过）
                AutoStartService.SetEnabled(true);
            }

            Application.ApplicationExit += OnApplicationExit;

            _monitor.Start();

            if (_config.PushEnabled && !_config.HasToken)
                LogService.Warn("PushPlus Token 未配置，请打开设置填写。");
        }

        #region 邮件处理

        private void OnMailReceived(object sender, MailInfo mail)
        {
            try
            {
                if (mail == null) return;

                if (_primingBaseline)
                {
                    // 首次运行的基线补查：只登记不推送，避免一启动就狂推历史邮件
                    _dedupe.MarkProcessed(mail.EntryId);
                    return;
                }

                if (_dedupe.IsDuplicate(mail.EntryId))
                {
                    LogService.Info("跳过已处理邮件：" + Shorten(mail.Subject, 40));
                    return;
                }

                _dedupe.MarkProcessed(mail.EntryId);
                _dedupe.LastMailTime = mail.ReceivedTime;

                PushAsync(mail);
            }
            catch (Exception ex)
            {
                // 任何单封邮件的处理异常都不能影响整体
                LogService.Error("处理新邮件时发生异常。", ex);
            }
        }

        private void PushAsync(MailInfo mail)
        {
            AppConfig settings;
            CancellationToken cancellationToken;
            // Dedupe is recorded before this check: paused mail remains processed.
            if (!_pushGate.TryAcquire(mail.ReceivedTime, out settings, out cancellationToken)) return;

            string token = settings.PushPlusToken;
            string topic = settings.TopicCode;

            if (string.IsNullOrWhiteSpace(token))
            {
                LogService.Warn("未推送：PushPlus Token 未配置。");
                return;
            }

            string title;
            string content;
            try
            {
                title = PushPlusClient.BuildTitle(mail, settings);
                content = PushPlusClient.BuildContent(mail, settings);
            }
            catch (Exception ex)
            {
                LogService.Error("构造推送内容失败。", ex);
                return;
            }

            var client = _pusher;

            // 完全异步：不阻塞 Outlook COM 事件线程
            Task.Run(async () =>
            {
                try
                {
                    if (cancellationToken.IsCancellationRequested) return;
                    var result = await client.SendAsync(token, title, content, topic, cancellationToken)
                        .ConfigureAwait(false);
                    if (cancellationToken.IsCancellationRequested) return;

                    if (result.Success)
                    {
                        LogService.Info("PushPlus success: " + Shorten(mail.Subject, 60));
                    }
                    else
                    {
                        LogService.Error("PushPlus failed: " + result.Message
                            + " | 邮件：" + Shorten(mail.Subject, 40));
                    }
                }
                catch (Exception ex)
                {
                    LogService.Error("推送任务异常。", ex);
                }
            });
        }

        #endregion

        #region 补查基线

        private void OnCatchUpStarted(object sender, EventArgs e)
        {
            if (_needBaseline) _primingBaseline = true;
        }

        private void OnCatchUpFinished(object sender, EventArgs e)
        {
            if (!_primingBaseline) return;

            _primingBaseline = false;
            _needBaseline = false;
            _dedupe.MarkInitialized();
            LogService.Info("首次运行基线已建立。");
        }

        #endregion

        #region 配置应用

        private void ApplyConfig(AppConfig config)
        {
            _config = _pushGate.Apply(config, DateTime.UtcNow);
            ConfigManager.Save(_config);

            LogService.Configure(_config.SaveLog, _config.LogRetentionDays, ConfigManager.LogDir);
            AutoStartService.SetEnabled(_config.AutoStart);

            // 守护开关：重新启用时立即拉起（若未运行）；禁用时无需杀进程，
            // 守护进程会在其下一轮 30 秒探测中读到新配置并自行退出。
            if (_config.GuardEnabled) Program.EnsureGuardRunning();

            _dedupe.LastMailTime = _monitor.LastMailTime > _dedupe.LastMailTime
                ? _monitor.LastMailTime
                : _dedupe.LastMailTime;

            LogService.Info("配置已保存并生效。");
            RefreshMenu();
        }

        #endregion

        #region 托盘菜单

        private static ToolStripMenuItem MenuItem(string text, EventHandler onClick)
        {
            var item = new ToolStripMenuItem(text);
            if (onClick != null) item.Click += onClick;
            return item;
        }

        private void OnMenuOpening(object sender, System.ComponentModel.CancelEventArgs e)
        {
            RefreshMenu();
        }

        private void RefreshMenu()
        {
            try
            {
                bool connected = _monitor != null && _monitor.State == MonitorState.Connected;
                _mStatusOutlook.Text = (connected ? "● " : "○ ") + "Outlook："
                    + DescribeState(_monitor == null ? MonitorState.Disconnected : _monitor.State);

                bool pushEnabled = _config != null && _config.PushEnabled;
                bool hasToken = _config != null && _config.HasToken;
                _mStatusPush.Text = !pushEnabled ? "○ PushPlus：已关闭"
                    : (hasToken ? "● PushPlus：已启用" : "○ PushPlus：未配置");
                _mPushEnabled.Checked = pushEnabled;
                _mTestPush.Enabled = pushEnabled;

                RefreshMailMenu();
                _mAutoStart.Checked = _config != null && _config.AutoStart;
                _mAutoStart.CheckState = _mAutoStart.Checked ? CheckState.Checked : CheckState.Unchecked;

                _tray.Text = "Outlook Push v" + AppInfo.Version + "\r\nOutlook："
                    + DescribeState(_monitor == null ? MonitorState.Disconnected : _monitor.State);
            }
            catch
            {
            }
        }

        private static string DescribeState(MonitorState state)
        {
            switch (state)
            {
                case MonitorState.Connected: return "已连接";
                case MonitorState.Connecting: return "连接中";
                default: return "未连接";
            }
        }

        private void OnMonitorStateChanged(object sender, MonitorState state)
        {
            try
            {
                RefreshMenu();
                if (_settingsForm != null && _settingsForm.Visible)
                    _settingsForm.RefreshOutlookStatus();

                if (state == MonitorState.Disconnected)
                    LogService.Warn("Outlook 已断开，将在后台自动重连。");
            }
            catch
            {
            }
        }

        private ControlCenterState GetControlCenterState()
        {
            var last=_monitor.LastMailTime>_dedupe.LastMailTime?_monitor.LastMailTime:_dedupe.LastMailTime;
            return new ControlCenterState{
                OutlookStatus=DescribeState(_monitor.State),OutlookConnected=_monitor.State==MonitorState.Connected,
                LastMail=last==DateTime.MinValue?"—":last.ToString("yyyy-MM-dd HH:mm:ss"),
                PushEnabled=_config.PushEnabled,HasToken=_config.HasToken,
                ListenerRunning=_mailApi!=null,Paired=_mailApi!=null&&_mailApi.IsPaired,
                ReplyEnabled=_mailApi!=null&&_mailApi.ReplyEnabled,RemotePushEnabled=_mailApi!=null&&_mailApi.PushManagementEnabled,
                AutoStart=_config.AutoStart,GuardEnabled=_config.GuardEnabled,CheckingUpdates=_checkingUpdates};
        }

        private void OpenControlCenter()
        {
            try
            {
                if(_settingsForm!=null&&_settingsForm.Visible){_settingsForm.Activate();return;}
                if(_controlCenter!=null&&!_controlCenter.IsDisposed)
                {
                    _controlCenter.WindowState=FormWindowState.Normal;_controlCenter.RefreshState();
                    _controlCenter.BringToFront();_controlCenter.Activate();return;
                }
                _controlCenter=new ControlCenterForm(GetControlCenterState,ToggleControlFeature,
                    ShowMailApiInfo,RePairMailApi,()=>_monitor.Reconnect(),TestPush,OpenSettings,
                    async()=>await CheckUpdatesAsync(),OpenLogFolder);
                _controlCenter.FormClosed+=(s,e)=>_controlCenter=null;
                _controlCenter.Show();_controlCenter.Activate();
            }
            catch(Exception ex){LogService.Error("打开控制中心失败。",ex);MessageBox.Show("无法打开控制中心，可通过托盘高级设置继续操作。","Outlook Push");}
        }

        private void ToggleControlFeature(ControlFeature feature)
        {
            // The panel reuses exactly the same local event handlers and permissions
            // as the tray menu. Never set authorization flags directly in the UI.
            switch(feature)
            {
                case ControlFeature.Push:TogglePushNotifications();break;
                case ControlFeature.Read:ToggleMailApi();break;
                case ControlFeature.Reply:ToggleMailReply();break;
                case ControlFeature.RemotePush:ToggleRemotePush();break;
                case ControlFeature.AutoStart:OnAutoStartClick(null,EventArgs.Empty);break;
                case ControlFeature.Guard:ToggleGuard();break;
            }
        }

        private void ToggleGuard()
        {
            try
            {
                var candidate=_config.Clone();candidate.GuardEnabled=!candidate.GuardEnabled;
                if(!ConfigManager.TrySavePushState(candidate))
                {MessageBox.Show("无法保存守护进程开关，未修改当前设置。","Outlook Push");return;}
                _config=_pushGate.Apply(candidate,DateTime.UtcNow);
                if(_config.GuardEnabled)Program.EnsureGuardRunning();
                if(_settingsForm!=null&&_settingsForm.Visible)_settingsForm.UpdateGuardEnabled(_config.GuardEnabled);
                RefreshMenu();
            }
            catch(Exception ex){LogService.Error("切换守护进程失败。",ex);MessageBox.Show("切换守护进程失败，请检查配置目录权限。","Outlook Push");}
        }

        private void OnAutoStartClick(object sender, EventArgs e)
        {
            try
            {
                bool previous=_config.AutoStart,enable=!previous;
                if(!AutoStartService.SetEnabled(enable))
                {MessageBox.Show("修改开机启动失败，请检查注册表权限。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Warning);return;}
                var candidate=_config.Clone();candidate.AutoStart=enable;
                if(!ConfigManager.TrySavePushState(candidate))
                {
                    bool restored=AutoStartService.SetEnabled(previous);
                    MessageBox.Show(restored?"保存失败，已恢复原开机启动设置。":"保存失败且无法恢复注册表，请检查开机启动设置。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                    return;
                }
                _config=_pushGate.Apply(candidate,DateTime.UtcNow);
                if(_settingsForm!=null&&_settingsForm.Visible)_settingsForm.UpdateAutoStart(enable);
                LogService.Info("开机自动启动已"+(enable?"开启":"关闭")+"。");
                RefreshMenu();
            }
            catch(Exception ex){LogService.Error("切换开机启动失败。",ex);MessageBox.Show("切换开机启动失败。","Outlook Push");}
        }

        private void TogglePushNotifications()
        {
            try
            {
                AppConfig active;
                if(!_pushGate.TryApplyPushState(!_config.PushEnabled,DateTime.UtcNow,ConfigManager.TrySavePushState,out active))
                {MessageBox.Show("无法保存消息推送设置，未修改当前状态。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Warning);return;}
                _config=active;
                if(_settingsForm!=null&&_settingsForm.Visible)_settingsForm.UpdatePushEnabled(_config.PushEnabled);
                LogService.Info("消息推送已"+(_config.PushEnabled?"开启":"关闭")+"。");
                RefreshMenu();
            }
            catch(Exception ex){LogService.Error("切换消息推送失败。",ex);MessageBox.Show("切换消息推送失败。","Outlook Push");}
        }

        private void OpenSettings()
        {
            try
            {
                if (_settingsForm != null && _settingsForm.Visible)
                {
                    _settingsForm.BringToFront();
                    _settingsForm.Activate();
                    return;
                }

                if (_settingsForm != null)
                {
                    try { _settingsForm.Dispose(); } catch { }
                    _settingsForm = null;
                }

                var working = _config.Clone();
                _settingsForm = new SettingsForm(
                    working,
                    _monitor,
                    () => _dedupe.LastMailTime,
                    ApplyConfig,
                    TestPush);

                var form=_settingsForm;
                try {if(_controlCenter!=null&&_controlCenter.Visible)form.ShowDialog(_controlCenter);else form.ShowDialog();}
                finally { form.Dispose(); if(ReferenceEquals(_settingsForm,form))_settingsForm=null; }
                if(_controlCenter!=null&&!_controlCenter.IsDisposed)_controlCenter.RefreshState();
            }
            catch (Exception ex)
            {
                LogService.Error("打开设置界面失败。", ex);
            }
        }

        #endregion

        #region 测试推送 / 日志

        private void TestPush()
        {
            AppConfig settings;
            CancellationToken cancellationToken;
            if (!_pushGate.TryAcquire(null, out settings, out cancellationToken))
            {
                MessageBox.Show("消息推送已关闭，请先启用并保存设置。", "Outlook Push",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!settings.HasToken)
            {
                MessageBox.Show("请先填写 PushPlus Token。", "Outlook Push",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            LogService.Info("发送 PushPlus 测试推送");

            string token = settings.PushPlusToken;
            string topic = settings.TopicCode;
            var client = _pusher;

            Task.Run(async () =>
            {
                if (cancellationToken.IsCancellationRequested) return;
                var result = await client.SendAsync(
                        token,
                        "Outlook Push 测试",
                        "✅ Outlook Push 连通正常。<br><br>时间："
                        + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                        topic,
                        cancellationToken)
                    .ConfigureAwait(false);
                if (cancellationToken.IsCancellationRequested) return;

                LogService.Info(result.Success ? "PushPlus 测试推送成功" : "PushPlus 测试推送失败：" + result.Message);

                try
                {
                    _tray.ShowBalloonTip(4000,
                        "Outlook Push",
                        result.Success ? "测试推送已发送，请查看手机。" : "测试推送失败：" + result.Message,
                        result.Success ? ToolTipIcon.Info : ToolTipIcon.Error);
                }
                catch
                {
                }
            });
        }

        private static void OpenLogFolder()
        {
            try
            {
                System.IO.Directory.CreateDirectory(ConfigManager.LogDir);
                Process.Start(new ProcessStartInfo("explorer.exe", ConfigManager.LogDir) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                LogService.Error("打开日志目录失败。", ex);
            }
        }

        #endregion

        private void RefreshMailMenu()
        {
            // A check mark represents the actual state, not the last click.
            // A canceled authorization or failed listener must never be checked.
            if (_mMailApi != null)
            {
                _mMailApi.Checked = _mailApi != null && _mailApi.IsPaired;
                _mMailApi.Text = _mailApi!=null&&!_mailApi.IsPaired?"邮件只读接口（待配对）":"邮件只读接口";
            }
            if (_mMailReply != null) _mMailReply.Checked = _mailApi != null && _mailApi.ReplyEnabled;
            if (_mRemotePush != null) _mRemotePush.Checked = _mailApi != null && _mailApi.PushManagementEnabled;
        }

        private async Task CheckUpdatesAsync()
        {
            if(_checkingUpdates)return;
            _checkingUpdates=true;
            _mCheckUpdates.Enabled=false;
            try
            {
                var local=await Task.Run(()=>LocalUpdateCoordinator.CheckLocal(AppInfo.Version));
                if(local.Status==LocalUpdateStatus.Current)
                {
                    MessageBox.Show("当前版本：v"+AppInfo.Version+"\r\n本地签名发布版：v"+local.Manifest.Version+"\r\n当前版本不低于已验证发布版。","检查更新",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return;
                }
                if(local.Status==LocalUpdateStatus.Newer)
                {
                    if(!ConfirmUpgrade(local.Manifest))return;
                    try
                    {
                        _upgradeLease=await Task.Run(()=>LocalUpdateCoordinator.Begin(local));
                        _upgradeLease.Commit();
                        // Keep gate handle alive until this process has exited;
                        // helper already has its own gate handle and is ready.
                        ExitApplication();
                    }
                    catch(Exception ex)
                    {
                        if(_upgradeLease!=null){_upgradeLease.Dispose();_upgradeLease=null;}
                        Program.ResumeGuardAfterUpdate();
                        MessageBox.Show(LocalUpdateCoordinator.Friendly(ex),"立即升级未完成",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                    }
                    return;
                }
                if(local.Status==LocalUpdateStatus.Rejected)
                {
                    if(MessageBox.Show("本地更新包验证失败，不会安装。\r\n"+local.Message+"\r\n\r\n是否打开官方发布页面？","检查更新",MessageBoxButtons.YesNo,MessageBoxIcon.Warning)==DialogResult.Yes)
                        Process.Start(new ProcessStartInfo(ReleaseUpdateCheck.ReleasesUrl){UseShellExecute=true});
                    return;
                }
                var result=await ReleaseUpdateCheck.CheckAsync(AppInfo.Version);
                string installed="当前版本：v"+AppInfo.Version;
                if(result.Status==UpdateStatus.Current)
                {
                    MessageBox.Show(installed+"\r\n最新正式版：v"+result.Latest+"\r\n当前版本不低于已发布版本。","检查更新",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return;
                }
                string message;
                if(result.Status==UpdateStatus.UpdateAvailable)
                    message=installed+"\r\n发现新版本：v"+result.Latest;
                else if(result.Status==UpdateStatus.AccessRequired)
                    message=installed+"\r\nGitHub 暂时拒绝匿名读取；请在浏览器中检查公开发布页。";
                else
                    message=installed+"\r\n暂时无法读取 GitHub 版本信息，未确认是否有更新。";
                message+="\r\n\r\n本地签名更新目录尚未提供更新包，暂不可一键升级。是否打开官方发布页面？若需手动升级，请先关闭守护进程并退出旧版。";
                if(MessageBox.Show(message,"检查更新",MessageBoxButtons.YesNo,MessageBoxIcon.Information)==DialogResult.Yes)
                    Process.Start(new ProcessStartInfo(result.ReleasesUrl){UseShellExecute=true});
            }
            catch(Exception)
            {
                MessageBox.Show("暂时无法检查更新或打开发布页面。请尝试访问 GitHub 的 OutlookPush Releases。","检查更新",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
            finally
            {
                _checkingUpdates=false;
                if(_mCheckUpdates!=null&&!_mCheckUpdates.IsDisposed)_mCheckUpdates.Enabled=true;
            }
        }

        private bool ConfirmUpgrade(SignedUpdateManifest manifest)
        {
            using(var form=new Form{Text="OutlookPush · 立即升级",StartPosition=FormStartPosition.CenterScreen,FormBorderStyle=FormBorderStyle.FixedDialog,
                MaximizeBox=false,MinimizeBox=false,ShowInTaskbar=false,AutoScaleMode=AutoScaleMode.Dpi,ClientSize=new Size(410,190)})
            {
                var label=new Label{Text="当前版本：v"+AppInfo.Version+"\r\n已验证新版：v"+manifest.Version+"\r\n\r\n升级将自动退出并重启程序，保留已保存配置和旧版备份。\r\n请确认已保存设置；重启后邮件权限默认关闭。",
                    AutoSize=false,Location=new Point(14,14),Size=new Size(380,120)};
                var install=new Button{Text="立即升级",Location=new Point(208,145),Size=new Size(92,32),DialogResult=DialogResult.Yes};
                var cancel=new Button{Text="取消",Location=new Point(310,145),Size=new Size(82,32),DialogResult=DialogResult.No};
                form.Controls.Add(label);form.Controls.Add(install);form.Controls.Add(cancel);form.AcceptButton=install;form.CancelButton=cancel;
                return form.ShowDialog()==DialogResult.Yes;
            }
        }

        private void ToggleMailApi()
        {
            if (_mailApi != null)
            {
                _mailApi.SetReplyEnabled(false); _mailApi.Dispose(); _mailApi = null; _activePairing = null;
                RefreshMailMenu();
                return;
            }

            string pairingPath=Path.Combine(ConfigManager.AppDataDir,"mail-api-pairing.json");
            if(!File.Exists(pairingPath)){StartMailPairing();return;}

            // The deliberate tray click is the authorization for this read-only
            // session. Reply still requires its own independent authorization.
            MailApi.MailApiServer server = null;
            System.Security.Cryptography.X509Certificates.X509Certificate2 cert = null;
            try
            {
                var pairing = MailApi.MailApiPairing.Load(Path.Combine(ConfigManager.AppDataDir,"mail-api-pairing.json"));
                cert = MailApi.MailApiServer.CreateServerCertificate();
                server = new MailApi.MailApiServer(
                    System.Net.IPAddress.Parse(pairing.BindAddress), pairing.Port,
                    System.Net.IPAddress.Parse(pairing.ReaderAddress), pairing.ReaderCertificateSha256,
                    cert, SynchronizationContext.Current, _monitor.QueryReadOnly,
                    new MailApi.MailReplyService(Path.Combine(ConfigManager.AppDataDir,"reply-attempts"),_monitor.InspectReply,_monitor.SubmitReply,_monitor.InspectCompose,_monitor.SubmitCompose),RemotePushState);
                cert=null; // the listener now owns this handle
                if (SynchronizationContext.Current == null)
                    throw new InvalidOperationException("Outlook UI context unavailable");
                server.Start();
                _mailApi = server;
                _activePairing = pairing;
                RefreshMailMenu();
                ShowMailApiInfo();
            }
            catch(Exception)
            {
                if(server!=null)server.Dispose();
                if(cert!=null)cert.Dispose();
                if(ReferenceEquals(_mailApi,server)){_mailApi=null;_activePairing=null;}
                RefreshMailMenu();
                MessageBox.Show("无法启动邮件接口。请确认配对 IP、证书、端口及防火墙。如果读取设备或网络发生变化，可使用托盘的‘重新配对读取设备’。",
                    "邮件接口",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }

        private void RePairMailApi()
        {
            if(MessageBox.Show("重新配对将关闭当前接口；仅当你确认新设备时才替换已保存的配对。是否继续？","重新配对读取设备",MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
            if(_mailApi!=null){_mailApi.Dispose();_mailApi=null;_activePairing=null;}
            RefreshMailMenu();StartMailPairing();
        }

        private static string SelectPairingAddress()
        {
            var addresses=NetworkInterface.GetAllNetworkInterfaces()
                .Where(n=>n.OperationalStatus==OperationalStatus.Up&&n.NetworkInterfaceType!=NetworkInterfaceType.Loopback)
                .SelectMany(n=>n.GetIPProperties().UnicastAddresses)
                .Where(a=>a.Address.AddressFamily==AddressFamily.InterNetwork&&MailApi.MailApiPairing.IsLocalIPv4(a.Address.ToString())&&!IPAddress.IsLoopback(a.Address))
                .Select(a=>a.Address.ToString()).Distinct().ToArray();
            if(addresses.Length==1)return addresses[0];
            if(addresses.Length==0)addresses=new[]{"127.0.0.1"};
            using(var form=new Form{Text="选择邮件接口本机地址",ClientSize=new Size(440,144),StartPosition=FormStartPosition.CenterScreen,ShowInTaskbar=false,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false})
            {
                var label=new Label{Text="请选择 AI 设备可直接访问的本机私有 IPv4。",AutoSize=false,Left=12,Top=12,Width=416,Height=40};
                var box=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList,Left=12,Top=56,Width=416};box.Items.AddRange(addresses);box.SelectedIndex=0;
                var ok=new Button{Text="生成配对信息",DialogResult=DialogResult.OK,Left=210,Top=99,Width=136,Height=32};
                var cancel=new Button{Text="取消",DialogResult=DialogResult.Cancel,Left=354,Top=99,Width=74,Height=32};
                form.Controls.AddRange(new Control[]{label,box,ok,cancel});form.AcceptButton=ok;form.CancelButton=cancel;
                return form.ShowDialog()==DialogResult.OK?(string)box.SelectedItem:null;
            }
        }

        private void StartMailPairing()
        {
            MailApi.MailApiServer server=null;
            System.Security.Cryptography.X509Certificates.X509Certificate2 certificate=null;
            try
            {
                string address=SelectPairingAddress();if(address==null)return;
                var sta=SynchronizationContext.Current;
                if(sta==null)throw new InvalidOperationException("Outlook UI context unavailable.");
                var offer=new MailApi.MailPairingOffer();
                certificate=MailApi.MailApiServer.CreateServerCertificate();
                server=new MailApi.MailApiServer(IPAddress.Parse(address),18765,certificate,sta,_monitor.QueryReadOnly,offer,proposal=>{
                    if(!ReferenceEquals(_mailApi,server)||offer.Expired)return false;
                    if(MessageBox.Show("是否允许此设备读取 Outlook 邮件？\r\n\r\n读取设备："+proposal.ReaderAddress+
                        "\r\n客户端证书 SHA256："+proposal.ReaderCertificateSha256+
                        "\r\n\r\n请仅确认你刚刚发送配对信息的 AI 设备。此操作不会授权远程发信或其他写入权限。",
                        "确认首次设备配对",MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return false;
                    return ReferenceEquals(_mailApi,server)&&!offer.Expired;
                },proposal=>proposal.Save(Path.Combine(ConfigManager.AppDataDir,"mail-api-pairing.json")),new MailApi.MailReplyService(Path.Combine(ConfigManager.AppDataDir,"reply-attempts"),_monitor.InspectReply,_monitor.SubmitReply,_monitor.InspectCompose,_monitor.SubmitCompose),RemotePushState);
                certificate=null;
                server.Start();_mailApi=server;_activePairing=null;RefreshMailMenu();ShowMailApiInfo();
            }
            catch
            {
                if(server!=null)server.Dispose();if(certificate!=null)certificate.Dispose();
                if(ReferenceEquals(_mailApi,server)){_mailApi=null;_activePairing=null;}
                RefreshMailMenu();
                MessageBox.Show("无法生成配对信息。请确认私有 IPv4 可用，端口 18765 未被占用，且组织允许该访问。","邮件接口",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }

        private void ToggleMailReply()
        {
            if(_mailApi==null||!_mailApi.IsPaired)
            {
                MessageBox.Show("请先完成配对并开启邮件只读接口。","远程邮件发送 / 回复");
                return;
            }
            if(_mailApi.ReplyEnabled)
            {
                _mailApi.SetReplyEnabled(false);
                RefreshMailMenu();
                return;
            }
            if(MessageBox.Show("允许已配对设备通过 Outlook 新建邮件或回复默认收件箱内的原邮件？默认回复全部，须逐封由配对客户端展示实际发件账号、收件人、抄送和草稿并取得你的确认。默认回复正文与可核实的签名文字，不引用原邮件图片或附件；可明确选择原生引用。新邮件须确认完整发件账号、收件人、抄送、主题及正文；不允许密送、添加附件或在确认后更改收件人。此权限在关闭接口或退出程序时失效。","远程邮件发送 / 回复授权",
                MessageBoxButtons.YesNo,MessageBoxIcon.Warning)!=DialogResult.Yes)return;
            _mailApi.SetReplyEnabled(true);
            RefreshMailMenu();
        }

        private void ToggleRemotePush()
        {
            if(_mailApi==null||!_mailApi.IsPaired){MessageBox.Show("请先完成配对并开启邮件只读接口。","远程消息推送管理");return;}
            if(_mailApi.PushManagementEnabled){_mailApi.SetPushManagementEnabled(false);RefreshMailMenu();return;}
            if(MessageBox.Show("允许已配对设备查询并开启或关闭 PushPlus 邮件推送？不允许更改推送令牌、收件人、邮件读写权限或其他配置。此授权在关闭接口或退出程序时失效。","远程消息推送管理授权",MessageBoxButtons.YesNo,MessageBoxIcon.Warning)!=DialogResult.Yes)return;
            _mailApi.SetPushManagementEnabled(true);RefreshMailMenu();
        }

        private MailApi.MailQueryResult RemotePushState(bool? desired)
        {
            // Runs on the Outlook UI STA. Preserve the existing delivery gate
            // and persist before applying so failed writes never claim success.
            if(desired.HasValue)
            {
                var candidate=_config.Clone();
                if(desired.Value&&!candidate.HasToken)return MailApi.MailQueryResult.Fail("push_not_configured");
                bool changed=_config.PushEnabled!=desired.Value;
                AppConfig active;
                if(!_pushGate.TryApplyPushState(desired.Value,DateTime.UtcNow,ConfigManager.TrySavePushState,out active))
                    return MailApi.MailQueryResult.Fail("push_save_failed");
                _config=active;
                if(_settingsForm!=null&&_settingsForm.Visible)_settingsForm.UpdatePushEnabled(_config.PushEnabled);
                if(changed)LogService.Info("远程消息推送已"+(_config.PushEnabled?"开启":"关闭")+"。");
                RefreshMenu();
            }
            return new MailApi.MailQueryResult{Ok=true,Connected=_monitor.State==MonitorState.Connected,PushEnabled=_config.PushEnabled,PushConfigured=_config.HasToken};
        }

        private void ShowMailApiInfo()
        {
            if (_mailApi == null) {
                MessageBox.Show("请先在托盘开启邮件只读接口。","邮件接口");
                return;
            }
            var pairing = _mailApi.ActivePairing;
            if(pairing==null)
            {
                var offer=_mailApi.Offer;
                if(offer==null||!offer.CanAttempt){MessageBox.Show("配对信息已提交或失效。如未完成，请关闭接口后重新开启。","邮件接口");return;}
                string data="{\"version\":1,\"host\":\""+_mailApi.BindAddress+"\",\"port\":"+_mailApi.Port+
                    ",\"serverPin\":\""+_mailApi.ServerPin+"\",\"code\":\""+offer.Code+"\",\"expiresUtc\":\""+offer.ExpiresUtc.ToString("o")+"\"}";
                string instructions="首次设备配对（5 分钟内有效）\r\n"
                    +"复制下方完整信息给自己的 AI。让 AI 读取 GitHub 的 docs/AI-INTEGRATION.md 并运行 tools/pair_reader.py。"
                    +"AI 发起请求后，请在本机确认指定设备。不要发给其他人。\r\n\r\n"+data+
                    "\r\n\r\n接入文档：https://github.com/th2006464/OutlookPush-Public/blob/main/docs/AI-INTEGRATION.md";
                using(var form=new Form{Text="首次设备配对",Width=630,Height=300,StartPosition=FormStartPosition.CenterScreen,ShowInTaskbar=false})
                {
                    var textbox=new TextBox{Multiline=true,ReadOnly=true,Dock=DockStyle.Fill,Text=instructions,ScrollBars=ScrollBars.Vertical};
                    var copy=new Button{Text="复制配对信息",Dock=DockStyle.Bottom,Height=36};
                    copy.Click+=(s,e)=>{if(!offer.CanAttempt){copy.Text="已失效";return;}try{Clipboard.SetText(instructions);copy.Text="已复制";}catch{}};
                    var cancel=new Button{Text="取消配对",Dock=DockStyle.Bottom,Height=34};
                    var pairingServer=_mailApi;
                    cancel.Click+=(s,e)=>{if(ReferenceEquals(_mailApi,pairingServer)&&!pairingServer.IsPaired){pairingServer.Dispose();_mailApi=null;_activePairing=null;RefreshMailMenu();}form.Close();};
                    form.Controls.Add(textbox);form.Controls.Add(copy);form.Controls.Add(cancel);
                    using(var watcher=new WinTimer{Interval=300})
                    {
                        watcher.Tick+=(s,e)=>{
                            if(!ReferenceEquals(_mailApi,pairingServer)||offer.Expired&&!pairingServer.IsPaired)
                            {textbox.Text="配对已过期或取消。关闭窗口后重新开启邮件只读接口。";copy.Enabled=false;cancel.Text="关闭";watcher.Stop();}
                            else if(pairingServer.IsPaired)
                            {textbox.Text="配对成功！仅已确认的读取设备可以访问邮件。\r\n读取设备："+pairingServer.ActivePairing.ReaderAddress+
                                "\r\n远程邮件发送 / 回复：关闭\r\n远程消息推送管理：关闭";copy.Enabled=false;cancel.Text="关闭";RefreshMailMenu();watcher.Stop();}
                        };
                        watcher.Start();form.ShowDialog();watcher.Stop();
                    }
                }
                return;
            }
            string text = "地址: https://" + pairing.BindAddress + ":" + pairing.Port +
                "\r\n读取设备: " + pairing.ReaderAddress + "\r\n服务器证书 SHA256 指纹: " + _mailApi.ServerPin +
                "\r\n远程发送 / 回复: " + (_mailApi.ReplyEnabled ? "已开启" : "关闭")+ "\r\n远程消息推送管理: "+(_mailApi.PushManagementEnabled?"已开启":"关闭");
            using (var form = new Form { Text = "邮件接口连接信息", Width=620,Height=220,StartPosition=FormStartPosition.CenterScreen,ShowInTaskbar=false })
            {
                var box = new TextBox { Multiline=true,ReadOnly=true,Dock=DockStyle.Fill,Text=text,ScrollBars=ScrollBars.Vertical };
                var button = new Button { Text="复制连接信息",Dock=DockStyle.Bottom,Height=34 };
                button.Click += (s,e) => { try { Clipboard.SetText(text);button.Text="已复制"; } catch{} };
                form.Controls.Add(box); form.Controls.Add(button);form.ShowDialog();
            }
        }

        #region 生命周期

        private void OnHousekeeping(object sender, EventArgs e)
        {
            if(_mailApi!=null&&_mailApi.PairingExpired){_mailApi.Dispose();_mailApi=null;_activePairing=null;}
            if(_mailApi!=null&&_mailApi.IsPaired&&_activePairing==null)
            {_activePairing=_mailApi.ActivePairing;_tray.ShowBalloonTip(3000,"邮件接口","设备配对成功。",ToolTipIcon.Info);}
            RefreshMailMenu();
            try { _dedupe.TickFlush(); }
            catch (Exception ex) { LogService.Error("维护任务异常。", ex); }
        }

        private void OnApplicationExit(object sender, EventArgs e)
        {
            Shutdown();
        }

        public void ExitApplication()
        {
            Shutdown();
            Application.Exit();
        }

        private void Shutdown()
        {
            try { if (_mailApi != null) { _mailApi.Dispose(); _mailApi = null; } } catch {}
            try
            {
                if (_housekeepingTimer != null)
                {
                    _housekeepingTimer.Stop();
                    _housekeepingTimer.Dispose();
                }
            }
            catch { }

            try { _dedupe.Flush(); } catch { }

            try
            {
                if (_settingsForm != null)
                {
                    _settingsForm.Close();
                    _settingsForm.Dispose();
                    _settingsForm = null;
                }
            }
            catch { }

            try { if(_controlCenter!=null){_controlCenter.Close();_controlCenter=null;} }catch{}

            try
            {
                if (_tray != null)
                {
                    _tray.Visible = false;
                    _tray.Dispose();
                }
            }
            catch { }

            try { if (_monitor != null) _monitor.Dispose(); } catch { }
            try { if (_pushGate != null) _pushGate.Dispose(); } catch { }
            try { if (_pusher != null) _pusher.Dispose(); } catch { }

            LogService.Info("Application exited");
        }

        #endregion

        private static string Shorten(string text, int max)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text.Length <= max ? text : text.Substring(0, max) + "…";
        }
    }

    public static class AppInfo
    {
        public static string Version
        {
            get
            {
                try
                {
                    var asm = System.Reflection.Assembly.GetExecutingAssembly();
                    return asm.GetName().Version.ToString();
                }
                catch
                {
                    return "1.0.0.0";
                }
            }
        }
    }
}
