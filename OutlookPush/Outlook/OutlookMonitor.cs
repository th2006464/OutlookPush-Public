using System;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32;
using OutlookPush.Configuration;
using OutlookPush.Services;
using OL = Microsoft.Office.Interop.Outlook;

namespace OutlookPush.Outlook
{
    public enum MonitorState
    {
        Disconnected,
        Connecting,
        Connected
    }

    /// <summary>
    /// Outlook Inbox 根目录监听。
    ///
    /// 设计要点：
    /// 1. 事件驱动：只注册 Inbox.Items 的 ItemAdd，绝不做高频轮询。
    /// 2. 只监听 Inbox 根目录：Items 集合是按文件夹独立的，
    ///    Inbox 下任何子文件夹收到邮件都不会触发这里的 ItemAdd。
    /// 3. COM 生命周期：Application / NameSpace / MAPIFolder / Items 全部保存为字段强引用，
    ///    否则被 GC 回收后事件会静默失效。
    /// 4. ItemAdd 回调运行在 Outlook 的 STA 事件线程上，只做「取数据 + 释放 COM + 抛事件」，
    ///    任何耗时操作（推送、补查）都不在该线程执行，也绝不让异常冒泡回 COM。
    /// 5. 断线：Quit 事件 + COMException 识别 + 定时重连 + 睡眠唤醒恢复。
    /// </summary>
    public sealed class OutlookMonitor : IDisposable
    {
        /// <summary>DASL 过滤用的 PR_MESSAGE_DELIVERY_TIME。
        /// 实测：用 @SQL= 过滤 PT_SYSTIME 类型时，时间字符串必须用 UTC 才会命中。</summary>
        private const string DeliveryTimeProptag =
            "http://schemas.microsoft.com/mapi/proptag/0x0E060040";

        /// <summary>单次补查最多处理的邮件数，防止长时间睡眠后一次性狂推。</summary>
        private const int MaxCatchUpItems = 50;

        public event EventHandler<MailInfo> MailReceived;
        public event EventHandler<MonitorState> StateChanged;
        public event EventHandler<string> StatusMessage;

        /// <summary>补查开始。首次运行时可用于建立去重基线。</summary>
        public event EventHandler CatchUpStarted;

        /// <summary>补查结束（无论成功失败）。</summary>
        public event EventHandler CatchUpFinished;

        private readonly Func<AppConfig> _configProvider;
        private readonly SynchronizationContext _uiContext;

        private OL.Application _app;
        private OL.NameSpace _session;
        private OL.MAPIFolder _inbox;
        private OL.Items _inboxItems;
        private bool _quitHooked;

        private MonitorState _state = MonitorState.Disconnected;
        private volatile bool _disposed;
        private int _scanRunning;
        private readonly object _connectLock = new object();

        private Timer _reconnectTimer;
        private bool _reconnectScheduled;

        public OutlookMonitor(Func<AppConfig> configProvider)
        {
            _configProvider = configProvider ?? (() => AppConfig.CreateDefault());

            _uiContext = SynchronizationContext.Current;
            if (_uiContext == null)
            {
                // 在 Application.Run 之前构造时可能还没有 WinForms 同步上下文，
                // 显式装一个，保证后续能把 COM 操作封送回这个 STA 线程。
                SynchronizationContext.SetSynchronizationContext(new System.Windows.Forms.WindowsFormsSynchronizationContext());
                _uiContext = SynchronizationContext.Current;
            }

            SystemEvents.PowerModeChanged += OnPowerModeChanged;
        }

        // Called from the same WinForms STA thread as the existing COM monitor.
        private readonly MailApi.OutlookMailLearning _learningRead=new MailApi.OutlookMailLearning();
        internal MailApi.MailQueryResult QueryReadOnly(MailApi.MailRequest request)
        {
            if (request.IsHealth)
                return new MailApi.MailQueryResult { Ok = true, Connected = !_disposed && _state == MonitorState.Connected && _session != null, LearningRead=new[]{"stats","index_snapshot","body_chunks"} };
            if (_disposed || _state != MonitorState.Connected)
                return MailApi.MailQueryResult.Fail("outlook_not_connected");
            if(request.Kind!=null)return _learningRead.Run(_session,request);
            return MailApi.OutlookMailQuery.Run(_session, request);
        }

        internal MailApi.ReplyTarget InspectReply(string entryId,string mode,string quoteMode)
        {
            if(_disposed||_state!=MonitorState.Connected||_session==null)
                throw new MailApi.ReplyFailure("outlook_not_connected");
            return MailApi.OutlookMailReply.Inspect(_session,entryId,mode,quoteMode);
        }

        internal void SubmitReply(MailApi.ReplyTarget target,string body)
        {
            if(_disposed||_state!=MonitorState.Connected||_session==null)
                throw new MailApi.ReplyFailure("outlook_not_connected");
            MailApi.OutlookMailReply.Submit(_session,target,body);
        }

        internal MailApi.ReplyTarget InspectCompose(string to,string cc,string subject)
        {
            if(_disposed||_state!=MonitorState.Connected||_session==null)throw new MailApi.ReplyFailure("outlook_not_connected");
            return MailApi.OutlookMailCompose.Inspect(_session,to,cc,subject);
        }
        internal void SubmitCompose(MailApi.ReplyTarget target,string body)
        {
            if(_disposed||_state!=MonitorState.Connected||_session==null)throw new MailApi.ReplyFailure("outlook_not_connected");
            MailApi.OutlookMailCompose.Submit(_session,target,body);
        }

        public MonitorState State
        {
            get { return _state; }
        }

        public DateTime LastMailTime { get; private set; }

        public string MonitoredFolder
        {
            get
            {
                try { return _inbox != null ? _inbox.Name : "Inbox"; }
                catch { return "Inbox"; }
            }
        }

        #region 连接管理

        public void Start()
        {
            Connect();
        }

        public void Reconnect()
        {
            Log("手动请求重新连接 Outlook");
            DisconnectInternal();
            Connect();
        }

        /// <summary>必须在 UI（STA，带消息泵）线程上执行：ItemAdd 事件需要消息泵才能送达。</summary>
        private void Connect()
        {
            if (_disposed) return;

            lock (_connectLock)
            {
                if (_state == MonitorState.Connected || _state == MonitorState.Connecting)
                {
                    if (_state == MonitorState.Connecting) return;
                }
            }

            CancelReconnect();
            SetState(MonitorState.Connecting);

            try
            {
                ReleaseOutlookObjects();

                OL.Application app;
                if (!TryGetApplication(out app))
                {
                    Log("Outlook 未运行，等待其启动后自动连接");
                    SetState(MonitorState.Disconnected);
                    ScheduleReconnect();
                    return;
                }

                _app = app;

                try
                {
                    ((OL.ApplicationEvents_11_Event)_app).Quit += OnOutlookQuit;
                    _quitHooked = true;
                }
                catch (Exception ex)
                {
                    // 挂钩失败不影响主流程，只是少了主动感知退出的能力
                    Log("未能挂接 Outlook 退出事件：" + ex.Message);
                }

                _session = _app.Session;

                // 取一次账户名，作为 COM 通道真正可用的验证
                string account = SafeGetAccountName();
                Log("Outlook connected" + (string.IsNullOrEmpty(account) ? "" : " (" + account + ")"));

                _inbox = _session.GetDefaultFolder(OL.OlDefaultFolders.olFolderInbox);
                if (_inbox == null) throw new InvalidOperationException("无法获取默认收件箱（Inbox）。");

                _inboxItems = _inbox.Items;
                if (_inboxItems == null) throw new InvalidOperationException("无法获取 Inbox.Items。");

                // 只注册根目录这一层；不遍历、不递归 Inbox.Folders
                _inboxItems.ItemAdd += OnInboxItemAdd;

                Log("Inbox listener started: " + _inbox.Name + "（仅根目录）");
                SetState(MonitorState.Connected);

                StartCatchUpScan();
            }
            catch (Exception ex)
            {
                Log("连接 Outlook 失败：" + ex.Message);
                LogException(ex);
                ReleaseOutlookObjects();
                SetState(MonitorState.Disconnected);
                ScheduleReconnect();
            }
        }

        private bool TryGetApplication(out OL.Application app)
        {
            app = null;

            try
            {
                app = (OL.Application)Marshal.GetActiveObject("Outlook.Application");
                if (app != null) return true;
            }
            catch (COMException)
            {
                app = null;
            }
            catch (Exception)
            {
                app = null;
            }

            if (_configProvider().LaunchOutlookIfNotRunning)
            {
                try
                {
                    Log("Outlook 未运行，按设置尝试启动 Outlook");
                    app = new OL.Application();
                    return app != null;
                }
                catch (Exception ex)
                {
                    Log("启动 Outlook 失败：" + ex.Message);
                    app = null;
                }
            }

            return false;
        }

        private string SafeGetAccountName()
        {
            OL.Recipient user = null;
            try
            {
                if (_session == null) return string.Empty;
                user = _session.CurrentUser;
                if (user == null) return string.Empty;
                return user.Name;
            }
            catch
            {
                return string.Empty;
            }
            finally
            {
                ReleaseCom(user);
            }
        }

        /// <summary>主动断开（Outlook 退出或发现 COM 失效时调用）。</summary>
        private void DisconnectInternal()
        {
            _learningRead.Clear();
            ReleaseOutlookObjects();
            SetState(MonitorState.Disconnected);
        }

        private void OnOutlookQuit()
        {
            Log("Outlook connection lost（Outlook 已退出）");
            Post(() =>
            {
                DisconnectInternal();
                ScheduleReconnect();
            });
        }

        #endregion

        #region ItemAdd 事件

        /// <summary>
        /// Inbox 根目录新增项目。运行在 Outlook 的 STA 事件线程上——
        /// 必须快速返回，且不能抛出任何异常回 COM。
        /// </summary>
        private void OnInboxItemAdd(object item)
        {
            try
            {
                var mail = item as OL.MailItem;
                if (mail == null)
                {
                    // 会议邀请、回执等非邮件项目：直接释放，不做处理
                    ReleaseCom(item);
                    return;
                }

                MailInfo info;
                try
                {
                    info = MailReader.Read(mail, _configProvider());
                }
                finally
                {
                    // 读完立刻释放，绝不长期持有 MailItem COM 对象
                    ReleaseCom(mail);
                }

                if (info == null) return;

                if (info.ReceivedTime > LastMailTime) LastMailTime = info.ReceivedTime;

                Log("New mail: " + info.DisplaySender + " / " + TrimForLog(info.Subject, 60));

                var handler = MailReceived;
                if (handler != null) handler(this, info);
            }
            catch (Exception ex)
            {
                LogException(ex);
            }
        }

        #endregion

        #region 启动 / 重连补查

        /// <summary>
        /// 启动、重连、唤醒后的可靠性补偿：扫一遍最近 N 分钟到达 Inbox 根目录的邮件。
        /// 在独立的 STA 线程上执行，避免阻塞 UI 线程和 Outlook 事件线程。
        /// 这不是轮询——只在连接成功时跑一次，且有并发保护。
        /// </summary>
        public void StartCatchUpScan()
        {
            if (_disposed) return;
            if (Interlocked.CompareExchange(ref _scanRunning, 1, 0) != 0) return;

            var t = new Thread(CatchUpWorker);
            t.IsBackground = true;
            t.SetApartmentState(ApartmentState.STA);
            t.Name = "OutlookPush.CatchUp";
            t.Start();
        }

        private void CatchUpWorker()
        {
            var config = _configProvider();
            int minutes = config.CatchUpMinutes;
            if (minutes < 1) minutes = 10;
            DateTime cutoff = DateTime.Now.AddMinutes(-minutes);

            OL.Application app = null;
            OL.NameSpace session = null;
            OL.MAPIFolder inbox = null;
            OL.Items items = null;

            try
            {
                // 该线程独立 attach 同一个 Outlook 实例（进程外 COM，安全）
                try
                {
                    app = (OL.Application)Marshal.GetActiveObject("Outlook.Application");
                }
                catch
                {
                    Log("补查跳过：当前 Outlook 不可用");
                    return;
                }

                session = app.Session;
                inbox = session.GetDefaultFolder(OL.OlDefaultFolders.olFolderInbox);

                RaiseCatchUpStarted();

                bool sortedFallback = false;
                try
                {
                    string filter = "@SQL=(\"" + DeliveryTimeProptag + "\" > '"
                                    + cutoff.ToUniversalTime().ToString("yyyy-MM-dd HH:mm") + "')";
                    items = inbox.Items.Restrict(filter);
                }
                catch (Exception ex)
                {
                    Log("DASL 过滤不可用，改用排序遍历：" + ex.Message);
                    sortedFallback = true;
                    items = inbox.Items;
                    items.Sort("[ReceivedTime]", true);
                }

                int scanned = 0;
                int found = 0;

                for (int i = 1; i <= items.Count; i++)
                {
                    if (_disposed) break;
                    if (found >= MaxCatchUpItems) break;

                    object raw = null;
                    OL.MailItem mail = null;
                    try
                    {
                        raw = items[i];
                        mail = raw as OL.MailItem;
                        if (mail == null) continue;

                        scanned++;

                        DateTime received;
                        try { received = mail.ReceivedTime; }
                        catch { continue; }

                        if (received < cutoff)
                        {
                            // 只有排序遍历模式下才能提前退出（结果已按时间倒序）
                            if (sortedFallback) break;
                            continue;
                        }

                        var info = MailReader.Read(mail, config);
                        if (info == null) continue;

                        if (info.ReceivedTime > LastMailTime) LastMailTime = info.ReceivedTime;

                        found++;
                        var handler = MailReceived;
                        if (handler != null) handler(this, info);
                    }
                    catch (Exception ex)
                    {
                        LogException(ex);
                        // 单封异常不影响继续
                    }
                    finally
                    {
                        ReleaseCom(mail);
                        ReleaseCom(raw);
                    }
                }

                if (found > 0)
                    Log("补查完成：最近 " + minutes + " 分钟内发现 " + found + " 封未处理邮件（扫描 " + scanned + " 项）");
                else
                    Log("补查完成：最近 " + minutes + " 分钟内无新邮件");
            }
            catch (Exception ex)
            {
                Log("补查失败：" + ex.Message);
                LogException(ex);

                if (IsDisconnectedError(ex))
                {
                    Post(() =>
                    {
                        DisconnectInternal();
                        ScheduleReconnect();
                    });
                }
            }
            finally
            {
                ReleaseCom(items);
                ReleaseCom(inbox);
                ReleaseCom(session);
                ReleaseCom(app);
                Interlocked.Exchange(ref _scanRunning, 0);
                RaiseCatchUpFinished();
            }
        }

        private void RaiseCatchUpStarted()
        {
            var h = CatchUpStarted;
            if (h == null) return;
            try { h(this, EventArgs.Empty); } catch { }
        }

        private void RaiseCatchUpFinished()
        {
            var h = CatchUpFinished;
            if (h == null) return;
            try { h(this, EventArgs.Empty); } catch { }
        }

        #endregion

        #region 重连调度

        private void ScheduleReconnect()
        {
            if (_disposed) return;
            if (_reconnectScheduled) return;

            _reconnectScheduled = true;
            int seconds = _configProvider().ReconnectSeconds;
            if (seconds < 10) seconds = 10;

            Log("将在 " + seconds + " 秒后尝试重新连接 Outlook");

            if (_reconnectTimer == null)
                _reconnectTimer = new Timer(OnReconnectTick, null, Timeout.Infinite, Timeout.Infinite);

            try { _reconnectTimer.Change(seconds * 1000, Timeout.Infinite); }
            catch (ObjectDisposedException) { }
        }

        private void CancelReconnect()
        {
            _reconnectScheduled = false;
            if (_reconnectTimer != null)
            {
                try { _reconnectTimer.Change(Timeout.Infinite, Timeout.Infinite); }
                catch (ObjectDisposedException) { }
            }
        }

        private void OnReconnectTick(object state)
        {
            _reconnectScheduled = false;
            if (_disposed) return;

            if (_state == MonitorState.Connected)
            {
                CancelReconnect();
                return;
            }

            Log("Outlook reconnecting");
            Post(Connect);
        }

        private void OnPowerModeChanged(object sender, PowerModeChangedEventArgs e)
        {
            if (e.Mode != PowerModes.Resume) return;

            Log("系统从睡眠恢复，重新检查 Outlook 连接");
            Post(() =>
            {
                DisconnectInternal();
                Connect();
            });
        }

        #endregion

        #region COM 辅助

        private void ReleaseOutlookObjects()
        {
            if (_inboxItems != null)
            {
                try { _inboxItems.ItemAdd -= OnInboxItemAdd; } catch { }
                ReleaseCom(_inboxItems);
                _inboxItems = null;
            }

            if (_app != null && _quitHooked)
            {
                try { ((OL.ApplicationEvents_11_Event)_app).Quit -= OnOutlookQuit; } catch { }
                _quitHooked = false;
            }

            ReleaseCom(_inbox); _inbox = null;
            ReleaseCom(_session); _session = null;
            ReleaseCom(_app); _app = null;
        }

        private static void ReleaseCom(object comObject)
        {
            if (comObject == null) return;
            try
            {
                if (Marshal.IsComObject(comObject))
                    Marshal.ReleaseComObject(comObject);
            }
            catch
            {
            }
        }

        /// <summary>判断异常是否代表 Outlook/COM 通道已经断开。</summary>
        private static bool IsDisconnectedError(Exception ex)
        {
            if (ex is InvalidComObjectException) return true;

            var com = ex as COMException;
            if (com == null)
            {
                var inner = ex.InnerException as COMException;
                if (inner != null) com = inner;
            }
            if (com == null) return false;

            return IsDisconnectedHResult(com.ErrorCode);
        }

        private static bool IsDisconnectedHResult(int hresult)
        {
            return hresult == unchecked((int)0x800706BA)   // RPC_S_SERVER_UNAVAILABLE
                || hresult == unchecked((int)0x800706BE)   // RPC_S_CALL_FAILED
                || hresult == unchecked((int)0x800706BF)   // RPC_S_UNKNOWN_IF
                || hresult == unchecked((int)0x80010108)   // RPC_E_DISCONNECTED
                || hresult == unchecked((int)0x8001010D)   // RPC_E_CANTCALLOUT_ININPUTSYNCCALL
                || hresult == unchecked((int)0x8001010E)   // RPC_E_WRONG_THREAD
                || hresult == unchecked((int)0x800401FD)   // CO_E_OBJNOTCONNECTED
                || hresult == unchecked((int)0x8000FFFF)   // E_UNEXPECTED（Outlook 关闭瞬间常见）
                || hresult == unchecked((int)0x80004005);  // E_FAIL
        }

        #endregion

        #region 线程封送与状态

        /// <summary>把操作封送回构造时所在的 UI（STA）线程。</summary>
        private void Post(Action action)
        {
            if (action == null) return;

            var ctx = _uiContext;
            if (ctx == null)
            {
                try { action(); } catch (Exception ex) { LogException(ex); }
                return;
            }

            try
            {
                ctx.Post(_ =>
                {
                    if (_disposed) return;
                    try { action(); }
                    catch (Exception ex) { LogException(ex); }
                }, null);
            }
            catch (Exception ex)
            {
                LogException(ex);
            }
        }

        private void SetState(MonitorState newState)
        {
            if (_state == newState) return;
            _state = newState;

            var handler = StateChanged;
            if (handler != null)
            {
                try { handler(this, newState); }
                catch { }
            }
        }

        private void Log(string message)
        {
            LogService.Info(message);
            var handler = StatusMessage;
            if (handler != null)
            {
                try { handler(this, message); }
                catch { }
            }
        }

        private void LogException(Exception ex)
        {
            LogService.Error("Outlook 监听异常：" + ex.Message, ex);
        }

        private static string TrimForLog(string text, int max)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text.Length <= max ? text : text.Substring(0, max) + "…";
        }

        #endregion

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _learningRead.Clear();

            try { SystemEvents.PowerModeChanged -= OnPowerModeChanged; } catch { }

            if (_reconnectTimer != null)
            {
                try { _reconnectTimer.Dispose(); } catch { }
                _reconnectTimer = null;
            }

            try { ReleaseOutlookObjects(); } catch { }

            MailReceived = null;
            StateChanged = null;
            StatusMessage = null;
        }
    }
}
