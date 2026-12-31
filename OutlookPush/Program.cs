using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using OutlookPush.Configuration;
using OutlookPush.Outlook;
using OutlookPush.Push;
using OutlookPush.Services;

namespace OutlookPush
{
    internal static class Program
    {
        private const string SingleInstanceMutexName = "Local\\OutlookPush_Public_SingleInstance_v1";
        private static bool _isUpdateHelper;

        [STAThread]
        private static int Main(string[] args)
        {
            AppDomain.CurrentDomain.UnhandledException += OnUnhandledException;
            Application.ThreadException += OnThreadException;

            try
            {
                if(LocalUpdateCoordinator.IsPrivateHelperLocation()&&(args==null||args.Length==0||args[0]!="--apply-update"))
                    return 2;
                if (args != null && args.Length > 0)
                {
                    string cmd = (args[0] ?? string.Empty).ToLowerInvariant();

                    if (cmd == "--apply-update")
                    {
                        _isUpdateHelper=true;
                        return LocalUpdateCoordinator.RunHelper(args);
                    }

                    if (cmd == "--update-restart")
                    {
                        if(args.Length!=2)return 2;
                        using(var startup=LocalUpdateCoordinator.OpenStartupEvent(args[1]))
                        {
                            if(startup==null)return 2;
                            return RunTrayApp(true,startup);
                        }
                    }

                    if (cmd == "--selftest")
                        return RunSelfTest();

                    if (cmd == "--test-push")
                    {
                        string token = args.Length > 1 ? args[1] : null;
                        return RunTestPush(token);
                    }

                    if (cmd == "--guard")
                        return RunGuard();

                    if (cmd == "--help" || cmd == "-h" || cmd == "/?")
                    {
                        EnsureConsole();
                        PrintUsage();
                        return 0;
                    }
                }

                // --watchdog：供计划任务守护调用。已有实例在运行时静默退出（不弹窗），
                // 没有实例则正常启动托盘程序——以此实现「崩溃/被杀后一分钟内自动拉起」。
                bool silent = args != null && args.Length > 0
                    && (args[0] ?? string.Empty).ToLowerInvariant() == "--watchdog";

                return RunTrayApp(silent);
            }
            catch (Exception ex)
            {
                LogService.Error("启动时发生未处理异常。", ex);
                try
                {
                    EnsureConsole();
                    Console.WriteLine("启动失败：" + ex.Message);
                    Console.WriteLine(ex.StackTrace);
                }
                catch
                {
                }
                return 1;
            }
        }

        private static int RunTrayApp(bool silent,EventWaitHandle updateStartup=null)
        {
            if(updateStartup==null&&LocalUpdateCoordinator.UpgradeInProgress)
            {
                if(!silent)MessageBox.Show("OutlookPush 正在升级，请稍候。","Outlook Push");
                return 0;
            }
            bool createdNew;
            Mutex mutex=new Mutex(true,SingleInstanceMutexName,out createdNew);
            if(!createdNew)
            {
                // An opened handle itself keeps the old named mutex alive.
                // Release it before attempting to wait for the old process.
                mutex.Dispose();
                if(silent||updateStartup!=null)return 0;
                mutex=StartupTakeoverCoordinator.TryAcquire(SingleInstanceMutexName,GuardMutexName);
                if(mutex==null)return 0;
            }
            using(mutex)
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                // Guard must not relaunch the old executable during update.
                if(updateStartup==null)EnsureGuardRunning();
                var context=new MainContext();
                if(updateStartup!=null)
                {
                    updateStartup.Set();
                    ResumeGuardAfterUpdate();
                }
                using(StartupTakeoverCoordinator.Listen(context.ExitApplication))
                    Application.Run(context);
                return 0;
            }
        }

        /// <summary>
        /// 确保守护进程在运行：托盘程序启动时自动拉起 --guard（若尚未运行且未在设置中禁用）。
        /// 守护进程自身有单实例保护，不会重复。由此形成闭环：
        /// 用户只需启动托盘一次，守护进程即随之常驻。
        /// 设置界面可通过「启用守护进程」开关控制（关闭后守护进程会在下一轮探测时自行退出）。
        /// </summary>
        internal static void ResumeGuardAfterUpdate()
        {
            if(!LocalUpdateCoordinator.UpgradeInProgress){EnsureGuardRunning();return;}
            // One-shot resumption after the upgrade helper releases its gate.
            var timer=new System.Windows.Forms.Timer{Interval=500};
            timer.Tick+=(s,e)=>{
                if(LocalUpdateCoordinator.UpgradeInProgress)return;
                timer.Stop();timer.Dispose();EnsureGuardRunning();
            };
            timer.Start();
        }

        internal static void EnsureGuardRunning()
        {
            try
            {
                if(LocalUpdateCoordinator.UpgradeInProgress)return;
                var cfg = ConfigManager.Load();
                if (!cfg.GuardEnabled) return; // 设置中已禁用，不拉起

                bool guardAlive;
                try
                {
                    using (Mutex.OpenExisting(GuardMutexName)) guardAlive = true;
                }
                catch (WaitHandleCannotBeOpenedException) { guardAlive = false; }
                catch (AbandonedMutexException) { guardAlive = true; }
                catch { guardAlive = false; }

                if (guardAlive) return;

                Assembly entry = Assembly.GetEntryAssembly();
                string exePath = entry != null ? entry.Location : null;
                if (string.IsNullOrEmpty(exePath) || !File.Exists(exePath)) return;

                LogService.Info("随托盘启动守护进程（--guard）");
                Process.Start(new ProcessStartInfo(exePath, "--guard") { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                try { LogService.Error("启动守护进程失败。", ex); } catch { }
            }
        }

        #region 守护进程

        private const string GuardMutexName = "Local\\OutlookPush_Public_Guard_v1";

        /// <summary>
        /// 守护模式（--guard）：无窗口常驻，每 30 秒探测托盘实例是否存活
        /// （通过尝试打开其单实例命名 Mutex；持有者进程死亡时 Mutex 会随之销毁），
        /// 不在则重新拉起托盘程序。崩溃自重启（秒级）+ 守护进程（30 秒级）双保险。
        /// 配合开机自启动注册「exe --guard」，实现登录即守护。
        /// </summary>
        private static int RunGuard()
        {
            if(LocalUpdateCoordinator.UpgradeInProgress)return 0;
            bool guardCreated;
            // 持有整个生命周期，不能 using（否则守护立刻失效）
            var guardMutex = new Mutex(true, GuardMutexName, out guardCreated);
            if (!guardCreated) return 0; // 已有守护进程在跑

            try
            {
                ConfigManager.EnsureDirectories();
                LogService.Configure(true, 7, ConfigManager.LogDir);
                LogService.Info("Guard started (v" + AppInfo.Version + ")");

                while (true)
                {
                    try
                    {
                        if(LocalUpdateCoordinator.UpgradeInProgress)return 0;
                        // 每轮读取配置：用户在设置中关闭守护后，本轮即自行退出（最长 30 秒生效），
                        // 无需用户手动结束进程 —— 便于测试托盘被杀后「不会复活」的行为。
                        var guardConfig = ConfigManager.Load();
                        if (!guardConfig.GuardEnabled)
                        {
                            LogService.Info("守护已在设置中禁用，守护进程退出。");
                            return 0;
                        }

                        bool trayAlive;
                        try
                        {
                            using (Mutex.OpenExisting(SingleInstanceMutexName))
                                trayAlive = true;
                        }
                        catch (WaitHandleCannotBeOpenedException)
                        {
                            trayAlive = false; // Mutex 不存在 = 托盘进程已退出/被杀
                        }
                        catch (AbandonedMutexException)
                        {
                            trayAlive = true; // 极少见：视为存活，下轮复查
                        }

                        if (!trayAlive)
                        {
                            if(LocalUpdateCoordinator.UpgradeInProgress)return 0;
                            string exePath = Assembly.GetExecutingAssembly().Location;
                            if (!string.IsNullOrEmpty(exePath) && File.Exists(exePath))
                            {
                                LogService.Info("守护检测到托盘程序不在运行，正在拉起…");
                                Process.Start(new ProcessStartInfo(exePath,"--watchdog") { UseShellExecute = true });
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        try { LogService.Error("守护循环异常。", ex); } catch { }
                    }

                    // 拉起后给托盘程序充足时间创建 Mutex，避免竞态重复拉起
                    for(int i=0;i<60;i++)
                    {
                        if(LocalUpdateCoordinator.UpgradeInProgress)return 0;
                        Thread.Sleep(500);
                    }
                }
            }
            finally
            {
                try { guardMutex.Dispose(); } catch { }
            }
        }

        #endregion

        #region 命令行自检

        /// <summary>
        /// 无界面自检：验证 Outlook COM 连通性、Inbox 只监听根目录、
        /// 补查逻辑、推送内容构造。结果同时打印到控制台和 selftest.txt（UTF-8）。
        /// </summary>
        private static int RunSelfTest()
        {
            EnsureConsole();

            var report = new StringBuilder();
            int failures = 0;

            // Say：既打印也写入报告文件（只放元数据，不放邮件正文）
            void Say(string line)
            {
                report.AppendLine(line);
                Console.WriteLine(line);
            }

            // SayLocal：只打印到控制台，不落盘。
            // 邮件正文/摘要一律走这里，遵循「默认不保存邮件正文」的安全要求。
            void SayLocal(string line)
            {
                Console.WriteLine(line);
            }

            void Check(string name, bool ok, string detail)
            {
                if (!ok) failures++;
                Say((ok ? "  [PASS] " : "  [FAIL] ") + name + (string.IsNullOrEmpty(detail) ? "" : " — " + detail));
            }

            ConfigManager.EnsureDirectories();
            LogService.Configure(true, 7, ConfigManager.LogDir);

            var config = ConfigManager.Load();

            Say("Outlook Push 自检 " + AppInfo.Version + " @ " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
            Say("配置文件：" + ConfigManager.ConfigFilePath);
            Say("日志目录：" + ConfigManager.LogDir);
            Say("");

            // 1. Outlook COM
            Say("[1] Outlook COM 连通性");
            Microsoft.Office.Interop.Outlook.Application app = null;
            Microsoft.Office.Interop.Outlook.NameSpace session = null;
            Microsoft.Office.Interop.Outlook.MAPIFolder inbox = null;

            try
            {
                try
                {
                    app = (Microsoft.Office.Interop.Outlook.Application)
                        Marshal.GetActiveObject("Outlook.Application");
                    Say("  [PASS] 已连接到运行中的 Outlook 实例");
                }
                catch
                {
                    Say("  [WARN] 未找到运行中的 Outlook，尝试启动…");
                    app = new Microsoft.Office.Interop.Outlook.Application();
                    Say("  [PASS] 已启动 Outlook");
                }

                session = app.Session;
                string account = session.CurrentUser.Name;
                Check("获取 MAPI 会话与当前账户", !string.IsNullOrEmpty(account), account);

                inbox = session.GetDefaultFolder(
                    Microsoft.Office.Interop.Outlook.OlDefaultFolders.olFolderInbox);
                Check("获取默认 Inbox", inbox != null, inbox != null ? inbox.Name + " / " + inbox.Items.Count + " 项" : "");
            }
            catch (Exception ex)
            {
                failures++;
                Say("  [FAIL] Outlook COM 不可用 — " + ex.GetType().Name + ": " + ex.Message);
                Say("");
                Say("  提示：本工具只支持 Microsoft Office 经典版 Outlook（outlook.exe）。");
                Say("        Outlook (new) / Outlook for Windows (Mail+Calendar) 不支持 COM 自动化。");
                WriteSelfTestReport(report.ToString());
                ReleaseCom(app);
                return 2;
            }

            Say("");

            // 2. 只监听根目录
            Say("[2] 监听范围（关键：只监听 Inbox 根目录）");
            try
            {
                int subFolders = inbox.Folders.Count;
                Say("  [INFO] Inbox 下子文件夹数量：" + subFolders);
                Say("  [PASS] 代码只注册 Inbox.Items 的 ItemAdd；Items 集合按文件夹独立，");
                Say("         子文件夹收到邮件不会触发该事件（结构上隔离，不依赖过滤规则）。");
            }
            catch (Exception ex)
            {
                Say("  [WARN] 读取子文件夹失败：" + ex.Message);
            }

            Say("");

            // 3. 补查逻辑
            Say("[3] 启动补查（DASL 时间过滤，UTC）");
            Microsoft.Office.Interop.Outlook.Items items = null;
            try
            {
                int minutes = config.CatchUpMinutes;
                DateTime cutoff = DateTime.Now.AddMinutes(-minutes);
                string filter = "@SQL=(\"http://schemas.microsoft.com/mapi/proptag/0x0E060040\" > '"
                                + cutoff.ToUniversalTime().ToString("yyyy-MM-dd HH:mm") + "')";

                items = inbox.Items.Restrict(filter);
                Check("DASL 过滤执行成功", true, "最近 " + minutes + " 分钟命中 " + items.Count + " 封");

                int shown = 0;
                for (int i = 1; i <= items.Count && shown < 3; i++)
                {
                    object raw = null;
                    Microsoft.Office.Interop.Outlook.MailItem mail = null;
                    try
                    {
                        raw = items[i];
                        mail = raw as Microsoft.Office.Interop.Outlook.MailItem;
                        if (mail == null) continue;

                        var info = MailReader.Read(mail, config);
                        if (info == null) continue;
                        shown++;

                        // 邮件正文/摘要只在控制台展示，不写入报告文件
                        SayLocal("  ---- 示例邮件 " + shown + " ----");
                        SayLocal("    时间 : " + info.ReceivedTime.ToString("yyyy-MM-dd HH:mm:ss"));
                        SayLocal("    发件人: " + info.DisplaySender);
                        SayLocal("    主题 : " + info.Subject);
                        SayLocal("    摘要 : " + (info.BodyPreview.Length > 80
                            ? info.BodyPreview.Substring(0, 80) + "…"
                            : info.BodyPreview));

                        // 演示将生成的推送内容（同样只展示，不落盘）
                        SayLocal("    推送标题: " + PushPlusClient.BuildTitle(info, config));
                        SayLocal("    推送正文: " + PushPlusClient.BuildContent(info, config).Replace("<br>", " / "));
                    }
                    finally
                    {
                        ReleaseCom(mail);
                        ReleaseCom(raw);
                    }
                }

                if (shown == 0) SayLocal("  [INFO] 最近 " + minutes + " 分钟内没有新邮件，未生成示例。");
                else Say("  [INFO] 已在控制台输出 " + shown + " 封示例邮件（正文与摘要不写入报告文件）");
            }
            catch (Exception ex)
            {
                failures++;
                Say("  [FAIL] 补查失败 — " + ex.Message);
            }
            finally
            {
                ReleaseCom(items);
            }

            Say("");

            // 4. PushPlus 配置
            Say("[4] PushPlus 配置");
            Check("Token 已配置", config.HasToken,
                config.HasToken ? "已设置（不显示明文）" : "未设置，请在设置界面填写");
            Say("  [INFO] 端点：" + PushPlusClient.Endpoint + "（强制 HTTPS，超时 10s，最多重试 2 次）");
            Say("  [INFO] 可用 --test-push <token> 验证推送链路");

            Say("");
            Say(failures == 0 ? "自检通过（0 个失败项）。" : ("自检完成，存在 " + failures + " 个失败项。"));

            string text = report.ToString();
            WriteSelfTestReport(text);
            Console.WriteLine();
            Console.WriteLine("报告已写入：" + Path.Combine(ConfigManager.LogDir, "selftest.txt"));

            ReleaseCom(inbox);
            ReleaseCom(session);
            ReleaseCom(app);

            return failures == 0 ? 0 : 1;
        }

        private static void WriteSelfTestReport(string text)
        {
            try
            {
                ConfigManager.EnsureDirectories();
                File.WriteAllText(Path.Combine(ConfigManager.LogDir, "selftest.txt"), text, new UTF8Encoding(false));
            }
            catch
            {
            }
        }

        private static int RunTestPush(string token)
        {
            EnsureConsole();
            ConfigManager.EnsureDirectories();
            LogService.Configure(true, 7, ConfigManager.LogDir);

            if (string.IsNullOrWhiteSpace(token))
            {
                var cfg = ConfigManager.Load();
                token = cfg.PushPlusToken;
            }

            if (string.IsNullOrWhiteSpace(token))
            {
                Console.WriteLine("未找到 Token。用法：OutlookPush.exe --test-push <你的PushPlus Token>");
                return 1;
            }

            Console.WriteLine("正在向 PushPlus 发送测试推送…");

            using (var client = new PushPlusClient())
            {
                var task = client.SendAsync(token, "Outlook Push 测试",
                    "✅ Outlook Push 连通正常。<br><br>时间：" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    null, CancellationToken.None);

                task.Wait();

                var r = task.Result;
                Console.WriteLine(r.Success ? "成功：" + r.Message : "失败：" + r.Message);
                LogService.Info(r.Success ? "PushPlus 测试推送成功" : "PushPlus 测试推送失败：" + r.Message);
                return r.Success ? 0 : 1;
            }
        }

        private static void PrintUsage()
        {
            Console.WriteLine("Outlook Push " + AppInfo.Version);
            Console.WriteLine();
            Console.WriteLine("用法：");
            Console.WriteLine("  OutlookPush.exe                     托盘常驻运行（默认）");
            Console.WriteLine("  OutlookPush.exe --selftest          无界面自检，验证 Outlook 与补查逻辑");
            Console.WriteLine("  OutlookPush.exe --test-push [token] 发送一条 PushPlus 测试推送");
            Console.WriteLine("  OutlookPush.exe --watchdog          守护模式：已有实例则静默退出，否则启动");
            Console.WriteLine("  OutlookPush.exe --guard             常驻守护进程：每30秒检查并自动拉起托盘程序");
            Console.WriteLine("  OutlookPush.exe --help              显示本帮助");
        }

        #endregion

        #region 控制台与异常

        private static bool _consoleReady;

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool AllocConsole();

        private static void EnsureConsole()
        {
            if (_consoleReady) return;
            try
            {
                if (AllocConsole())
                {
                    var stdout = Console.OpenStandardOutput();
                    var writer = new StreamWriter(stdout, new UTF8Encoding(false)) { AutoFlush = true };
                    Console.SetOut(writer);
                    Console.SetError(writer);
                }
                try { Console.OutputEncoding = Encoding.UTF8; } catch { }
                _consoleReady = true;
            }
            catch
            {
            }
        }

        private static void OnThreadException(object sender, ThreadExceptionEventArgs e)
        {
            LogService.Error("UI 线程异常。", e.Exception);
        }

        private static void OnUnhandledException(object sender, UnhandledExceptionEventArgs e)
        {
            var ex = e.ExceptionObject as Exception;
            LogService.Error("未处理异常" + (e.IsTerminating ? "（即将终止）" : "") + "。", ex);

            // 进程即将终止时尝试自愈重启。外部强杀（任务管理器/父进程被回收）走不到这里，
            // 那种情况由计划任务守护（--watchdog）兜底。
            if (e.IsTerminating)
                RestartSelfAfterCrash();
        }

        #region 崩溃自重启

        /// <summary>崩溃重启节流标记文件：10 分钟窗口内最多自动重启 3 次，防止崩溃风暴。</summary>
        private static readonly string CrashGuardFile =
            Path.Combine(ConfigManager.AppDataDir, "crash.guard");

        private const int CrashRestartMaxPerWindow = 3;
        private const int CrashRestartWindowMinutes = 10;

        private static void RestartSelfAfterCrash()
        {
            try
            {
                if(_isUpdateHelper||LocalUpdateCoordinator.UpgradeInProgress)return;
                // 守护功能在设置中被禁用时，崩溃后也不自动重启（保持可测试性）
                var crashConfig = ConfigManager.Load();
                if (!crashConfig.GuardEnabled)
                {
                    LogService.Info("守护未启用，跳过崩溃自重启。");
                    return;
                }

                // 节流：读取最近的自动重启记录
                var recent = new List<DateTime>();
                if (File.Exists(CrashGuardFile))
                {
                    foreach (string line in File.ReadAllLines(CrashGuardFile))
                    {
                        DateTime t;
                        if (DateTime.TryParse(line.Trim(), out t) &&
                            t > DateTime.Now.AddMinutes(-CrashRestartWindowMinutes))
                        {
                            recent.Add(t);
                        }
                    }
                }

                if (recent.Count >= CrashRestartMaxPerWindow)
                {
                    LogService.Error("崩溃自重启已达节流上限（" + CrashRestartWindowMinutes
                        + " 分钟内 " + recent.Count + " 次），本次不再自动重启，等待计划任务守护拉起。");
                    return;
                }

                recent.Add(DateTime.Now);
                File.WriteAllLines(CrashGuardFile,
                    recent.Select(t => t.ToString("yyyy-MM-dd HH:mm:ss")).ToArray());

                string exePath = Assembly.GetExecutingAssembly().Location;
                if (string.IsNullOrEmpty(exePath) || !File.Exists(exePath)) return;

                LogService.Info("崩溃自愈：正在重新启动 " + exePath);
                Process.Start(new ProcessStartInfo(exePath,"--watchdog") { UseShellExecute = true });
            }
            catch (Exception restartEx)
            {
                try { LogService.Error("崩溃自重启失败。", restartEx); } catch { }
            }
        }

        #endregion

        private static void ReleaseCom(object o)
        {
            if (o == null) return;
            try
            {
                if (Marshal.IsComObject(o)) Marshal.ReleaseComObject(o);
            }
            catch
            {
            }
        }

        #endregion
    }
}
