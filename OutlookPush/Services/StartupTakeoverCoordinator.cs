using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Management;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using OutlookPush.Configuration;

namespace OutlookPush.Services
{
    // Manual launch only. Never terminates a process by name or calls Kill.
    // A signed, same-user/session, older release may be asked to exit normally.
    // An uncooperative legacy release can be closed with its existing tray menu.
    internal static class StartupTakeoverCoordinator
    {
        private const uint TokenQuery=0x0008;
        private const uint ErrorMoreData=234;

        private sealed class Candidate
        {
            public readonly StartupIdentity Identity;
            public readonly string Path;
            public Candidate(StartupIdentity identity,string path){Identity=identity;Path=path;}
        }

        internal static Mutex TryAcquire(string trayMutexName,string guardMutexName)
        {
            List<Candidate> before=null;
            Mutex gate=null;
            Mutex tray=null;
            Candidate recover=null;
            try
            {
                var current=CurrentIdentity();
                if(current==null||LocalUpdateCoordinator.UpgradeInProgress)return null;
                var manifests=ReadPriorManifests();
                before=FindOlder(current,manifests);
                if(before.Count==0)
                {
                    MessageBox.Show("Outlook Push 已经在运行，或无法确认现有程序为同一产品的已验证旧版。请查看系统托盘图标。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return null;
                }
                if(MessageBox.Show("检测到已验证的较早版本 OutlookPush 正在运行。\r\n\r\n是否正常退出旧版并启动 v"+current.Version.ToString(3)+"？\r\n请先保存旧版设置。本操作不会强制结束进程，也不会覆盖配置。","Outlook Push · 新版接管",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)
                    return null;

                var recoveryCandidates=before.FindAll(x=>HasCooperativeListener(x.Identity)||HasTrayCommandLine(x.Identity.Pid));
                if(recoveryCandidates.Count==1)recover=recoveryCandidates[0];
                gate=LocalUpdateCoordinator.TryAcquireTakeoverGate();
                if(gate==null)
                {
                    MessageBox.Show("OutlookPush 正在执行另一场升级，请稍候。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return null;
                }
                // Existing old guard/watchdog and crash recovery check this
                // gate. Wait for the guard to exit cooperatively first.
                if(!WaitAbsent(guardMutexName,TimeSpan.FromSeconds(40)))
                {
                    MessageBox.Show("旧版守护进程未正常退出，未尝试结束旧版。请稍后重试。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                    return null;
                }

                // If old tray already exited, reserve its mutex before releasing
                // the gate. A competing process must never start alongside us.
                tray=AcquireTray(trayMutexName);
                if(tray!=null)return tray;

                var after=FindOlder(current,manifests);
                // A guard may release its mutex just before the process object
                // disappears. Briefly settle to avoid counting that exiting guard.
                var settle=Stopwatch.StartNew();
                while(after.Count>1&&settle.Elapsed<TimeSpan.FromSeconds(3))
                {Thread.Sleep(100);after=FindOlder(current,manifests);}
                // The old guard is gone. Require exactly ONE already-observed,
                // signed older candidate. No unrelated/equal/newer process is
                // touched, even if its executable has the same filename.
                if(after.Count!=1||!before.Exists(x=>SameIdentity(x,after[0])))
                {
                    MessageBox.Show("无法唯一确认正在运行的旧版托盘进程，未执行自动退出。请先在旧版托盘菜单选择「退出」，再启动新版。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                    return null;
                }
                var old=after[0];
                if(HasCooperativeListener(old.Identity)||HasTrayCommandLine(old.Identity.Pid))recover=old;
                bool requested=false;
                if(StillSame(old,current,manifests))
                {
                    // Newer builds listen on a per-process exit event.
                    requested=TryCooperativeRequest(old.Identity);
                    // Legacy builds do not expose an exit IPC or main window.
                    // Restart Manager is a supported graceful fallback, with
                    // exactly one PID+creation-time registered (NOT a file).
                    if(!requested)requested=TryRequestLegacyShutdown(old,current,manifests);
                }
                if(requested)WaitExited(old.Identity,TimeSpan.FromSeconds(12));
                if(!IsExited(old.Identity))
                {
                    if(MessageBox.Show("旧版未能自动正常退出。请保存设置，然后在旧版系统托盘菜单中选择「退出」。完成后点击确定，新版将继续启动。\r\n如果不方便，请点击取消。","Outlook Push · 旧版退出",MessageBoxButtons.OKCancel,MessageBoxIcon.Information,MessageBoxDefaultButton.Button2)!=DialogResult.OK)
                        return null;
                    if(!WaitExited(old.Identity,TimeSpan.FromSeconds(20)))
                    {
                        MessageBox.Show("仍检测到旧版正在运行，未启动第二个实例。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                        return null;
                    }
                }
                // Do not force a takeover even if the process is unavailable:
                // the original single-instance mutex must actually be gone.
                var sw=Stopwatch.StartNew();
                while(sw.Elapsed<TimeSpan.FromSeconds(5))
                {
                    tray=AcquireTray(trayMutexName);
                    if(tray!=null)return tray;
                    Thread.Sleep(100);
                }
                MessageBox.Show("旧版退出后仍有其他实例或锁存在，未启动新版。请查看系统托盘。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                return null;
            }
            catch(Exception)
            {
                MessageBox.Show("无法安全接管旧版，未强制退出任何程序。请查看系统托盘。","Outlook Push",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                return null;
            }
            finally
            {
                if(gate!=null)
                {
                    gate.Dispose();
                    // A cancelled or failed attempt may already have stopped
                    // the old guard. Restore it only if the same verified old
                    // process remains alive and guard was enabled in its config.
                    if(tray==null&&recover!=null&&!IsExited(recover.Identity))
                    {
                        try
                        {
                            var current=CurrentIdentity();
                            if(current!=null&&StillSame(recover,current,ReadPriorManifests())&&
                                ConfigManager.Load().GuardEnabled&&WaitAbsent(guardMutexName,TimeSpan.Zero)&&
                                !LocalUpdateCoordinator.UpgradeInProgress)
                                Process.Start(new ProcessStartInfo(recover.Path,"--guard"){UseShellExecute=true});
                        }
                        catch{ }
                    }
                }
            }
        }

        // The active tray owns this listener for its lifetime. Its normal
        // application-exit path disposes the API, monitor, tray and state. If
        // settings or another forms-based dialog is open, defer until closed.
        internal static IDisposable Listen(Action exit)
        {
            EventWaitHandle request=null;
            System.Windows.Forms.Timer timer=null;
            try
            {
                var self=CurrentIdentity();if(self==null)return null;
                bool created;
                request=new EventWaitHandle(false,EventResetMode.ManualReset,StartupTakeoverPolicy.RequestEventName(LocalUpdateCoordinator.GateName,self),out created);
                if(!created){request.Dispose();return null;}
                var handle=request;
                timer=new System.Windows.Forms.Timer{Interval=500};
                var localTimer=timer;
                timer.Tick+=(s,e)=>{
                    if(!handle.WaitOne(0))return;
                    if(!LocalUpdateCoordinator.UpgradeInProgress){handle.Reset();return;}
                    if(Application.OpenForms.Count>0)return;
                    localTimer.Stop();
                    exit();
                };
                timer.Start();
                var lease=new ListenerLease(request,timer);request=null;timer=null;return lease;
            }
            catch{if(timer!=null)timer.Dispose();if(request!=null)request.Dispose();return null;}
        }
        private sealed class ListenerLease:IDisposable
        {
            private readonly EventWaitHandle _request;
            private readonly System.Windows.Forms.Timer _timer;
            public ListenerLease(EventWaitHandle request,System.Windows.Forms.Timer timer){_request=request;_timer=timer;}
            public void Dispose(){_timer.Stop();_timer.Dispose();_request.Dispose();}
        }

        private static bool HasCooperativeListener(StartupIdentity target)
        {
            try
            {
                using(EventWaitHandle.OpenExisting(StartupTakeoverPolicy.RequestEventName(LocalUpdateCoordinator.GateName,target)))return true;
            }
            catch{return false;}
        }
        private static bool TryCooperativeRequest(StartupIdentity target)
        {
            try
            {
                using(var request=EventWaitHandle.OpenExisting(StartupTakeoverPolicy.RequestEventName(LocalUpdateCoordinator.GateName,target)))return request.Set();
            }
            catch{return false;}
        }
        private static Mutex AcquireTray(string name)
        {
            bool created;
            var mutex=new Mutex(true,name,out created);
            if(created)return mutex;
            mutex.Dispose();return null;
        }
        private static bool MutexExists(string name)
        {
            try{using(Mutex.OpenExisting(name))return true;}
            catch(WaitHandleCannotBeOpenedException){return false;}
            catch{return true;}
        }
        private static bool WaitAbsent(string name,TimeSpan timeout)
        {
            var sw=Stopwatch.StartNew();
            while(MutexExists(name)&&sw.Elapsed<timeout)Thread.Sleep(100);
            return !MutexExists(name);
        }
        private static bool WaitExited(StartupIdentity target,TimeSpan timeout)
        {
            var sw=Stopwatch.StartNew();
            while(!IsExited(target)&&sw.Elapsed<timeout)Thread.Sleep(100);
            return IsExited(target);
        }
        private static bool IsExited(StartupIdentity target)
        {
            try
            {
                using(var process=Process.GetProcessById(target.Pid))
                    return process.HasExited||StartFileTime(process)!=target.Started;
            }
            catch(ArgumentException){return true;}
            catch{return false;}
        }
        private static StartupIdentity CurrentIdentity()
        {
            try
            {
                using(var self=Process.GetCurrentProcess())
                using(var user=WindowsIdentity.GetCurrent())
                    return new StartupIdentity(self.Id,StartFileTime(self),self.SessionId,user.User.Value,Assembly.GetExecutingAssembly().GetName().Version,true);
            }
            catch{return null;}
        }
        private static List<SignedUpdateManifest> ReadPriorManifests()
        {
            var result=new List<SignedUpdateManifest>();
            var assembly=Assembly.GetExecutingAssembly();
            foreach(string name in assembly.GetManifestResourceNames())
            {
                if(!name.StartsWith("OutlookPush.Takeover.",StringComparison.Ordinal)||!name.EndsWith(".manifest",StringComparison.Ordinal))continue;
                try
                {
                    using(var stream=assembly.GetManifestResourceStream(name))
                    {
                        if(stream==null||stream.Length<=0||stream.Length>SignedUpdateManifest.MaxManifestBytes)continue;
                        var bytes=new byte[(int)stream.Length];
                        int at=0;while(at<bytes.Length){int n=stream.Read(bytes,at,bytes.Length-at);if(n<=0)throw new InvalidDataException();at+=n;}
                        result.Add(SignedUpdateManifest.Parse(bytes));
                    }
                }
                catch{ }
            }
            return result;
        }
        private static List<Candidate> FindOlder(StartupIdentity current,List<SignedUpdateManifest> manifests)
        {
            var result=new List<Candidate>();
            foreach(var process in Process.GetProcesses())
            {
                using(process)
                {
                    var candidate=ReadCandidate(process,current,manifests);
                    if(candidate!=null)result.Add(candidate);
                }
            }
            return result;
        }
        private static Candidate ReadCandidate(Process process,StartupIdentity current,List<SignedUpdateManifest> manifests)
        {
            try
            {
                if(process.Id==current.Pid||process.SessionId!=current.Session||process.HasExited)return null;
                string path=Path.GetFullPath(process.MainModule.FileName);
                // Check lightweight version resources before attempting to
                // inspect managed metadata or hash any file.
                var info=FileVersionInfo.GetVersionInfo(path);
                if(!string.Equals(info.ProductName,"Outlook Push",StringComparison.Ordinal)||
                    !string.Equals(info.CompanyName,"OutlookPush",StringComparison.Ordinal))return null;
                var asm=AssemblyName.GetAssemblyName(path);
                if(asm.Name!="OutlookPush"||asm.Version==null||asm.Version>=current.Version)return null;
                string userSid=ProcessUserSid(process);
                long started=StartFileTime(process);
                var identity=new StartupIdentity(process.Id,started,process.SessionId,userSid,asm.Version,true);
                if(!StartupTakeoverPolicy.IsOlderTrusted(current,identity))return null;
                var manifest=manifests.Find(x=>x.Version==asm.Version.ToString(3));
                if(manifest==null)return null;
                manifest.VerifyExecutable(path); // signature key isolates product editions
                if(process.HasExited||StartFileTime(process)!=started)return null;
                return new Candidate(identity,path);
            }
            catch{return null;}
        }
        private static bool SameIdentity(Candidate a,Candidate b)
        {
            return a!=null&&b!=null&&a.Identity.Pid==b.Identity.Pid&&a.Identity.Started==b.Identity.Started&&
                a.Identity.Version==b.Identity.Version&&a.Identity.Session==b.Identity.Session&&
                a.Identity.UserSid==b.Identity.UserSid&&string.Equals(a.Path,b.Path,StringComparison.OrdinalIgnoreCase);
        }
        private static bool StillSame(Candidate candidate,StartupIdentity current,List<SignedUpdateManifest> manifests)
        {
            try{using(var p=Process.GetProcessById(candidate.Identity.Pid))return SameIdentity(candidate,ReadCandidate(p,current,manifests));}
            catch{return false;}
        }
        private static string ProcessUserSid(Process process)
        {
            IntPtr token;
            if(!OpenProcessToken(process.Handle,TokenQuery,out token))return null;
            try{using(var identity=new WindowsIdentity(token))return identity.User.Value;}
            finally{CloseHandle(token);}
        }
        private static long StartFileTime(Process process)
        {
            NativeFileTime creation,exit,kernel,user;
            if(!GetProcessTimes(process.Handle,out creation,out exit,out kernel,out user))throw new InvalidOperationException();
            return creation.Ticks;
        }

        private static bool TryRequestLegacyShutdown(Candidate old,StartupIdentity current,List<SignedUpdateManifest> manifests)
        {
            uint session=0;bool opened=false;
            try
            {
                if(!StillSame(old,current,manifests)||!HasTrayCommandLine(old.Identity.Pid))return false;
                var key=new StringBuilder(33);
                if(RmStartSession(out session,0,key)!=0)return false;
                opened=true;
                var target=new RmUniqueProcess{Pid=old.Identity.Pid,Started=NativeFileTime.From(old.Identity.Started)};
                if(RmRegisterResources(session,0,null,1,new[]{target},0,null)!=0)return false;
                uint needed=0,count=0,reasons=0;
                uint query=RmGetList(session,out needed,ref count,null,ref reasons);
                if(query!=ErrorMoreData||needed!=1||reasons!=0)return false;
                var affected=new RmProcessInfo[1];count=1;
                if(RmGetList(session,out needed,ref count,affected,ref reasons)!=0||count!=1||reasons!=0)return false;
                var item=affected[0];
                if(!StartupTakeoverPolicy.IsExactAffectedProcess(old.Identity,item.Process.Pid,item.Process.Started.Ticks,(int)item.SessionId,item.ServiceShortName,item.ApplicationType))return false;
                if(!StillSame(old,current,manifests)||!HasTrayCommandLine(old.Identity.Pid))return false;
                // 0 = request graceful shutdown; never RmForceShutdown.
                return RmShutdown(session,0,IntPtr.Zero)==0;
            }
            catch{return false;}
            finally{if(opened)RmEndSession(session);}
        }

        private static bool HasTrayCommandLine(int pid)
        {
            // Query only the already verified PID. Do not log the command line
            // (a console test could contain a token). Fail closed on any error.
            try
            {
                using(var searcher=new ManagementObjectSearcher("SELECT CommandLine FROM Win32_Process WHERE ProcessId="+pid.ToString(CultureInfo.InvariantCulture)))
                {
                    searcher.Options.Timeout=TimeSpan.FromSeconds(5);
                    using(var found=searcher.Get())
                    {
                    if(found.Count!=1)return false;
                    foreach(ManagementObject row in found)
                    {
                        using(row)
                        {
                            string command=row["CommandLine"] as string;
                            if(string.IsNullOrWhiteSpace(command))return false;
                            int count;
                            IntPtr argv=CommandLineToArgvW(command,out count);
                            if(argv==IntPtr.Zero)return false;
                            try
                            {
                                if(count<1||count>3)return false;
                                var args=new string[count];
                                for(int i=0;i<count;i++)args[i]=Marshal.PtrToStringUni(Marshal.ReadIntPtr(argv,i*IntPtr.Size));
                                return StartupTakeoverPolicy.IsTrayArguments(args);
                            }
                            finally{LocalFree(argv);}
                        }
                    }
                    }
                }
            }
            catch{}
            return false;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeFileTime
        {
            public uint Low,High;
            public long Ticks{get{return unchecked((long)(((ulong)High<<32)|Low));}}
            public static NativeFileTime From(long ticks){return new NativeFileTime{Low=(uint)ticks,High=(uint)((ulong)ticks>>32)};}
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct RmUniqueProcess{public int Pid;public NativeFileTime Started;}
        [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
        private struct RmProcessInfo
        {
            public RmUniqueProcess Process;
            [MarshalAs(UnmanagedType.ByValTStr,SizeConst=256)] public string AppName;
            [MarshalAs(UnmanagedType.ByValTStr,SizeConst=64)] public string ServiceShortName;
            public int ApplicationType;
            public uint AppStatus,SessionId;
            [MarshalAs(UnmanagedType.Bool)]public bool Restartable;
        }
        [DllImport("shell32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        private static extern IntPtr CommandLineToArgvW(string command,out int count);
        [DllImport("kernel32.dll")]
        private static extern IntPtr LocalFree(IntPtr memory);
        [DllImport("advapi32.dll",SetLastError=true)]
        [return:MarshalAs(UnmanagedType.Bool)]
        private static extern bool OpenProcessToken(IntPtr process,uint access,out IntPtr token);
        [DllImport("kernel32.dll",SetLastError=true)]
        [return:MarshalAs(UnmanagedType.Bool)]
        private static extern bool CloseHandle(IntPtr handle);
        [DllImport("kernel32.dll",SetLastError=true)]
        [return:MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetProcessTimes(IntPtr process,out NativeFileTime creation,out NativeFileTime exit,out NativeFileTime kernel,out NativeFileTime user);
        [DllImport("rstrtmgr.dll",CharSet=CharSet.Unicode)]
        private static extern uint RmStartSession(out uint session,int flags,StringBuilder key);
        [DllImport("rstrtmgr.dll",CharSet=CharSet.Unicode)]
        private static extern uint RmRegisterResources(uint session,uint fileCount,string[] files,uint processCount,[In] RmUniqueProcess[] processes,uint serviceCount,string[] services);
        [DllImport("rstrtmgr.dll",CharSet=CharSet.Unicode)]
        private static extern uint RmGetList(uint session,out uint needed,ref uint count,[In,Out] RmProcessInfo[] affected,ref uint rebootReasons);
        [DllImport("rstrtmgr.dll")]
        private static extern uint RmShutdown(uint session,uint flags,IntPtr statusCallback);
        [DllImport("rstrtmgr.dll")]
        private static extern uint RmEndSession(uint session);
    }
}
