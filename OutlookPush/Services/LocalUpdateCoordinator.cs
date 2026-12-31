using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

namespace OutlookPush.Services
{
    internal enum LocalUpdateStatus { Missing, Current, Newer, Rejected }
    internal sealed class LocalUpdateOffer
    {
        public readonly LocalUpdateStatus Status;
        public readonly SignedUpdateManifest Manifest;
        public readonly byte[] ManifestBytes;
        public readonly string Package,Message;
        public LocalUpdateOffer(LocalUpdateStatus status,SignedUpdateManifest manifest=null,byte[] bytes=null,string package=null,string message=null)
        {Status=status;Manifest=manifest;ManifestBytes=bytes;Package=package;Message=message;}
    }

    internal sealed class UpgradeLease : IDisposable
    {
        private readonly Mutex _gate;
        private readonly EventWaitHandle _commit;
        public UpgradeLease(Mutex gate,EventWaitHandle commit){_gate=gate;_commit=commit;}
        public void Commit(){_commit.Set();}
        public void Dispose(){_commit.Dispose();_gate.Dispose();}
    }

    internal static class LocalUpdateCoordinator
    {
        public const string FeedFolder=@"D:\OutlookPush-Public-Updates";
        internal const string GateName="Local\\OutlookPush_Public_Update_v1";
        private const string TrayMutexName="Local\\OutlookPush_Public_SingleInstance_v1";
        private const string GuardMutexName="Local\\OutlookPush_Public_Guard_v1";
        private const string EventPrefix="Local\\OutlookPush_Public_Update_";
        private static string WorkspaceRoot
        {get{return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OutlookPush-Public","updates");}}

        public static bool UpgradeInProgress {get{return Exists(GateName);}}
        // Reuse the same edition-specific updater gate for manual handoff.
        internal static Mutex TryAcquireTakeoverGate()
        {
            bool created;
            var gate=new Mutex(false,GateName,out created);
            if(created)return gate;
            gate.Dispose();return null;
        }

        public static bool IsPrivateHelperLocation()
        {
            string here=Path.GetFullPath(Assembly.GetExecutingAssembly().Location);
            string prefix=Path.GetFullPath(WorkspaceRoot).TrimEnd(Path.DirectorySeparatorChar)+Path.DirectorySeparatorChar;
            return here.StartsWith(prefix,StringComparison.OrdinalIgnoreCase)&&string.Equals(Path.GetFileName(here),"helper.exe",StringComparison.OrdinalIgnoreCase);
        }
        private static bool Exists(string name)
        {
            try{using(Mutex.OpenExisting(name))return true;}
            catch(WaitHandleCannotBeOpenedException){return false;}
            catch(Exception){return true;} // Cannot establish that it is safe to start.
        }
        private static bool ValidNonce(string nonce)
        {return nonce!=null&&Regex.IsMatch(nonce,@"\A[a-f0-9]{32}\z");}
        private static string Workspace(string nonce)
        {
            if(!ValidNonce(nonce))throw new InvalidDataException("升级会话无效。");
            return Path.Combine(WorkspaceRoot,nonce);
        }
        private static string EventName(string nonce,string purpose){return EventPrefix+nonce+"_"+purpose;}
        private static EventWaitHandle CreateEvent(string nonce,string purpose)
        {
            bool created;
            var handle=new EventWaitHandle(false,EventResetMode.ManualReset,EventName(nonce,purpose),out created);
            if(!created){handle.Dispose();throw new InvalidDataException("升级会话已经存在。");}
            return handle;
        }
        public static EventWaitHandle OpenStartupEvent(string nonce)
        {
            if(!ValidNonce(nonce)||!UpgradeInProgress)return null;
            try{return EventWaitHandle.OpenExisting(EventName(nonce,"started"));}
            catch{return null;}
        }

        public static LocalUpdateOffer CheckLocal(string installed)
        {
            try
            {
                string current=Path.Combine(FeedFolder,"current.manifest");
                if(!File.Exists(current))return new LocalUpdateOffer(LocalUpdateStatus.Missing);
                CheckDirectoryTree(FeedFolder);
                var bytes=SignedUpdateManifest.ReadManifest(current);
                var manifest=SignedUpdateManifest.Parse(bytes);
                if(!System.Version.TryParse(installed,out _))throw new InvalidDataException("不能确定当前安装版本。");
                string package=Path.Combine(FeedFolder,manifest.FileName);
                // A signed version alone suffices to conclude that a newer
                // update is not offered; never install equal/older versions.
                if(!manifest.IsNewerThan(installed))return new LocalUpdateOffer(LocalUpdateStatus.Current,manifest);
                manifest.VerifyExecutable(package);
                return new LocalUpdateOffer(LocalUpdateStatus.Newer,manifest,bytes,package);
            }
            catch(Exception ex){return new LocalUpdateOffer(LocalUpdateStatus.Rejected,message:Friendly(ex));}
        }

        // Called only after the user has approved the particular verified
        // version. The helper is copied from our CURRENT executable, never
        // from the incoming payload. It receives no arbitrary destination path.
        public static UpgradeLease Begin(LocalUpdateOffer offer)
        {
            if(offer==null||offer.Status!=LocalUpdateStatus.Newer||offer.Manifest==null)
                throw new InvalidDataException("没有已验证的新版。");
            string installed=Assembly.GetExecutingAssembly().GetName().Version.ToString();
            var manifest=SignedUpdateManifest.Parse(offer.ManifestBytes);
            if(!manifest.IsNewerThan(installed)||manifest.Version!=offer.Manifest.Version||manifest.Sha256!=offer.Manifest.Sha256)
                throw new InvalidDataException("批准的更新版本已变化。");
            string target=ValidateInstallPath(Assembly.GetExecutingAssembly().Location);
            string nonce=Guid.NewGuid().ToString("N"),workspace=Workspace(nonce);
            Directory.CreateDirectory(WorkspaceRoot);
            CheckDirectoryTree(WorkspaceRoot);
            if(Directory.Exists(workspace)||File.Exists(workspace))throw new IOException("升级会话目录已存在。");
            Directory.CreateDirectory(workspace);CheckDirectoryTree(workspace);
            string manifestPath=Path.Combine(workspace,"approved.manifest"),payload=Path.Combine(workspace,manifest.FileName),
                helper=Path.Combine(workspace,"helper.exe");
            using(var outFile=new FileStream(manifestPath,FileMode.CreateNew,FileAccess.Write,FileShare.None))
            {outFile.Write(offer.ManifestBytes,0,offer.ManifestBytes.Length);outFile.Flush(true);}
            manifest.VerifyExecutable(offer.Package);
            UpdateFileTransaction.CopyNew(offer.Package,payload);
            manifest.VerifyExecutable(payload);
            UpdateFileTransaction.CopyNew(target,helper);
            if(SignedUpdateManifest.FileSha256(helper)!=SignedUpdateManifest.FileSha256(target))
                throw new InvalidDataException("升级助手副本校验失败。");

            Mutex gate=null;
            EventWaitHandle ready=null,commit=null;
            Process child=null;
            try
            {
                bool created;
                gate=new Mutex(false,GateName,out created);
                if(!created)throw new IOException("另一场升级正在进行。");
                ready=CreateEvent(nonce,"ready");commit=CreateEvent(nonce,"commit");
                using(var parent=Process.GetCurrentProcess())
                {
                    // Nonce/pid/ticks/version/hash contain no paths and no
                    // metacharacters; helper derives its paths locally.
                    string args="--apply-update "+nonce+" "+parent.Id.ToString(CultureInfo.InvariantCulture)+" "+
                        parent.StartTime.ToUniversalTime().Ticks.ToString(CultureInfo.InvariantCulture)+" "+manifest.Version+" "+manifest.Sha256;
                    child=Process.Start(new ProcessStartInfo(helper,args){UseShellExecute=false,WorkingDirectory=workspace});
                }
                if(child==null)throw new IOException("无法启动升级助手。");
                var sw=Stopwatch.StartNew();
                while(sw.Elapsed<TimeSpan.FromSeconds(20))
                {
                    if(ready.WaitOne(100))
                    {
                        if(child.HasExited)break;
                        var lease=new UpgradeLease(gate,commit);gate=null;commit=null;
                        return lease;
                    }
                    if(child.HasExited)break;
                }
                string failure=ReadFailure(workspace);
                throw new IOException(failure??"升级助手未就绪，旧版仍在运行。");
            }
            finally{if(child!=null)child.Dispose();if(ready!=null)ready.Dispose();if(commit!=null)commit.Dispose();if(gate!=null)gate.Dispose();}
        }

        // Helper entry point. It accepts only a random session, the exact old
        // process identity and the approved signed version/hash, never a path.
        public static int RunHelper(string[] args)
        {
            if(args==null||args.Length!=6||!ValidNonce(args[1])||
                !int.TryParse(args[2],NumberStyles.None,CultureInfo.InvariantCulture,out int pid)||pid<=0||
                !long.TryParse(args[3],NumberStyles.None,CultureInfo.InvariantCulture,out long ticks)||
                !Regex.IsMatch(args[4],@"\A[0-9]+\.[0-9]+\.[0-9]+\z")||
                !Regex.IsMatch(args[5],@"\A[0-9a-f]{64}\z"))return 2;

            string nonce=args[1],workspace=null,target=null,backup=null,candidate=null,oldHash=null;
            bool committed=false,oldExited=false,replaced=false,newStartupUncertain=false,success=false,restartOld=false;
            string message=null;
            Mutex gate=null;
            EventWaitHandle ready=null,commit=null;
            Process parent=null;
            try
            {
                workspace=Workspace(nonce);CheckDirectoryTree(workspace);
                string expectedHelper=Path.Combine(workspace,"helper.exe");
                if(!SamePath(expectedHelper,Assembly.GetExecutingAssembly().Location))
                    throw new InvalidDataException("升级助手位置无效。");
                gate=Mutex.OpenExisting(GateName);
                ready=EventWaitHandle.OpenExisting(EventName(nonce,"ready"));
                commit=EventWaitHandle.OpenExisting(EventName(nonce,"commit"));
                parent=Process.GetProcessById(pid);
                if(parent.HasExited||parent.StartTime.ToUniversalTime().Ticks!=ticks||pid==Process.GetCurrentProcess().Id)
                    throw new InvalidDataException("原程序进程身份已变化。");
                target=ValidateInstallPath(parent.MainModule.FileName);
                oldHash=SignedUpdateManifest.FileSha256(expectedHelper);
                if(SignedUpdateManifest.FileSha256(target)!=oldHash||
                    AssemblyName.GetAssemblyName(target).Name!="OutlookPush"||
                    AssemblyName.GetAssemblyName(target).Version!=Assembly.GetExecutingAssembly().GetName().Version)
                    throw new InvalidDataException("原程序与升级助手不一致。");

                var manifest=SignedUpdateManifest.Parse(SignedUpdateManifest.ReadManifest(Path.Combine(workspace,"approved.manifest")));
                if(manifest.Version!=args[4]||manifest.Sha256!=args[5]||
                    !manifest.IsNewerThan(Assembly.GetExecutingAssembly().GetName().Version.ToString()))
                    throw new InvalidDataException("升级版本不符或不是新版。");
                string package=Path.Combine(workspace,manifest.FileName);
                manifest.VerifyExecutable(package);
                string targetDir=Path.GetDirectoryName(target);
                candidate=Path.Combine(targetDir,".outlookpush-update-"+nonce+".tmp");
                backup=target+".previous-"+Assembly.GetExecutingAssembly().GetName().Version.ToString(3)+"-"+nonce+".exe";
                // Test target directory write access and create verified candidate
                // alongside original before asking it to exit.
                UpdateFileTransaction.CopyNew(package,candidate);
                manifest.VerifyExecutable(candidate);

                ready.Set();
                if(!commit.WaitOne(TimeSpan.FromSeconds(30)))throw new IOException("未收到升级确认，未替换原程序。");
                committed=true;
                if(!parent.WaitForExit(45000))throw new IOException("旧程序未退出，未替换。");
                oldExited=true;
                var wait=Stopwatch.StartNew();
                while((Exists(TrayMutexName)||Exists(GuardMutexName))&&wait.Elapsed<TimeSpan.FromSeconds(40))
                    Thread.Sleep(250);
                if(Exists(TrayMutexName)||Exists(GuardMutexName))
                    throw new IOException("旧托盘或守护进程仍在运行，未替换。");

                // The old path and candidate are reverified immediately before
                // the atomic replacement, after the correct process exited.
                ValidateInstallPath(target);
                if(SignedUpdateManifest.FileSha256(target)!=oldHash)throw new InvalidDataException("旧程序已变化，未替换。");
                manifest.VerifyExecutable(candidate);
                UpdateFileTransaction.Replace(candidate,target,backup);
                replaced=true;
                if(SignedUpdateManifest.FileSha256(backup)!=oldHash)throw new InvalidDataException("旧版备份校验失败。");
                manifest.VerifyExecutable(target);

                using(var started=CreateEvent(nonce,"started"))
                using(var next=Process.Start(new ProcessStartInfo(target,"--update-restart "+nonce){UseShellExecute=false,WorkingDirectory=targetDir}))
                {
                    if(next==null)throw new IOException("新版未能启动。");
                    // Once a new process exists do not touch its executable
                    // until it demonstrably exits. Timeout is uncertain.
                    newStartupUncertain=true;
                    var sw=Stopwatch.StartNew();
                    while(sw.Elapsed<TimeSpan.FromSeconds(60))
                    {
                        if(started.WaitOne(150))
                        {
                            if(next.HasExited){newStartupUncertain=false;break;}
                            success=true;break;
                        }
                        if(next.HasExited){newStartupUncertain=false;break;}
                    }
                    if(!success)
                    {
                        if(next.HasExited)newStartupUncertain=false;
                        throw new IOException(newStartupUncertain?"新版启动未确认，保留新程序与旧版备份，不强制退出。":"新版启动失败。");
                    }
                }
                message="已升级到 v"+manifest.Version+"。已保存配置不变，邮件权限需重新开启。";
            }
            catch(Exception ex)
            {
                message=Friendly(ex);
                if(!committed)
                {
                    if(workspace!=null)WriteFailure(workspace,message);
                }
                else if(oldExited)
                {
                    // Roll back only when no new process is live or ambiguous.
                    // Never overwrite an executable possibly in use.
                    try
                    {
                        if(!newStartupUncertain&&!Exists(TrayMutexName)&&!Exists(GuardMutexName))
                        {
                            // ReplaceFile can report failure after moving the
                            // former target. Inspect actual disk state before
                            // retrying or rolling back; never overwrite blindly.
                            if(!File.Exists(target))
                            {
                                string oldCopy=File.Exists(backup)?backup:Path.Combine(workspace,"helper.exe");
                                if(SignedUpdateManifest.FileSha256(oldCopy)!=oldHash)throw new IOException("旧版备份校验失败。");
                                UpdateFileTransaction.RestoreMissingTarget(target,oldCopy);
                                replaced=false;
                            }
                            else if(replaced||SignedUpdateManifest.FileSha256(target)!=oldHash)
                            {
                                if(SignedUpdateManifest.FileSha256(backup)!=oldHash)throw new IOException("旧版备份校验失败。");
                                UpdateFileTransaction.Rollback(target,backup,target+".failed-"+nonce+".exe");
                                replaced=false;
                            }
                        }
                        if(!replaced&&!Exists(TrayMutexName)&&!Exists(GuardMutexName)&&SignedUpdateManifest.FileSha256(target)==oldHash)
                            restartOld=true;
                    }
                    catch{message+="\r\n无法自动回滚，请保留备份并检查安装目录。";}
                    if(replaced&&backup!=null)message+="\r\n旧版备份："+backup;
                    if(restartOld)message+="\r\n旧版将重新启动。";
                }
            }
            finally
            {
                if(parent!=null)parent.Dispose();
                if(ready!=null)ready.Dispose();
                if(commit!=null)commit.Dispose();
                if(gate!=null)gate.Dispose();
                // Keep any failed uniquely named staging file for inspection.
                // Never delete an existing executable, backup, or user file.
            }
            if(restartOld)
            {
                try{Process.Start(new ProcessStartInfo(target){UseShellExecute=false,WorkingDirectory=Path.GetDirectoryName(target)});}
                catch{message+="\r\n旧版未能自动启动，请手动启动。";}
            }
            if(committed)
                MessageBox.Show(message??"升级未完成。","OutlookPush 升级",MessageBoxButtons.OK,success?MessageBoxIcon.Information:MessageBoxIcon.Warning);
            return success?0:1;
        }
        private static string ValidateInstallPath(string path)
        {
            string full=Path.GetFullPath(path);
            if(!Regex.IsMatch(full,@"\A[A-Za-z]:\\")||!full.EndsWith(".exe",StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("仅支持本机可写目录内的 OutlookPush EXE。");
            string feed=Path.GetFullPath(FeedFolder).TrimEnd(Path.DirectorySeparatorChar)+Path.DirectorySeparatorChar;
            if(full.StartsWith(feed,StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("更新发布目录不能作为安装目录，请先复制程序到其他本机目录。");
            var drive=new DriveInfo(Path.GetPathRoot(full));
            if(drive.DriveType!=DriveType.Fixed&&drive.DriveType!=DriveType.Removable)
                throw new InvalidDataException("安装位置不是本机磁盘，无法安全升级。");
            for(var dir=new DirectoryInfo(Path.GetDirectoryName(full));dir!=null;dir=dir.Parent)
                CheckDirectory(dir.FullName);
            SignedUpdateManifest.CheckRegularFile(full);
            return full;
        }
        private static bool SamePath(string a,string b)
        {return string.Equals(Path.GetFullPath(a),Path.GetFullPath(b),StringComparison.OrdinalIgnoreCase);}
        private static void CheckDirectoryTree(string path)
        {
            for(var dir=new DirectoryInfo(path);dir!=null;dir=dir.Parent)CheckDirectory(dir.FullName);
        }
        private static void CheckDirectory(string path)
        {
            var flags=File.GetAttributes(path);
            if((flags&FileAttributes.Directory)==0||(flags&FileAttributes.ReparsePoint)!=0)
                throw new InvalidDataException("更新目录不是普通本机目录。");
        }
        internal static string Friendly(Exception ex)
        {
            if(ex is InvalidDataException)return ex.Message;
            if(ex is UnauthorizedAccessException)return "安装目录或更新目录无写入权限，升级未执行。";
            if(ex is IOException)
            {
                // Fixed internal messages only; OS paths/errors are unnecessary.
                string text=ex.Message;
                if(text.StartsWith("旧",StringComparison.Ordinal)||text.StartsWith("新",StringComparison.Ordinal)||
                    text.StartsWith("未收到",StringComparison.Ordinal)||text.StartsWith("升",StringComparison.Ordinal)||
                    text.StartsWith("另一场",StringComparison.Ordinal)||text.StartsWith("无法",StringComparison.Ordinal)||
                    text.StartsWith("备份",StringComparison.Ordinal))return text;
                return "更新文件不存在、被占用或无法原子替换。";
            }
            return "升级无法安全完成，未自动继续。";
        }
        private static void WriteFailure(string workspace,string error)
        {
            try{File.WriteAllText(Path.Combine(workspace,"failure.txt"),error);}catch{}
        }
        private static string ReadFailure(string workspace)
        {
            try
            {
                string path=Path.Combine(workspace,"failure.txt");
                if(!File.Exists(path)||new FileInfo(path).Length>2048)return null;
                return File.ReadAllText(path);
            }
            catch{return null;}
        }
    }
}
