using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace OutlookPush.Services
{
    internal sealed class StartupIdentity
    {
        public readonly int Pid, Session;
        public readonly long Started;
        public readonly string UserSid;
        public readonly Version Version;
        public readonly bool Trusted;
        public StartupIdentity(int pid,long started,int session,string userSid,Version version,bool trusted)
        {Pid=pid;Started=started;Session=session;UserSid=userSid;Version=version;Trusted=trusted;}
    }

    internal static class StartupTakeoverPolicy
    {
        public static bool IsOlderTrusted(StartupIdentity current,StartupIdentity candidate)
        {
            return current!=null&&candidate!=null&&candidate.Trusted&&candidate.Pid>0&&candidate.Pid!=current.Pid&&
                candidate.Started>0&&current.Session>=0&&candidate.Session==current.Session&&
                !string.IsNullOrEmpty(current.UserSid)&&string.Equals(candidate.UserSid,current.UserSid,StringComparison.Ordinal)&&
                current.Version!=null&&candidate.Version!=null&&candidate.Version<current.Version;
        }

        // RM app types 1 (main window) or 2 (other window) only. Console,
        // shell, services, system, and unknown processes are never stopped.
        public static bool IsExactAffectedProcess(StartupIdentity target,int pid,long started,int session,string service,int appType)
        {
            return target!=null&&target.Trusted&&target.Pid==pid&&target.Started==started&&
                target.Session==session&&string.IsNullOrEmpty(service)&&(appType==1||appType==2);
        }

        // The old tray can have no arguments, the silent watchdog launch
        // argument, or the nonce-bearing updater's successful restart flag.
        // Never consider guard, console self-test or update-helper processes.
        public static bool IsTrayArguments(string[] argv)
        {
            if(argv==null||argv.Length==0||string.IsNullOrWhiteSpace(argv[0]))return false;
            if(argv.Length==1)return true;
            if(argv.Length==2)return string.Equals(argv[1],"--watchdog",StringComparison.OrdinalIgnoreCase);
            return argv.Length==3&&string.Equals(argv[1],"--update-restart",StringComparison.OrdinalIgnoreCase)&&
                Regex.IsMatch(argv[2]??"",@"\A[a-f0-9]{32}\z");
        }

        // Bind the cooperative exit event to the product-edition upgrade gate
        // and unambiguous process start identity (not merely a reusable PID).
        public static string RequestEventName(string gate,StartupIdentity identity)
        {
            return gate+"_Takeover_"+identity.Pid.ToString(CultureInfo.InvariantCulture)+"_"+identity.Started.ToString(CultureInfo.InvariantCulture);
        }
    }
}
