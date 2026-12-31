using System;
using OutlookPush.Services;
class TakeoverTests
{
    static void Assert(bool value,string message){if(!value)throw new Exception(message);}
    static void Main()
    {
        var current=new StartupIdentity(10,100,1,"same-user",new Version(1,0,17,0),true);
        var old=new StartupIdentity(20,200,1,"same-user",new Version(1,0,16,0),true);
        Assert(StartupTakeoverPolicy.IsOlderTrusted(current,old),"same edition, same user/session, older signed binary");
        Assert(!StartupTakeoverPolicy.IsOlderTrusted(current,new StartupIdentity(20,200,1,"other-user",old.Version,true)),"different user");
        Assert(!StartupTakeoverPolicy.IsOlderTrusted(current,new StartupIdentity(20,200,2,"same-user",old.Version,true)),"different session");
        Assert(!StartupTakeoverPolicy.IsOlderTrusted(current,new StartupIdentity(20,200,1,"same-user",old.Version,false)),"unverified binary");
        Assert(!StartupTakeoverPolicy.IsOlderTrusted(current,new StartupIdentity(10,200,1,"same-user",old.Version,true)),"self");
        Assert(!StartupTakeoverPolicy.IsOlderTrusted(current,new StartupIdentity(20,0,1,"same-user",old.Version,true)),"missing start time");
        Assert(!StartupTakeoverPolicy.IsOlderTrusted(current,new StartupIdentity(20,200,1,"same-user",current.Version,true)),"equal version");
        Assert(!StartupTakeoverPolicy.IsOlderTrusted(current,new StartupIdentity(20,200,1,"same-user",new Version(1,0,18,0),true)),"newer version");
        Assert(StartupTakeoverPolicy.IsExactAffectedProcess(old,20,200,1,"",2),"Restart Manager exact GUI target");
        Assert(!StartupTakeoverPolicy.IsExactAffectedProcess(old,20,201,1,"",2),"PID reuse");
        Assert(!StartupTakeoverPolicy.IsExactAffectedProcess(old,20,200,2,"",2),"changed terminal session");
        Assert(!StartupTakeoverPolicy.IsExactAffectedProcess(old,20,200,1,"service",2),"service");
        Assert(!StartupTakeoverPolicy.IsExactAffectedProcess(old,20,200,1,"",1000),"critical process");
        Assert(!StartupTakeoverPolicy.IsExactAffectedProcess(old,20,200,1,"",4),"shell process");
        Assert(StartupTakeoverPolicy.RequestEventName("Local\\OutlookPush_Update_v1",old)!=StartupTakeoverPolicy.RequestEventName("Local\\OutlookPush_Public_Update_v1",old),"edition isolation");
        Assert(StartupTakeoverPolicy.RequestEventName("Local\\OutlookPush_Update_v1",old)!=StartupTakeoverPolicy.RequestEventName("Local\\OutlookPush_Update_v1",new StartupIdentity(20,201,1,"same-user",old.Version,true)),"event binds start time");
        Assert(StartupTakeoverPolicy.IsTrayArguments(new[]{"OutlookPush.exe"}),"manual tray command");
        Assert(StartupTakeoverPolicy.IsTrayArguments(new[]{"OutlookPush.exe","--watchdog"}),"watchdog tray command");
        Assert(StartupTakeoverPolicy.IsTrayArguments(new[]{"OutlookPush.exe","--update-restart",new string('a',32)}),"successful update restart command");
        Assert(!StartupTakeoverPolicy.IsTrayArguments(new[]{"OutlookPush.exe","--guard"}),"guard command");
        Assert(!StartupTakeoverPolicy.IsTrayArguments(new[]{"OutlookPush.exe","--selftest"}),"selftest command");
        Assert(!StartupTakeoverPolicy.IsTrayArguments(new[]{"OutlookPush.exe","--test-push","example"}),"push test command");
        Assert(!StartupTakeoverPolicy.IsTrayArguments(new[]{"OutlookPush.exe","--update-restart","invalid"}),"invalid update nonce");
        Console.WriteLine("Startup takeover identity, version, edition isolation and exact Restart Manager target checks passed.");
    }
}
