using System;
using OutlookPush.UI;
class ControlCenterTests
{
 static void Check(bool b,string m){if(!b)throw new Exception(m);}
 public static void Run(){
  var state=new ControlCenterState{PushEnabled=true,HasToken=false,ReplyEnabled=true,RemotePushEnabled=true,OutlookConnected=true,OutlookStatus="connected",LastMail="sample",CheckingUpdates=false};
  Check(state.Get(ControlFeature.Push).Checked&&state.Get(ControlFeature.Push).Hint.Contains("Token"),"configured push vs ready");
  Check(!state.Get(ControlFeature.Read).Checked&&!state.Get(ControlFeature.Reply).Enabled&&!state.Get(ControlFeature.Reply).Checked&&!state.Get(ControlFeature.RemotePush).Enabled,"no pairing cannot allow writes");
  state.ListenerRunning=true;
  Check(!state.Get(ControlFeature.Read).Checked&&state.Get(ControlFeature.Read).Hint.Contains("待配对")&&state.Get(ControlFeature.Read).Enabled,"pending is not enabled; local cancel possible");
  state.Paired=true;
  Check(state.Get(ControlFeature.Read).Checked&&state.Get(ControlFeature.Reply).Enabled&&state.Get(ControlFeature.Reply).Checked,"paired actual flags");
  state.ListenerRunning=false;
  Check(!state.Get(ControlFeature.Read).Checked&&!state.Get(ControlFeature.RemotePush).Checked,"disconnect revokes visual state");
  state.AutoStart=true;state.GuardEnabled=false;
  Check(state.Get(ControlFeature.AutoStart).Checked&&!state.Get(ControlFeature.Guard).Checked,"actual persistent states");
  Console.WriteLine("Control center presentation: unpaired/pending/paired/revoked and configured push states passed");
 }
}
