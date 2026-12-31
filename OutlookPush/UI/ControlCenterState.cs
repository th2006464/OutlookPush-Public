using System;
using System.Collections.Generic;

namespace OutlookPush.UI
{
    internal enum ControlFeature { Push, Read, Reply, RemotePush, AutoStart, Guard }
    internal sealed class ControlFeatureState
    {
        internal readonly bool Checked,Enabled;
        internal readonly string Hint;
        internal ControlFeatureState(bool active,bool enabled,string hint){Checked=active;Enabled=enabled;Hint=hint;}
    }
    // Presentation state is derived from actual local service/config state. No grants here.
    internal sealed class ControlCenterState
    {
        internal const int DefaultClientHeight=365,RowHeight=44;
        internal static readonly IReadOnlyList<ControlFeature> PrimaryFeatures=Array.AsReadOnly(new[]{ControlFeature.Push,ControlFeature.Read,ControlFeature.Reply,ControlFeature.RemotePush});
        internal static string Title(ControlFeature feature)
        {
            switch(feature){case ControlFeature.Push:return "消息推送";case ControlFeature.Read:return "邮件只读接口";
                case ControlFeature.Reply:return "远程发送 / 回复";case ControlFeature.RemotePush:return "远程推送管理";
                case ControlFeature.AutoStart:return "开机自动启动";case ControlFeature.Guard:return "守护进程";
                default:throw new ArgumentOutOfRangeException(nameof(feature));}
        }
        internal bool PushEnabled,HasToken,ListenerRunning,Paired,ReplyEnabled,RemotePushEnabled,AutoStart,GuardEnabled,CheckingUpdates;
        internal string OutlookStatus,LastMail;
        internal bool OutlookConnected;
        internal string CompactStatus(ControlFeature feature)
        {
            bool paired=ListenerRunning&&Paired;
            switch(feature){
                case ControlFeature.Push:return !HasToken?"未配置":"";
                case ControlFeature.Read:return paired?"已配对":ListenerRunning?"待配对":"";
                case ControlFeature.Reply:case ControlFeature.RemotePush:return paired?"":"需配对";
                default:return "";
            }
        }
        internal ControlFeatureState Get(ControlFeature feature)
        {
            bool paired=ListenerRunning&&Paired;
            switch(feature)
            {
                case ControlFeature.Push:return new ControlFeatureState(PushEnabled,true,!HasToken?"未配置 Token · 高级设置":PushEnabled?"推送新邮件":"暂停通知 · 邮件读取不受影响");
                case ControlFeature.Read:return new ControlFeatureState(paired,true,paired?"已配对 · 本次会话有效":ListenerRunning?"待配对 · 点击可取消":"允许 AI 只读查询邮件");
                case ControlFeature.Reply:return new ControlFeatureState(paired&&ReplyEnabled,paired,paired?"独立授权 · 发信需确认":"先开启只读接口并配对");
                case ControlFeature.RemotePush:return new ControlFeatureState(paired&&RemotePushEnabled,paired,paired?"独立授权 · 控制推送开关":"先开启只读接口并配对");
                case ControlFeature.AutoStart:return new ControlFeatureState(AutoStart,true,"登录 Windows 后自动启动程序");
                case ControlFeature.Guard:return new ControlFeatureState(GuardEnabled,true,"异常退出后自动恢复 · 约30秒");
                default:throw new ArgumentOutOfRangeException(nameof(feature));
            }
        }
    }
}
