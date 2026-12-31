using System;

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
        internal bool PushEnabled,HasToken,ListenerRunning,Paired,ReplyEnabled,RemotePushEnabled,AutoStart,GuardEnabled,CheckingUpdates;
        internal string OutlookStatus,LastMail;
        internal bool OutlookConnected;
        internal ControlFeatureState Get(ControlFeature feature)
        {
            bool paired=ListenerRunning&&Paired;
            switch(feature)
            {
                case ControlFeature.Push:return new ControlFeatureState(PushEnabled,true,!HasToken?"未配置 PushPlus Token · 在高级设置中填写":PushEnabled?"新邮件通知 · 已启用":"已暂停 · 不影响邮件读取");
                case ControlFeature.Read:return new ControlFeatureState(paired,true,paired?"已配对 · 本次运行有效":ListenerRunning?"待配对 · 再点开关可取消":"允许已配对设备进行只读查询");
                case ControlFeature.Reply:return new ControlFeatureState(paired&&ReplyEnabled,paired,paired?"独立授权 · 每封发信仍需确认":"先开启只读接口并完成配对");
                case ControlFeature.RemotePush:return new ControlFeatureState(paired&&RemotePushEnabled,paired,paired?"独立授权 · 控制消息推送开关":"先开启只读接口并完成配对");
                case ControlFeature.AutoStart:return new ControlFeatureState(AutoStart,true,"登录 Windows 后自动启动程序");
                case ControlFeature.Guard:return new ControlFeatureState(GuardEnabled,true,"异常退出后自动恢复 · 约30秒");
                default:throw new ArgumentOutOfRangeException(nameof(feature));
            }
        }
    }
}
