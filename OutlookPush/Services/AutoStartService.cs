using System;
using System.Reflection;
using Microsoft.Win32;

namespace OutlookPush.Services
{
    /// <summary>
    /// 开机自动启动。只改 HKCU，不需要管理员权限。
    /// </summary>
    public static class AutoStartService
    {
        private const string RunKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
        private const string ValueName = "OutlookPush-Public";

        public static bool IsEnabled()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(RunKeyPath, false))
                {
                    if (key == null) return false;
                    var v = key.GetValue(ValueName) as string;
                    if (string.IsNullOrEmpty(v)) return false;

                    // 兼容两种历史格式："<exe>" 与 "<exe>" --guard（当前注册守护进程）
                    string trimmed = v.Trim();
                    return trimmed == "\"" + ExePath + "\""
                        || trimmed == "\"" + ExePath + "\" --guard";
                }
            }
            catch (Exception ex)
            {
                LogService.Error("读取开机启动状态失败。", ex);
                return false;
            }
        }

        public static bool SetEnabled(bool enabled)
        {
            try
            {
                using (var key = Registry.CurrentUser.CreateSubKey(RunKeyPath, true))
                {
                    if (key == null) return false;

                    if (enabled)
                    {
                        // 登录时先启动守护进程，由守护进程立即拉起托盘并持续守护
                        key.SetValue(ValueName, "\"" + ExePath + "\" --guard", RegistryValueKind.String);
                    }
                    else
                        key.DeleteValue(ValueName, false);

                    return true;
                }
            }
            catch (Exception ex)
            {
                LogService.Error("设置开机启动失败。", ex);
                return false;
            }
        }

        /// <summary>当前程序的完整路径（用于写入自启动命令行）。</summary>
        public static string ExePath
        {
            get
            {
                try
                {
                    return Assembly.GetEntryAssembly()?.Location
                           ?? System.Windows.Forms.Application.ExecutablePath;
                }
                catch
                {
                    return string.Empty;
                }
            }
        }
    }
}
