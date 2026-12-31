using System;
using System.Windows.Forms;

namespace OutlookPush.Services
{
    /// <summary>
    /// 程序版本信息。从程序集读取（csproj 的 Version/FileVersion），
    /// 改版本号只需改 csproj，界面展示自动跟随。
    /// </summary>
    public static class AppInfo
    {
        private static string _version;

        /// <summary>短版本号，如 "1.0.5"（取自程序集版本，去掉末尾的修订号 .0）。</summary>
        public static string Version
        {
            get
            {
                if (_version == null) _version = ReadVersion();
                return _version;
            }
        }

        private static string ReadVersion()
        {
            try
            {
                // WinForms 下 ProductVersion 即程序集的 InformationalVersion（csproj 的 <Version>）
                var v = new Version(Application.ProductVersion);
                if (v.Major < 0) return "0.0";
                return v.Build >= 0
                    ? v.Major + "." + v.Minor + "." + v.Build
                    : v.Major + "." + v.Minor;
            }
            catch
            {
                try
                {
                    var raw = Application.ProductVersion;
                    return string.IsNullOrEmpty(raw) ? "?" : raw;
                }
                catch
                {
                    return "?";
                }
            }
        }
    }
}
