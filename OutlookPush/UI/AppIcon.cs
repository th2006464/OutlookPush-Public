using System;
using System.Drawing;
using System.Reflection;
using System.IO;

namespace OutlookPush.UI
{
    /// <summary>从嵌入资源加载应用图标，保证部署时只有一个 EXE。</summary>
    public static class AppIcon
    {
        private const string ResourceName = "OutlookPush.Assets.app.ico";

        public static Icon Load()
        {
            var asm = Assembly.GetExecutingAssembly();
            using (var stream = asm.GetManifestResourceStream(ResourceName))
            {
                if (stream == null) return SystemIcons.Application;
                return new Icon(stream);
            }
        }
    }
}
