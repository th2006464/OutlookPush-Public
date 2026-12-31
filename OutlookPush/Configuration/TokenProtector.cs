using System;
using System.Security.Cryptography;
using System.Text;

namespace OutlookPush.Configuration
{
    /// <summary>
    /// Token 落盘保护：Windows DPAPI（DataProtectionScope.CurrentUser）。
    ///
    /// 密文用「当前 Windows 用户的主密钥」派生出来的密钥加密，因此：
    ///   · 换个 Windows 用户、或把 config.json 拷到别的机器 —— 解不开；
    ///   · 同一用户下本程序可无感解密，不需要你额外记口令。
    ///
    /// 这不是防本机管理员的银弹（管理员可以模拟你的身份解密），
    /// 但它确实挡住了最现实的几类泄露：文件被拷走、同步盘/备份外泄、
    /// 别人翻你的用户目录、以及"不小心把配置文件贴出来"。
    /// 相比把 Token 写死进 EXE（strings 一下就出来，且 EXE 到处流传），这是量级上的差别。
    /// </summary>
    internal static class TokenProtector
    {
        /// <summary>密文前缀。带这个前缀表示已加密，没有则视为旧版明文（向后兼容）。</summary>
        private const string Prefix = "DPAPI:";

        public static string Protect(string plain)
        {
            if (string.IsNullOrEmpty(plain)) return string.Empty;

            try
            {
                byte[] raw = Encoding.UTF8.GetBytes(plain);
                byte[] enc = ProtectedData.Protect(raw, null, DataProtectionScope.CurrentUser);
                return Prefix + Convert.ToBase64String(enc);
            }
            catch (Exception ex)
            {
                // 可用性优先：DPAPI 不可用时宁可明文保存，也不能把用户的 Token 弄丢
                Services.LogService.Warn("Token 加密失败（DPAPI 不可用），本次按明文保存：" + ex.Message);
                return plain;
            }
        }

        public static string Unprotect(string stored)
        {
            if (string.IsNullOrEmpty(stored)) return string.Empty;

            // 旧版本写入的明文 Token，直接返回；下次保存时会自动升级为密文
            if (!stored.StartsWith(Prefix, StringComparison.Ordinal))
                return stored;

            try
            {
                byte[] enc = Convert.FromBase64String(stored.Substring(Prefix.Length));
                byte[] raw = ProtectedData.Unprotect(enc, null, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(raw);
            }
            catch (Exception ex)
            {
                Services.LogService.Error(
                    "Token 解密失败（可能换了机器或换了 Windows 用户），请在设置里重新填写。", ex);
                return string.Empty;
            }
        }

        public static bool IsEncrypted(string stored)
        {
            return !string.IsNullOrEmpty(stored) && stored.StartsWith(Prefix, StringComparison.Ordinal);
        }
    }
}
