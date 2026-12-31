using System;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;

namespace OutlookPush.Configuration
{
    /// <summary>跨重启保留的少量运行状态（防重复用）。</summary>
    [DataContract]
    public sealed class PersistedState
    {
        /// <summary>最近处理过的邮件 EntryID，新的在前。</summary>
        [DataMember(Name = "RecentEntryIds")]
        public string[] RecentEntryIds { get; set; }

        /// <summary>是否已经完成过一次初始化（首次运行不补推历史邮件）。</summary>
        [DataMember(Name = "Initialized")]
        public bool Initialized { get; set; }

        /// <summary>最后一次收到邮件的时间（yyyy-MM-dd HH:mm:ss）。</summary>
        [DataMember(Name = "LastMailTime")]
        public string LastMailTime { get; set; }

        public static PersistedState CreateEmpty()
        {
            return new PersistedState
            {
                RecentEntryIds = new string[0],
                Initialized = false,
                LastMailTime = string.Empty
            };
        }
    }

    /// <summary>
    /// 配置与状态的读写。全部落在 %APPDATA%\OutlookPush-Public\ 下，不写注册表、不用数据库。
    /// 任何读写异常都不能让程序崩溃——坏配置一律回退到默认值。
    /// </summary>
    public static class ConfigManager
    {
        public static readonly string AppDataDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OutlookPush-Public");

        public static readonly string LogDir = Path.Combine(AppDataDir, "logs");

        private static readonly string ConfigPath = Path.Combine(AppDataDir, "config.json");
        private static readonly string StatePath = Path.Combine(AppDataDir, "state.json");

        private static readonly object SyncRoot = new object();

        public static void EnsureDirectories()
        {
            try
            {
                Directory.CreateDirectory(AppDataDir);
                Directory.CreateDirectory(LogDir);
            }
            catch
            {
                // 目录不可写时在 LogService 里降级处理，这里不向上抛
            }
        }

        #region 配置

        public static AppConfig Load()
        {
            var cfg = LoadCore();

            // 旧版明文 Token 自动升级为 DPAPI 密文（只需一次，之后每次保存都是密文）
            try
            {
                string raw;
                if (cfg != null && cfg.HasToken &&
                    TryReadAllText(ConfigPath, out raw) &&
                    !string.IsNullOrEmpty(raw) &&
                    raw.IndexOf("\"PushPlusToken\":\"DPAPI:", StringComparison.Ordinal) < 0)
                {
                    Services.LogService.Info("检测到明文 Token，已自动升级为 DPAPI 加密存储。");
                    Save(cfg);
                }
            }
            catch (Exception ex)
            {
                Services.LogService.Warn("Token 加密升级失败（不影响使用，下次保存时重试）：" + ex.Message);
            }

            return cfg;
        }

        private static AppConfig LoadCore()
        {
            lock (SyncRoot)
            {
                string json;
                if (!TryReadAllText(ConfigPath, out json))
                    return AppConfig.CreateDefault();

                if (string.IsNullOrWhiteSpace(json))
                    return AppConfig.CreateDefault();

                try
                {
                    var cfg = Deserialize<AppConfig>(json);
                    if (cfg == null)
                    {
                        Services.LogService.Warn("配置文件内容为空，已回退为默认配置。");
                        return AppConfig.CreateDefault();
                    }

                    cfg.Normalize();

                    return cfg;
                }
                catch (Exception ex)
                {
                    // 配置文件损坏：备份后使用默认值，绝不因配置问题导致程序不可用
                    Services.LogService.Error("配置文件损坏，已回退为默认配置。", ex);
                    TryBackupCorrupted(ConfigPath);
                    return AppConfig.CreateDefault();
                }
            }
        }

        public static void Save(AppConfig config)
        {
            if (config == null) return;

            lock (SyncRoot)
            {
                try
                {
                    config.Normalize();
                    WriteAtomic(ConfigPath, Serialize(config));
                }
                catch (Exception ex)
                {
                    Services.LogService.Error("保存配置失败。", ex);
                }
            }
        }

        // Remote push commands must never report success on a swallowed write
        // error. Use same-directory atomic replacement, with no delete fallback.
        internal static bool TrySavePushState(AppConfig config)
        {
            if(config==null)return false;
            lock(SyncRoot)
            {
                string tmp=ConfigPath+".push."+Guid.NewGuid().ToString("N")+".tmp";
                try
                {
                    Directory.CreateDirectory(AppDataDir);
                    config.Normalize();
                    File.WriteAllText(tmp,Serialize(config),new UTF8Encoding(false));
                    if(File.Exists(ConfigPath))File.Replace(tmp,ConfigPath,null);
                    else File.Move(tmp,ConfigPath);
                    return true;
                }
                catch { Services.LogService.Warn("保存消息推送状态失败。");return false; }
                finally{try{if(File.Exists(tmp))File.Delete(tmp);}catch{}}
            }
        }

        #endregion

        #region 状态

        public static PersistedState LoadState()
        {
            lock (SyncRoot)
            {
                string json;
                if (!TryReadAllText(StatePath, out json))
                    return PersistedState.CreateEmpty();

                try
                {
                    var st = Deserialize<PersistedState>(json);
                    if (st == null) return PersistedState.CreateEmpty();
                    if (st.RecentEntryIds == null) st.RecentEntryIds = new string[0];
                    if (st.LastMailTime == null) st.LastMailTime = string.Empty;
                    return st;
                }
                catch (Exception ex)
                {
                    Services.LogService.Warn("状态文件损坏，忽略历史去重记录：" + ex.Message);
                    return PersistedState.CreateEmpty();
                }
            }
        }

        public static void SaveState(PersistedState state)
        {
            if (state == null) return;

            lock (SyncRoot)
            {
                try
                {
                    WriteAtomic(StatePath, Serialize(state));
                }
                catch (Exception ex)
                {
                    Services.LogService.Error("保存状态失败。", ex);
                }
            }
        }

        #endregion

        #region 内部实现

        private static bool TryReadAllText(string path, out string text)
        {
            text = null;
            try
            {
                if (!File.Exists(path)) return false;
                text = File.ReadAllText(path, Encoding.UTF8);
                return true;
            }
            catch (Exception ex)
            {
                Services.LogService.Error("读取文件失败：" + path, ex);
                return false;
            }
        }

        /// <summary>先写临时文件再替换，避免写到一半时崩溃造成文件损坏。</summary>
        private static void WriteAtomic(string path, string content)
        {
            EnsureDirectories();
            string tmp = path + ".tmp";

            File.WriteAllText(tmp, content, new UTF8Encoding(false));

            if (File.Exists(path))
            {
                try
                {
                    File.Replace(tmp, path, null);
                    return;
                }
                catch (IOException)
                {
                    // 跨卷/占用等情况下退化为覆盖
                }
                catch (UnauthorizedAccessException)
                {
                    // 同上
                }
            }

            if (File.Exists(path))
            {
                try { File.Delete(path); } catch { }
            }
            File.Move(tmp, path);
        }

        private static void TryBackupCorrupted(string path)
        {
            try
            {
                string backup = path + ".corrupted." + DateTime.Now.ToString("yyyyMMddHHmmss");
                File.Copy(path, backup, true);
            }
            catch
            {
            }
        }

        private static string Serialize<T>(T obj)
        {
            var serializer = new DataContractJsonSerializer(typeof(T));
            using (var ms = new MemoryStream())
            {
                serializer.WriteObject(ms, obj);
                return Encoding.UTF8.GetString(ms.ToArray());
            }
        }

        private static T Deserialize<T>(string json) where T : class
        {
            var serializer = new DataContractJsonSerializer(typeof(T));
            using (var ms = new MemoryStream(Encoding.UTF8.GetBytes(json)))
            {
                return serializer.ReadObject(ms) as T;
            }
        }

        #endregion

        public static string ConfigFilePath { get { return ConfigPath; } }
        public static string StateFilePath { get { return StatePath; } }
    }
}
