using System;
using System.IO;

namespace OutlookPush.Services
{
    // Atomic replacement on the installation volume. Keep backup and any
    // failed candidate; never delete configuration or an existing backup.
    internal static class UpdateFileTransaction
    {
        public static void CopyNew(string source,string destination)
        {
            SignedUpdateManifest.CheckRegularFile(source);
            using(var input=new FileStream(source,FileMode.Open,FileAccess.Read,FileShare.Read))
            using(var output=new FileStream(destination,FileMode.CreateNew,FileAccess.Write,FileShare.None))
            {input.CopyTo(output);output.Flush(true);}
        }
        public static void Replace(string candidate,string target,string backup)
        {
            SameDirectory(candidate,target,backup);
            SignedUpdateManifest.CheckRegularFile(candidate);
            SignedUpdateManifest.CheckRegularFile(target);
            if(File.Exists(backup)||Directory.Exists(backup))throw new IOException("备份名称已存在。");
            File.Replace(candidate,target,backup,false);
        }
        public static void Rollback(string target,string backup,string failed)
        {
            SameDirectory(target,backup,failed);
            if(File.Exists(failed)||Directory.Exists(failed))throw new IOException("回滚文件名称已存在。");
            string restore=Path.Combine(Path.GetDirectoryName(target),".outlookpush-restore-"+Guid.NewGuid().ToString("N")+".tmp");
            CopyNew(backup,restore);
            if(SignedUpdateManifest.FileSha256(restore)!=SignedUpdateManifest.FileSha256(backup))
                throw new IOException("回滚备份校验失败。");
            Replace(restore,target,failed);
        }
        public static void RestoreMissingTarget(string target,string verifiedOld)
        {
            if(File.Exists(target)||Directory.Exists(target))throw new IOException("旧程序路径已出现新文件。");
            string restore=Path.Combine(Path.GetDirectoryName(target),".outlookpush-restore-"+Guid.NewGuid().ToString("N")+".tmp");
            CopyNew(verifiedOld,restore);
            if(SignedUpdateManifest.FileSha256(restore)!=SignedUpdateManifest.FileSha256(verifiedOld))
                throw new IOException("回滚备份校验失败。");
            File.Move(restore,target); // no overwrite
        }
        private static void SameDirectory(string first,string second,string third)
        {
            string a=Path.GetFullPath(first),b=Path.GetFullPath(second),c=Path.GetFullPath(third);
            if(string.Equals(a,b,StringComparison.OrdinalIgnoreCase)||string.Equals(a,c,StringComparison.OrdinalIgnoreCase)||string.Equals(b,c,StringComparison.OrdinalIgnoreCase)||
                !string.Equals(Path.GetDirectoryName(a),Path.GetDirectoryName(b),StringComparison.OrdinalIgnoreCase)||
                !string.Equals(Path.GetDirectoryName(a),Path.GetDirectoryName(c),StringComparison.OrdinalIgnoreCase))
                throw new IOException("更新必须在同一安装目录原子替换。");
        }
    }
}
