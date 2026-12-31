using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookPush.Services
{
    internal sealed class SignedUpdateManifest
    {
        public const int MaxManifestBytes=4096;
        public const int MaxExecutableBytes=5*1024*1024;
        public readonly string Version,FileName,Sha256;
        public readonly long Size;
        private readonly Version _number;
        private SignedUpdateManifest(string version,string fileName,long size,string hash,Version number)
        {Version=version;FileName=fileName;Size=size;Sha256=hash;_number=number;}
        public static SignedUpdateManifest Parse(byte[] data)
        {
            return Parse(data,new RSAParameters{Modulus=Convert.FromBase64String(UpdateSigningPublicKey.Modulus),
                Exponent=Convert.FromBase64String(UpdateSigningPublicKey.Exponent)});
        }
        public static SignedUpdateManifest Parse(byte[] data,RSAParameters publicKey)
        {
            if(data==null||data.Length==0||data.Length>MaxManifestBytes)throw new InvalidDataException("更新清单大小无效。");
            foreach(byte b in data)if(b!=10&&(b<32||b>126))throw new InvalidDataException("更新清单格式无效。");
            string[] lines=Encoding.ASCII.GetString(data).Split('\n');
            if(lines.Length!=7||lines[0]!="OutlookPush-Update-v1"||lines[6]!="")
                throw new InvalidDataException("更新清单格式无效。");
            string version=Field(lines[1],"version"),file=Field(lines[2],"file"),sizeText=Field(lines[3],"size"),
                sha=Field(lines[4],"sha256"),sigText=Field(lines[5],"signature");
            Version number;
            long size;
            if(!Regex.IsMatch(version,@"\A[0-9]+\.[0-9]+\.[0-9]+\z")||
                !System.Version.TryParse(version,out number)||number.ToString(3)!=version||
                number.Major>65535||number.Minor>65535||number.Build>65535)
                throw new InvalidDataException("更新版本无效。");
            if(file!="OutlookPush-"+version+".exe")throw new InvalidDataException("更新文件名无效。");
            if(!long.TryParse(sizeText,NumberStyles.None,CultureInfo.InvariantCulture,out size)||
                size.ToString(CultureInfo.InvariantCulture)!=sizeText||size<32768||size>MaxExecutableBytes)
                throw new InvalidDataException("更新包大小不允许。");
            if(!Regex.IsMatch(sha,@"\A[0-9a-f]{64}\z"))throw new InvalidDataException("更新包 SHA256 无效。");
            try
            {
                byte[] signature=Convert.FromBase64String(sigText);
                if(publicKey.Modulus==null||signature.Length!=publicKey.Modulus.Length||Convert.ToBase64String(signature)!=sigText)
                    throw new InvalidDataException("更新清单签名无效。");
                byte[] signed=Encoding.ASCII.GetBytes(string.Join("\n",lines,0,5)+"\n");
                using(var rsa=RSA.Create())
                {
                    rsa.ImportParameters(publicKey);
                    if(!rsa.VerifyData(signed,signature,HashAlgorithmName.SHA256,RSASignaturePadding.Pkcs1))
                        throw new InvalidDataException("更新清单签名无效。");
                }
            }
            catch(InvalidDataException){throw;}
            catch(Exception){throw new InvalidDataException("更新清单签名无效。");}
            return new SignedUpdateManifest(version,file,size,sha,number);
        }
        private static string Field(string line,string key)
        {
            string prefix=key+"=";
            if(!line.StartsWith(prefix,StringComparison.Ordinal)||line.Length==prefix.Length)
                throw new InvalidDataException("更新清单字段无效。");
            return line.Substring(prefix.Length);
        }
        public bool IsNewerThan(string installed)
        {
            Version old;
            if(!System.Version.TryParse(installed,out old))return false;
            var next=new Version(_number.Major,_number.Minor,_number.Build,0);
            old=new Version(old.Major,old.Minor,Math.Max(0,old.Build),Math.Max(0,old.Revision));
            return next>old;
        }
        public static byte[] ReadManifest(string path)
        {
            CheckRegularFile(path);
            using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read))
            {
                if(stream.Length<=0||stream.Length>MaxManifestBytes)throw new InvalidDataException("更新清单大小无效。");
                byte[] bytes=new byte[(int)stream.Length];
                int at=0;
                while(at<bytes.Length){int n=stream.Read(bytes,at,bytes.Length-at);if(n<=0)throw new InvalidDataException("更新清单不完整。");at+=n;}
                if(stream.ReadByte()!=-1)throw new InvalidDataException("更新清单已变化。");
                return bytes;
            }
        }
        public void VerifyExecutable(string path)
        {
            CheckRegularFile(path);
            using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read))
            {
                if(stream.Length!=Size)throw new InvalidDataException("更新包大小与签名不符。");
                using(var sha=SHA256.Create())
                    if(Hex(sha.ComputeHash(stream))!=Sha256)throw new InvalidDataException("更新包 SHA256 校验失败。");
                // OutlookPush is a managed AnyCPU PE32 application. Reject
                // other binary formats and executable architectures.
                if(!IsManagedPe32(stream))throw new InvalidDataException("更新包不是支持的 Windows .NET EXE。");
            }
            try
            {
                var asm=AssemblyName.GetAssemblyName(path);
                if(asm.Name!="OutlookPush"||asm.Version!=new Version(_number.Major,_number.Minor,_number.Build,0))
                    throw new InvalidDataException("更新包程序集名称或版本不符。");
            }
            catch(InvalidDataException){throw;}
            catch(Exception){throw new InvalidDataException("更新包程序集校验失败。");}
        }
        public static string FileSha256(string path)
        {
            CheckRegularFile(path);
            using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read))
            using(var sha=SHA256.Create())return Hex(sha.ComputeHash(stream));
        }
        internal static void CheckRegularFile(string path)
        {
            var attributes=File.GetAttributes(path);
            if((attributes&(FileAttributes.Directory|FileAttributes.ReparsePoint))!=0)
                throw new InvalidDataException("更新文件不是普通文件。");
        }
        private static string Hex(byte[] bytes){return BitConverter.ToString(bytes).Replace("-","").ToLowerInvariant();}
        private static bool IsManagedPe32(Stream stream)
        {
            try
            {
                using(var br=new BinaryReader(stream,Encoding.ASCII,true))
                {
                    if(stream.Length<512)return false;
                    stream.Position=0;if(br.ReadUInt16()!=0x5a4d)return false;
                    stream.Position=0x3c;int pe=br.ReadInt32();
                    if(pe<64||pe>stream.Length-24)return false;
                    stream.Position=pe;if(br.ReadUInt32()!=0x00004550||br.ReadUInt16()!=0x014c||br.ReadUInt16()==0)return false;
                    stream.Position=pe+20;int optional=br.ReadUInt16();
                    long header=pe+24;
                    if(optional<216||header+optional>stream.Length)return false;
                    stream.Position=header;if(br.ReadUInt16()!=0x010b)return false;
                    stream.Position=header+92;if(br.ReadUInt32()<15)return false;
                    stream.Position=header+208;return br.ReadUInt32()!=0&&br.ReadUInt32()!=0;
                }
            }
            catch(Exception){return false;}
        }
    }
}
