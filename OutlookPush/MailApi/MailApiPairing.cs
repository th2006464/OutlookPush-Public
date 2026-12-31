using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text.RegularExpressions;
using System.Security.Cryptography;

namespace OutlookPush.MailApi
{
    // Public edition has no built-in identity, address or certificate.
    [DataContract]
    internal sealed class MailApiPairing
    {
        [DataMember(IsRequired=true)] public string BindAddress {get;set;}
        [DataMember(IsRequired=true)] public string ReaderAddress {get;set;}
        [DataMember(IsRequired=true)] public string ReaderCertificateSha256 {get;set;}
        [DataMember(IsRequired=true)] public int Port {get;set;}

        public static MailApiPairing Load(string path)
        {
            using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read))
            {
                if(stream.Length==0||stream.Length>16384)throw new InvalidDataException("Invalid pairing file size.");
                // Windows PowerShell writes a UTF-8 BOM; skip it before JSON deserialization.
                if(stream.ReadByte()!=0xef||stream.ReadByte()!=0xbb||stream.ReadByte()!=0xbf)stream.Position=0;
                var value=(MailApiPairing)new DataContractJsonSerializer(typeof(MailApiPairing)).ReadObject(stream);
                if(value==null)throw new InvalidDataException("Pairing is required.");
                value.Validate();
                return value;
            }
        }
        internal void Validate()
        {
            if(!IsLocalIPv4(BindAddress)||!IsLocalIPv4(ReaderAddress)||Port<1024||Port>65535||
                !Regex.IsMatch(ReaderCertificateSha256??"",@"\A[0-9a-fA-F]{64}\z")||
                Regex.IsMatch(ReaderCertificateSha256??"",@"\A0{64}\z"))
                throw new InvalidDataException("Pairing requires exact private IPv4 addresses, a non-privileged port and a SHA256 certificate fingerprint.");
            ReaderCertificateSha256=ReaderCertificateSha256.ToLowerInvariant();
        }
        public void Save(string path)
        {
            Validate();
            string temporary=path+"."+Guid.NewGuid().ToString("N")+".tmp";
            try
            {
                using(var f=new FileStream(temporary,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                {new DataContractJsonSerializer(typeof(MailApiPairing)).WriteObject(f,this);f.Flush(true);}
                if(File.Exists(path))File.Replace(temporary,path,null);
                else File.Move(temporary,path);
            }
            finally{if(File.Exists(temporary))File.Delete(temporary);}
        }
        internal static bool IsLocalIPv4(string text)
        {
            IPAddress ip;
            if(!IPAddress.TryParse(text,out ip)||ip.AddressFamily!=AddressFamily.InterNetwork||ip.ToString()!=text)return false;
            var b=ip.GetAddressBytes();
            return b[0]==10||(b[0]==172&&b[1]>=16&&b[1]<=31)||(b[0]==192&&b[1]==168)||
                (b[0]==100&&b[1]>=64&&b[1]<=127)||b[0]==127;
        }
    }
    // A pairing offer is process-local, short-lived and consumed before
    // displaying a local approval dialog. Neither code nor private key is persisted.
    internal sealed class MailPairingOffer
    {
        readonly Func<DateTime> _clock;
        readonly DateTime _expires;
        readonly object _gate=new object();
        bool _claimed;int _failures;
        public string Code {get;private set;}
        public DateTime ExpiresUtc {get{return _expires;}}
        public bool Expired {get{return _clock()>=_expires;}}
        public bool CanAttempt {get{lock(_gate)return !Expired&&!_claimed&&_failures<8;}}
        public int RemainingMilliseconds {get{return (int)Math.Max(0,Math.Min(300000,(_expires-_clock()).TotalMilliseconds));}}
        public MailPairingOffer(Func<DateTime> clock=null)
        {
            _clock=clock??(()=>DateTime.UtcNow);_expires=_clock().AddMinutes(5);
            var bytes=new byte[16];using(var rng=RandomNumberGenerator.Create())rng.GetBytes(bytes);
            Code=BitConverter.ToString(bytes).Replace("-","").ToLowerInvariant();Array.Clear(bytes,0,bytes.Length);
        }
        public bool TryClaim(string code)
        {
            lock(_gate)
            {
                if(Expired||_claimed||_failures>=8)return false;
                if(code==null||code.Length!=Code.Length){_failures++;return false;}
                int mismatch=0;for(int i=0;i<Code.Length;i++)mismatch|=Code[i]^code[i];
                if(mismatch!=0){_failures++;return false;}
                _claimed=true;return true;
            }
        }
    }
}
