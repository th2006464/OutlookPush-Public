using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text.RegularExpressions;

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
        private static bool IsLocalIPv4(string text)
        {
            IPAddress ip;
            if(!IPAddress.TryParse(text,out ip)||ip.AddressFamily!=AddressFamily.InterNetwork||ip.ToString()!=text)return false;
            var b=ip.GetAddressBytes();
            return b[0]==10||(b[0]==172&&b[1]>=16&&b[1]<=31)||(b[0]==192&&b[1]==168)||
                (b[0]==100&&b[1]>=64&&b[1]<=127)||b[0]==127;
        }
    }
}
