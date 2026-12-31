using System;
using System.Collections.Generic;
using System.IO;
using System.Globalization;
using System.Net;
using System.Net.Sockets;
using System.Net.Security;
using System.Runtime.Serialization.Json;
using System.Security.Authentication;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookPush.MailApi
{
    internal sealed class MailApiServer : IDisposable
    {
        private volatile MailApiPairing _paired;
        private readonly IPAddress _bind;
        private readonly MailPairingOffer _offer;
        private readonly Func<MailApiPairing,bool> _approve;
        private readonly Action<MailApiPairing> _persist;
        public bool IsPaired {get{return _paired!=null;}}
        public MailApiPairing ActivePairing {get{return _paired;}}
        public MailPairingOffer Offer {get{return _offer;}}
        public bool PairingExpired {get{return !IsPaired&&_offer!=null&&_offer.Expired;}}
        public string BindAddress {get{return _bind.ToString();}}
        private readonly X509Certificate2 _certificate;
        private readonly Func<MailRequest,MailQueryResult> _read;
        private readonly SynchronizationContext _sta;
        private readonly MailReplyService _reply;
        private readonly Func<bool?,MailQueryResult> _push;
        private volatile bool _pushManagementEnabled;
        public bool PushManagementEnabled { get { return IsPaired&&_push!=null&&_pushManagementEnabled; } }
        public void SetPushManagementEnabled(bool enabled){_pushManagementEnabled=IsPaired&&enabled;}
        public bool ReplyEnabled {get{return IsPaired&&_reply!=null&&_reply.Enabled;}}
        public void SetReplyEnabled(bool enabled){if(_reply!=null)_reply.SetEnabled(IsPaired&&enabled);}
        private readonly TcpListener _listener;
        private readonly object _gate = new object();
        private TcpClient _active;
        private volatile bool _stopped;
        private Thread _thread;
        public int Port {get {return ((IPEndPoint)_listener.LocalEndpoint).Port;}}
        public string ServerPin {get {return Fingerprint(_certificate);}}

        public MailApiServer(IPAddress bind,int port,IPAddress allowed,string clientPin, X509Certificate2 certificate,
            SynchronizationContext sta,Func<MailRequest,MailQueryResult> read,MailReplyService reply=null,Func<bool?,MailQueryResult> push=null)
        {
            if(bind==null||allowed==null||bind.AddressFamily!=AddressFamily.InterNetwork||
                allowed.AddressFamily!=AddressFamily.InterNetwork||bind.Equals(IPAddress.Any)||allowed.Equals(IPAddress.Any))
                throw new ArgumentException("An exact IPv4 address is required.");
            if(string.IsNullOrEmpty(clientPin)||clientPin.Length!=64||certificate==null||!certificate.HasPrivateKey)
                throw new ArgumentException("A paired certificate is required.");
            _bind=bind;_paired=new MailApiPairing{BindAddress=bind.ToString(),ReaderAddress=allowed.ToString(),ReaderCertificateSha256=clientPin.ToLowerInvariant(),Port=port};_certificate=certificate;
            _sta=sta;_read=read??throw new ArgumentNullException("read");_reply=reply;_push=push;
            _listener=new TcpListener(bind,port);
        }
        public MailApiServer(IPAddress bind,int port,X509Certificate2 certificate,SynchronizationContext sta,
            Func<MailRequest,MailQueryResult> read,MailPairingOffer offer,Func<MailApiPairing,bool> approve,Action<MailApiPairing> persist,
            MailReplyService reply=null,Func<bool?,MailQueryResult> push=null)
        {
            if(bind==null||!MailApiPairing.IsLocalIPv4(bind.ToString())||certificate==null||!certificate.HasPrivateKey||offer==null||approve==null||persist==null)
                throw new ArgumentException("Exact private IPv4 and locally confirmed pairing required.");
            _bind=bind;_certificate=certificate;_sta=sta;_read=read??throw new ArgumentNullException("read");
            _offer=offer;_approve=approve;_persist=persist;_reply=reply;_push=push;_listener=new TcpListener(bind,port);
        }
        public static X509Certificate2 CreateServerCertificate()
        {
            using(var rsa=RSA.Create())
            {
                rsa.KeySize=2048;
                var request=new CertificateRequest("CN=OutlookPush Public Mail Interface",rsa,HashAlgorithmName.SHA256,RSASignaturePadding.Pkcs1);
                request.CertificateExtensions.Add(new X509BasicConstraintsExtension(false,false,0,true));
                request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature|X509KeyUsageFlags.KeyEncipherment,true));
                var oids=new OidCollection();oids.Add(new Oid("1.3.6.1.5.5.7.3.1"));
                request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension(oids,false));
                using(var temporary=request.CreateSelfSigned(DateTimeOffset.Now.AddMinutes(-5),DateTimeOffset.Now.AddDays(30)))
                {
                    var bytes=temporary.Export(X509ContentType.Pfx,"");
                    try{return new X509Certificate2(bytes,"",X509KeyStorageFlags.UserKeySet);}
                    finally{Array.Clear(bytes,0,bytes.Length);}
                }
            }
        }
        public static string Fingerprint(X509Certificate cert)
        {
            using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(cert.GetRawCertData())).Replace("-","").ToLowerInvariant();
        }
        public void Start()
        {
            if(_thread!=null||_stopped)throw new InvalidOperationException();
            _listener.Start(3);
            _thread=new Thread(Loop){IsBackground=true,Name="OutlookPush-ReadOnlyApi"};
            _thread.Start();
        }
        private void Loop()
        {
            try
            {
                while(!_stopped)
                {
                    TcpClient c=null;
                    try
                    {
                        c=_listener.AcceptTcpClient();
                        if(_stopped)break;
                        var remote=((IPEndPoint)c.Client.RemoteEndPoint).Address;
                        var paired=_paired;
                        if(paired!=null ? remote.ToString()!=paired.ReaderAddress :
                            (_offer==null||!_offer.CanAttempt||!MailApiPairing.IsLocalIPv4(remote.ToString())))continue;
                        lock(_gate){if(_stopped)break;_active=c;}
                        c.ReceiveTimeout=8000;c.SendTimeout=8000;
                        using(var ssl=new SslStream(c.GetStream(),false,
                            (obj,certificate,chain,errors)=>certificate!=null&&
                            (paired!=null?Fingerprint(certificate)==paired.ReaderCertificateSha256:
                            _offer!=null&&_offer.CanAttempt&&ValidPairingCertificate(certificate))))
                        {
                            ssl.ReadTimeout=8000;ssl.WriteTimeout=8000;
                            ssl.AuthenticateAsServer(_certificate,true,SslProtocols.Tls12,false);
                            if(!ssl.IsAuthenticated||!ssl.IsEncrypted||!ssl.IsMutuallyAuthenticated)continue;
                            if(paired==null)ServePairing(ssl,remote,Fingerprint(ssl.RemoteCertificate));
                            else Serve(ssl);
                        }
                    }
                    catch(Exception){if(_stopped)break;/* Never log requests, identities or mailbox details. */}
                    finally{lock(_gate){_active=null;}if(c!=null)c.Close();}
                }
            }
            finally{_certificate.Dispose();}
        }
        private static bool ValidPairingCertificate(X509Certificate certificate)
        {
            using(var cert=new X509Certificate2(certificate))
            {
                var now=DateTime.UtcNow;
                return cert.NotBefore.ToUniversalTime()<=now&&cert.NotAfter.ToUniversalTime()>=now;
            }
        }
        private void ServePairing(Stream ssl,IPAddress remote,string clientPin)
        {
            var first=Line(ssl,1024).Split(' ');
            if(first.Length!=3||first[0]!="POST"||first[1]!="/v1/pair"||(first[2]!="HTTP/1.1"&&first[2]!="HTTP/1.0"))
            {Reply(ssl,403,MailQueryResult.Fail("pairing_required"));return;}
            var headers=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            int total=0;
            while(true)
            {
                string header=Line(ssl,1024);total+=header.Length;
                if(total>4096||headers.Count>=20)return;
                if(header=="")break;
                int at=header.IndexOf(':');if(at<1)return;
                string name=header.Substring(0,at),value=header.Substring(at+1).Trim();
                if(headers.ContainsKey(name))return;headers[name]=value;
            }
            string length,type;
            if(headers.ContainsKey("Transfer-Encoding")||!headers.TryGetValue("Content-Type",out type)||type!="application/x-www-form-urlencoded"||
               !headers.TryGetValue("Content-Length",out length)||length!="37")
            {Reply(ssl,403,MailQueryResult.Fail("pairing_invalid"));return;}
            byte[] bytes=new byte[37];int read=0;
            while(read<bytes.Length){int n=ssl.Read(bytes,read,bytes.Length-read);if(n<=0)return;read+=n;}
            string body=Encoding.ASCII.GetString(bytes);Array.Clear(bytes,0,bytes.Length);
            if(!body.StartsWith("code=",StringComparison.Ordinal)||_stopped||_offer==null||!_offer.TryClaim(body.Substring(5)))
            {Reply(ssl,403,MailQueryResult.Fail("pairing_invalid"));return;}
            var proposal=new MailApiPairing{BindAddress=_bind.ToString(),ReaderAddress=remote.ToString(),ReaderCertificateSha256=clientPin,Port=Port};
            proposal.Validate();
            Func<bool> run=()=>!_stopped&&!_offer.Expired&&_approve(proposal);
            bool approved=false;
            if(_sta==null){approved=run();}
            else
            {
                var tcs=new TaskCompletionSource<bool>();
                _sta.Post(_=>{
                    if(_stopped||_offer.Expired||tcs.Task.IsCompleted){tcs.TrySetResult(false);return;}
                    try{tcs.TrySetResult(run());}catch{tcs.TrySetResult(false);}
                },null);
                if(tcs.Task.Wait(_offer.RemainingMilliseconds))approved=tcs.Task.Result;
                else tcs.TrySetResult(false);
            }
            if(_stopped)return;
            if(!approved||_offer.Expired){Reply(ssl,403,MailQueryResult.Fail("pairing_denied_or_expired"));return;}
            // Only the server commits the candidate after the local approval
            // returned in time; a late dialog or a failed write cannot grant access.
            lock(_gate)
            {
                if(_stopped||_offer.Expired){Reply(ssl,403,MailQueryResult.Fail("pairing_denied_or_expired"));return;}
                try{_persist(proposal);}catch{Reply(ssl,409,MailQueryResult.Fail("pairing_save_failed"));return;}
                _paired=proposal;
            }
            Reply(ssl,200,new MailQueryResult{Ok=true});
        }
        private static string Line(Stream stream, int max)
        {
            using(var m=new MemoryStream())
            {
                while(m.Length<=max)
                {
                    int n=stream.ReadByte();if(n<0)throw new EndOfStreamException();
                    if(n==10){var bytes=m.ToArray();if(bytes.Length==0||bytes[bytes.Length-1]!=13)throw new IOException("Bad line");return Encoding.ASCII.GetString(bytes,0,bytes.Length-1);}
                    if(n>127||n<32&&n!=13)throw new IOException("Bad character");
                    m.WriteByte((byte)n);
                }
            }
            throw new IOException("Line too long");
        }
        private void Serve(Stream ssl)
        {
            var first=Line(ssl,8192).Split(' ');
            if(first.Length!=3||(first[2]!="HTTP/1.1"&&first[2]!="HTTP/1.0"))return;
            var headers=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            int total=0;
            while(true)
            {
                string header=Line(ssl,4096);
                total+=header.Length;if(total>16384||headers.Count>=40)return;
                if(header=="")break;
                int i=header.IndexOf(':');if(i<1)return;
                string name=header.Substring(0,i),value=header.Substring(i+1).Trim();
                if(headers.ContainsKey(name))return;headers[name]=value;
            }
            if(first[1]=="/v1/push"&&(first[0]=="GET"||first[0]=="POST"))
            {
                ServePush(ssl,first[0],headers);return;
            }
            if(first[0]=="POST"&&(first[1]=="/v1/reply/prepare"||first[1]=="/v1/reply/send"||first[1]=="/v1/compose/prepare"||first[1]=="/v1/compose/send"))
            {
                ServeReply(ssl,first[1].StartsWith("/v1/compose/",StringComparison.Ordinal)?"compose_"+first[1].Substring("/v1/compose/".Length):first[1].Substring("/v1/reply/".Length),headers);
                return;
            }
            string length;
            if(headers.ContainsKey("Transfer-Encoding")||(headers.TryGetValue("Content-Length",out length)&&length!="0"))
            {Reply(ssl,400,MailQueryResult.Fail("request_body_forbidden"));return;}
            MailRequest req;
            if(!MailApiContract.TryParse(first[0],first[1],out req))
            {Reply(ssl,400,MailQueryResult.Fail("invalid_read_request"));return;}
            if(_stopped)return;
            MailQueryResult response;
            if(_sta==null){response=_read(req);}
            else
            {
                var tcs=new TaskCompletionSource<MailQueryResult>();
                _sta.Post(_=>{
                    if(_stopped||tcs.Task.IsCompleted)return;
                    try{tcs.TrySetResult(_read(req));}
                    catch(Exception){tcs.TrySetResult(MailQueryResult.Fail("read_failed"));}
                },null);
                if(!tcs.Task.Wait(25000)){tcs.TrySetResult(MailQueryResult.Fail("read_timeout"));}
                response=tcs.Task.Result;
            }
            if(req.IsHealth&&response.Ok)
            {
                response.ReplyEnabled=ReplyEnabled;
                response.ComposeAvailable=_reply!=null&&_reply.ComposeAvailable;
                if(_reply!=null){response.ReplyModes=new[]{"all","single"};response.ReplyQuoteModes=new[]{"signature_only","native"};response.DefaultQuoteMode="signature_only";response.ReplyFormatting="safe_bold";response.ReplyAttachmentPolicy="omit_regular";response.ReplyMissingImagePolicy="omit_unresolved";}
            }
            if(!_stopped)Reply(ssl,response.Ok?200:503,response);
        }
        private void ServePush(Stream ssl,string method,Dictionary<string,string> headers)
        {
            string length,type;
            bool? desired=null;
            if(headers.ContainsKey("Transfer-Encoding"))
            {Reply(ssl,400,MailQueryResult.Fail("invalid_push_request"));return;}
            if(method=="POST")
            {
                int count;
                if(!headers.TryGetValue("Content-Type",out type)||type!="application/x-www-form-urlencoded"||
                    !headers.TryGetValue("Content-Length",out length)||!int.TryParse(length,NumberStyles.None,CultureInfo.InvariantCulture,out count)||count<1||count>128)
                {Reply(ssl,400,MailQueryResult.Fail("invalid_push_request"));return;}
                byte[] bytes=new byte[count];int at=0;
                while(at<count){int n=ssl.Read(bytes,at,count-at);if(n<=0)return;at+=n;}
                string body=Encoding.ASCII.GetString(bytes);
                if(body=="enabled=true")desired=true;else if(body=="enabled=false")desired=false;
                else {Reply(ssl,400,MailQueryResult.Fail("invalid_push_request"));return;}
            }
            else if(headers.TryGetValue("Content-Length",out length)&&length!="0")
            {Reply(ssl,400,MailQueryResult.Fail("request_body_forbidden"));return;}
            if(_push==null){Reply(ssl,404,MailQueryResult.Fail("push_unavailable"));return;}
            if(desired.HasValue&&!PushManagementEnabled){Reply(ssl,403,MailQueryResult.Fail("push_management_disabled"));return;}
            Func<MailQueryResult> run=()=>{
                // Recheck the local grant on the STA, after any queued delay.
                if(_stopped||desired.HasValue&&!PushManagementEnabled)return MailQueryResult.Fail("push_management_disabled");
                try{var result=_push(desired);result.PushManagementEnabled=PushManagementEnabled;return result;}
                catch{return MailQueryResult.Fail("push_state_failed");}
            };
            MailQueryResult response;
            if(_sta==null)response=run();
            else
            {
                var tcs=new TaskCompletionSource<MailQueryResult>();
                _sta.Post(_=>{if(!tcs.Task.IsCompleted)tcs.TrySetResult(run());},null);
                if(!tcs.Task.Wait(25000))tcs.TrySetResult(MailQueryResult.Fail(desired.HasValue?"push_outcome_unknown":"push_timeout"));
                response=tcs.Task.Result;
            }
            if(!_stopped)Reply(ssl,response.Ok?200:response.Error=="push_management_disabled"?403:409,response);
        }

        private void ServeReply(Stream ssl,string action,Dictionary<string,string> headers)
        {
            string type,rawLength;
            int count;
            if(headers.ContainsKey("Transfer-Encoding")||!headers.TryGetValue("Content-Type",out type)||
                type!="application/x-www-form-urlencoded"||!headers.TryGetValue("Content-Length",out rawLength)||
                !int.TryParse(rawLength,NumberStyles.None,CultureInfo.InvariantCulture,out count)||count<1||count>150000)
            {Reply(ssl,400,MailQueryResult.Fail("invalid_reply_request"));return;}
            // Drain one bounded request before returning; this avoids a TCP reset
            // when an authorized client submits to a disabled endpoint.
            byte[] bytes=new byte[count];
            int at=0;
            while(at<count){int n=ssl.Read(bytes,at,count-at);if(n<=0)return;at+=n;}
            foreach(byte b in bytes)if(b<32||b>126){Reply(ssl,400,MailQueryResult.Fail("invalid_reply_request"));return;}
            if(!ReplyEnabled){Reply(ssl,403,MailQueryResult.Fail("reply_disabled"));return;}
            string body=Encoding.ASCII.GetString(bytes);
            MailQueryResult response;
            if(_sta==null){response=_reply.Handle(action,body);}
            else
            {
                var tcs=new TaskCompletionSource<MailQueryResult>();
                _sta.Post(_=>{
                    if(_stopped||tcs.Task.IsCompleted)return;
                    try{tcs.TrySetResult(_reply.Handle(action,body));}
                    catch(Exception){tcs.TrySetResult(MailQueryResult.Fail("reply_failed"));}
                },null);
                // If Outlook has begun Send at timeout its outcome cannot be
                // inferred; the durable marker prohibits re-submission.
                if(!tcs.Task.Wait(25000))tcs.TrySetResult(MailQueryResult.Fail((action=="send"||action=="compose_send")?"send_outcome_unknown":"reply_timeout"));
                response=tcs.Task.Result;
            }
            if(!_stopped)Reply(ssl,response.Ok?200:response.Error=="reply_disabled"?403:409,response);
        }

        private static void Reply(Stream ssl,int status,MailQueryResult response)
        {
            byte[] json;
            using(var m=new MemoryStream()){new DataContractJsonSerializer(typeof(MailQueryResult)).WriteObject(m,response);json=m.ToArray();}
            var h=Encoding.ASCII.GetBytes("HTTP/1.1 "+status+(status==200?" OK":" Error")+"\r\nContent-Type: application/json; charset=utf-8\r\nCache-Control: no-store\r\nX-Content-Type-Options: nosniff\r\nConnection: close\r\nContent-Length: "+json.Length+"\r\n\r\n");
            ssl.Write(h,0,h.Length);ssl.Write(json,0,json.Length);ssl.Flush();
        }
        public void Dispose()
        {
            _stopped=true;try{_listener.Stop();}catch{}
            lock(_gate){try{if(_active!=null)_active.Close();}catch{}}
            if(_thread==null)_certificate.Dispose();
            // Never block Outlook's STA waiting for a request posted to it.
        }
    }
}
