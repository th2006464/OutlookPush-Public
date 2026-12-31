using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Net.Security;
using System.Security.Authentication;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using OutlookPush.MailApi;
class TransportTests
{
 static X509Certificate2 Cert(string name, bool client)
 {
  using(var rsa=RSA.Create(2048))
  {
   var req=new CertificateRequest("CN="+name,rsa,HashAlgorithmName.SHA256,RSASignaturePadding.Pkcs1);
   var oids=new OidCollection();oids.Add(new Oid(client?"1.3.6.1.5.5.7.3.2":"1.3.6.1.5.5.7.3.1"));
   req.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension(oids,false));
   return req.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1));
  }
 }
 static void Assert(bool value,string message){if(!value)throw new Exception(message);}
 static string Request(int port,string pin,X509Certificate2 cert,string request)
 {
  using(var c=new TcpClient("127.0.0.1",port))
  using(var ssl=new SslStream(c.GetStream(),false,(s,x,chain,errors)=>x!=null&&MailApiServer.Fingerprint(x)==pin))
  {
   c.ReceiveTimeout=4000;c.SendTimeout=4000;
   ssl.ReadTimeout=4000;ssl.WriteTimeout=4000;
   ssl.AuthenticateAsClient("test",cert==null?new X509CertificateCollection():new X509CertificateCollection{cert},SslProtocols.Tls12,false);
   byte[] b=Encoding.ASCII.GetBytes(request);ssl.Write(b,0,b.Length);ssl.Flush();
   using(var read=new StreamReader(ssl,Encoding.UTF8))return read.ReadToEnd();
  }
 }
 static bool Rejected(int port,string pin,X509Certificate2 cert)
 {
  try{return !Request(port,pin,cert,"GET /health HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("200 OK");}
  catch(AuthenticationException){return true;}catch(IOException){return true;}catch(SocketException){return true;}
 }
 static string Post(int port,string pin,X509Certificate2 cert,string path,string body)
 {return Request(port,pin,cert,"POST "+path+" HTTP/1.1\r\nHost: localhost\r\nContent-Type: application/x-www-form-urlencoded\r\nContent-Length: "+Encoding.ASCII.GetByteCount(body)+"\r\n\r\n"+body);}
 public static void RunPairingFixture(string path)
 {
  var offer=new MailPairingOffer();
  using(var server=new MailApiServer(IPAddress.Loopback,0,Cert("synthetic-pair-server",false),null,
   req=>new MailQueryResult{Ok=true,Connected=true},offer,p=>true,p=>p.Save(path)))
  {
   server.Start();
   Console.WriteLine("{\"version\":1,\"host\":\"127.0.0.1\",\"port\":"+server.Port+
    ",\"serverPin\":\""+server.ServerPin+"\",\"code\":\""+offer.Code+"\",\"expiresUtc\":\""+offer.ExpiresUtc.ToString("o")+"\"}");
   Console.Out.Flush();
   Console.ReadLine();
  }
 }
 static void AutoPairing()
 {
  var path=Path.Combine(Path.GetTempPath(),"pairing-"+Guid.NewGuid().ToString("N")+".json");
  try{
   using(var client=Cert("new-reader",true))
   using(var other=Cert("other-reader",true))
   {
    var offer=new MailPairingOffer();
    int approved=0,reads=0;
    using(var server=new MailApiServer(IPAddress.Loopback,0,Cert("pair-server",false),null,req=>{reads++;return new MailQueryResult{Ok=true};},offer,
      p=>{approved++;return true;},p=>p.Save(path)))
    {
     server.Start();int port=server.Port;string pin=server.ServerPin;
     Assert(Rejected(port,pin,client)&&reads==0,"unpaired cannot read");
     Assert(Rejected(port,pin,null)&&reads==0,"unpaired requires certificate");
     Assert(Post(port,pin,client,"/v1/pair","code="+new string('0',32)).Contains("403 Error")&&approved==0,"wrong code cannot prompt");
     Assert(Post(port,pin,client,"/v1/pair","code="+offer.Code).Contains("200 OK")&&approved==1,"approved pairing");
     var saved=MailApiPairing.Load(path);
     Assert(saved.ReaderCertificateSha256==MailApiServer.Fingerprint(client)&&saved.ReaderAddress=="127.0.0.1"&&saved.Port==port,"save actual authenticated client");
     Assert(Request(port,pin,client,"GET /health HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("200 OK")&&reads==1,"approved client can read");
     Assert(Rejected(port,pin,other)&&reads==1,"unapproved cert cannot read after pairing");
     Assert(Post(port,pin,client,"/v1/pair","code="+offer.Code).Contains("400 Error")&&approved==1,"pair request cannot replay");
     Assert(!server.ReplyEnabled&&!server.PushManagementEnabled,"new pairing does not grant write permissions");
    }
    var denied=new MailPairingOffer();int denials=0;
    using(var server=new MailApiServer(IPAddress.Loopback,0,Cert("denied-server",false),null,req=>{reads++;return new MailQueryResult{Ok=true};},denied,p=>{denials++;return false;},p=>{throw new Exception("denied must not persist");}))
    {
     server.Start();var port=server.Port;var pin=server.ServerPin;
     Assert(Post(port,pin,client,"/v1/pair","code="+denied.Code).Contains("403 Error")&&denials==1,"local denial");
     Assert(Rejected(port,pin,client)&&reads==1,"denied reader cannot access");
    }
    var badSave=new MailPairingOffer();
    using(var server=new MailApiServer(IPAddress.Loopback,0,Cert("save-failed-server",false),null,req=>{reads++;return new MailQueryResult{Ok=true};},badSave,p=>true,p=>{throw new IOException("synthetic save failure");}))
    {
     server.Start();var port=server.Port;var pin=server.ServerPin;
     Assert(Post(port,pin,client,"/v1/pair","code="+badSave.Code).Contains("409 Error"),"save failure reported");
     Assert(Rejected(port,pin,client)&&reads==1,"failed save cannot grant read access");
    }
    var now=DateTime.UtcNow;var expiring=new MailPairingOffer(()=>now);
    now=now.AddMinutes(6);
    Assert(expiring.Expired&&!expiring.TryClaim(expiring.Code),"expired offer cannot be claimed");
   }
  }finally{if(File.Exists(path))File.Delete(path);}
  Console.WriteLine("One-time pairing, local approval, deny and expiry, exact authenticated peer, persistence and replay tests passed.");
 }
 public static void Run()
 {
  AutoPairing();
  using(var client=Cert("reader",true))
  using(var rejected=Cert("other",true))
  {
   var serverCert=Cert("server",false);
   int reads=0;bool pushOn=false;int writes=0;
   using(var server=new MailApiServer(IPAddress.Loopback,0,IPAddress.Loopback,MailApiServer.Fingerprint(client),serverCert,null,
     req=>{Interlocked.Increment(ref reads);return new MailQueryResult{Ok=true,Connected=true,Folder=req.Folder,Scope=req.Kind};},push: desired=>{if(desired.HasValue){if(desired.Value!=pushOn){writes++;pushOn=desired.Value;}}return new MailQueryResult{Ok=true,PushEnabled=pushOn,PushConfigured=true};}))
   {
    server.Start();int port=server.Port;string pin=server.ServerPin;
    Assert(Request(port,pin,client,"GET /v1/push HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("\"pushEnabled\":false"),"paired push status");
    Assert(Post(port,pin,client,"/v1/push","enabled=true").Contains("403 Error")&&writes==0,"push management defaults off");
    server.SetPushManagementEnabled(true);
    Assert(Post(port,pin,client,"/v1/push","enabled=true&replyEnabled=true").Contains("400 Error")&&writes==0,"only exact boolean permitted");
    Assert(Post(port,pin,client,"/v1/push","enabled=true").Contains("\"pushEnabled\":true")&&writes==1&&!server.ReplyEnabled,"remote enable only push");
    Assert(Post(port,pin,client,"/v1/push","enabled=true").Contains("200 OK")&&writes==1,"idempotent enable");
    Assert(Post(port,pin,client,"/v1/push","enabled=false").Contains("\"pushEnabled\":false")&&writes==2,"remote disable");
    server.SetPushManagementEnabled(false);
    Assert(Post(port,pin,client,"/v1/push","enabled=true").Contains("403 Error")&&writes==2,"revoked remote push");
    Assert(Rejected(port,pin,null),"missing client auth");
    Assert(Rejected(port,pin,rejected),"wrong cert");
    Assert(reads==0,"unauthenticated request reached mailbox");
    Assert(Request(port,pin,client,"POST /v1/mail?folder=inbox HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("400 Error"),"POST");
    Assert(reads==0,"write request reached mailbox");
    Assert(Request(port,pin,client,"POST /v1/reply/prepare HTTP/1.1\r\nHost: localhost\r\nContent-Type: application/x-www-form-urlencoded\r\nContent-Length: 22\r\n\r\nentryId=AA&body=hello!").Contains("403 Error"),"reply capability must be off by default");
    Assert(reads==0,"disabled reply reached read handler");
    Assert(Request(port,pin,client,"GET /v1/mail?folder=sent HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("200 OK"),"paired read");
    Assert(reads==1,"read count");
    Assert(Request(port,pin,client,"GET /v1/mail?folder=inbox HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("200 OK"),"inbox read");
    Assert(reads==2,"read count");
    Assert(Request(port,pin,client,"GET /v1/mail-stats?folder=inbox HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("\"scope\":\"stats\""),"paired stats");
    Assert(Request(port,pin,client,"GET /v1/mail-index?folder=sent HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("\"scope\":\"index\""),"paired index");
    Assert(Request(port,pin,client,"GET /v1/mail-body?folder=sent&entryId=ABC HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("\"scope\":\"entry\""),"paired body");
    Assert(!server.ReplyEnabled&&reads==5,"learning routes read-only");
    Assert(Request(port,pin,client,"POST /v1/mail-body?folder=sent&entryId=ABC HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("400 Error")&&reads==5,"reject unauthorized body write");

   }
  }
  string ledger=Path.Combine(Path.GetTempPath(),"reply-tls-test-"+Guid.NewGuid().ToString("N"));
  try
  {
   using(var client=Cert("reply-reader",true))
   using(var other=Cert("not-reader",true))
   {
    var serverCert=Cert("reply-server",false);
    int submits=0;
    string submittedBody=null;
    var replyService=new MailReplyService(ledger,(id,mode,quoteMode)=>new ReplyTarget(id,"reply@example.invalid","RE: message","sender@example.invalid",cc:mode=="all"?"team@example.invalid":"",mode:mode,quoteMode:quoteMode),
       (target,body)=>{submits++;submittedBody=body;},(to,cc,subject)=>new ReplyTarget("",to,subject,"sender@example.invalid",cc:cc,mode:"compose",quoteMode:"none"),(target,body)=>{submits++;submittedBody=body;});
    using(var server=new MailApiServer(IPAddress.Loopback,0,IPAddress.Loopback,MailApiServer.Fingerprint(client),serverCert,null,
       req=>new MailQueryResult{Ok=true,Connected=true,Folder=req.Folder},replyService))
    {
     server.Start();var port=server.Port;var pin=server.ServerPin;
     Assert(Post(port,pin,client,"/v1/reply/prepare","entryId=AA&body=test").Contains("403 Error"),"reply disabled by default");
     server.SetReplyEnabled(true);
     var health=Request(port,pin,client,"GET /health HTTP/1.1\r\nHost: localhost\r\n\r\n");
     Assert(health.Contains("safe_bold")&&health.Contains("replyModes")&&health.Contains("single")&&health.Contains("omit_regular")&&health.Contains("omit_unresolved"),"advertise new reply modes");
     Assert(Rejected(port,pin,other),"wrong client denied even after reply enabled");
     var preview=Post(port,pin,client,"/v1/reply/prepare","entryId=AA&body=test%0Atext");
     Assert(preview.Contains("200 OK")&&preview.Contains("reply@example.invalid")&&preview.Contains("sender@example.invalid")&&preview.Contains("team@example.invalid")&&preview.Contains("\"omittedAttachmentCount\":0")&&preview.Contains("\"omittedUnresolvedImageCount\":0")&&submits==0,"TLS preview no send");
     var id=Regex.Match(preview,"\"draftId\":\"([a-f0-9]{32})\"").Groups[1].Value;
     Assert(id.Length==32,"preview id");
     Assert(Post(port,pin,client,"/v1/reply/send","draftId="+id+"&to=arbitrary").Contains("409 Error")&&submits==0,"cannot override recipient");
     Assert(Post(port,pin,client,"/v1/reply/send","draftId="+id).Contains("200 OK")&&submits==1&&submittedBody=="test\ntext","submit exact reviewed draft");
     Assert(Post(port,pin,client,"/v1/reply/send","draftId="+id).Contains("409 Error")&&submits==1,"replay no duplicate");
     var rich=Post(port,pin,client,"/v1/reply/prepare","entryId=AB&body=%2A%2Ahello%2A%2A&replyMode=all");
     Assert(rich.Contains("200 OK")&&rich.Contains("draftHtml")&&rich.Contains("strong")&&rich.Contains("team@example.invalid")&&submits==1,"rich ReplyAll preview not sent");
     var single=Post(port,pin,client,"/v1/reply/prepare","entryId=AC&body=hello&replyMode=single");
     Assert(single.Contains("200 OK")&&single.Contains("\"replyMode\":\"single\"")&&!single.Contains("team@example.invalid"),"explicit native single reply");
     Assert(health.Contains("\"composeAvailable\":true"),"compose capability");
     var newPreview=Post(port,pin,client,"/v1/compose/prepare","to=one%40example.invalid&cc=two%40example.invalid&subject=Test&body=hello");
     Assert(newPreview.Contains("200 OK")&&newPreview.Contains("one@example.invalid")&&newPreview.Contains("two@example.invalid")&&submits==1,"new mail preview only");
     var newId=Regex.Match(newPreview,"\"draftId\":\"([a-f0-9]{32})\"").Groups[1].Value;
     Assert(Post(port,pin,client,"/v1/compose/send","draftId="+newId).Contains("200 OK")&&submits==2,"new mail submit fake delegate");
     Assert(Post(port,pin,client,"/v1/compose/send","draftId="+newId).Contains("409 Error")&&submits==2,"new mail replay rejected");
     server.SetReplyEnabled(false);
     Assert(Post(port,pin,client,"/v1/compose/prepare","to=one%40example.invalid&subject=Test&body=x").Contains("403 Error"),"new mail disabled");
     Assert(Post(port,pin,client,"/v1/reply/prepare","entryId=AB&body=test").Contains("403 Error"),"disabled reply route");
     Assert(Request(port,pin,client,"GET /v1/mail?folder=inbox HTTP/1.1\r\nHost: localhost\r\n\r\n").Contains("200 OK"),"read-only still working");
    }
   }
  }
  finally{if(Directory.Exists(ledger))Directory.Delete(ledger,true);}
  Console.WriteLine("TLS pairing, rejection, read-only dispatch, reply preview and single-submit checks passed");
 }
}
