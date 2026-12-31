using System;
using OutlookPush.MailApi;
using OutlookPush.Services;
class Program
{
 static void Assert(bool c,string m) { if(!c)throw new Exception(m); }
 static void Reject(string method,string target){ MailRequest r; Assert(!MailApiContract.TryParse(method,target,out r),"accepted "+method+" "+target); }
 static void Main(string[] args){
  if(args.Length==2&&args[0]=="--pairing-fixture"){TransportTests.RunPairingFixture(args[1]);return;}
  if(args.Length==4&&args[0]=="--verify-release"){
   var signed=SignedUpdateManifest.Parse(SignedUpdateManifest.ReadManifest(args[1]));
   Assert(signed.IsNewerThan(args[3]),"real signed version is not newer");
   signed.VerifyExecutable(args[2]);
   Console.WriteLine("Production signature, PE/assembly version, size and SHA256 verified for v"+signed.Version);
   return;
  }
  MailRequest req;
  Assert(MailApiContract.TryParse("GET","/health",out req)&&req.IsHealth,"health");
  Assert(MailApiContract.TryParse("GET","/v1/mail?folder=sent&days=90&limit=20&offset=5&body=1&q=OA%20test",out req),"normal read");
  Assert(req.Folder=="sent"&&req.Days==90&&req.Limit==20&&req.Offset==5&&req.Body&&req.Query=="OA test","values");
  Assert(MailApiContract.TryParse("GET","/v1/mail?folder=inbox",out req)&&!req.Body,"default no body");
  Reject("POST","/v1/mail?folder=inbox");Reject("GET","/v1/send");Reject("GET","/v1/mail?folder=deleted");
  Reject("GET","/v1/mail?folder=sent&folder=inbox");Reject("GET","/v1/mail?folder=inbox&limit=1000");
  Reject("GET","/v1/mail?folder=inbox&body=1&limit=21");Reject("GET","/v1/mail?folder=inbox&offset=-1");
  Reject("GET","/v1/mail?folder=inbox&days=0");Reject("GET","/v1/mail?folder=inbox&save=1");
  Reject("GET","/v1/mail?folder=inbox&q=%ZZ");Reject("GET","/v1/mail?folder=inbox&q=%0aX");
  Reject("GET","//evil.test/v1/mail");Reject("GET","/health?x=y");Reject("GET","/v1/mail?folder=sent&body=yes");
  Assert(MailApiContract.TryParse("GET","/v1/mail-stats?folder=inbox&days=3650",out req)&&req.Kind=="stats","fast stats");
  Assert(MailApiContract.TryParse("GET","/v1/mail-index?folder=sent&days=3650&limit=250",out req)&&req.Kind=="index"&&req.Limit==250,"bulk index");
  Reject("GET","/v1/mail-index?folder=inbox&limit=251");Reject("GET","/v1/mail-stats?folder=inbox&body=1");
  Reject("GET","/v1/mail-index?folder=sent&offset=250");Reject("POST","/v1/mail-index?folder=inbox");
  Assert(MailApiContract.TryParse("GET","/v1/mail-body?folder=sent&entryId=ABC123&limit=12000",out req)&&req.Kind=="entry"&&req.EntryId=="ABC123","targeted body");
  Reject("GET","/v1/mail-body?folder=deleted&entryId=ABC123");Reject("GET","/v1/mail-body?folder=inbox&entryId=ABC123&offset=5");
  Reject("GET","/v1/mail-body?folder=inbox&entryId=ABC123&limit=12001");
  LearningReadTests.Run(); ControlCenterTests.Run();
  Assert(MailApiContract.Clip("abcdef",3)=="abc","clip");
  Assert(MailApiContract.Match("OA Request","oa"),"search case-insensitive");
  Console.WriteLine("Mail API contract checks passed"); PairingTests.Run(); TransportTests.Run(); ReplyTests.Run(); ComposeTests.Run(); UpdateTests.Run(); ReplyFormattingTests.Run(); RecipientTests.Run(); AttachmentPolicyTests.Run(); SignedUpdateTests.Run(); MissingImageTests.Run(); PushSettingsTests.Run(); ServerCertificateTests.Run();
 }
}
