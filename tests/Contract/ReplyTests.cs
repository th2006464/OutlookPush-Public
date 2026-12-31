using System;
using System.IO;
using OutlookPush.MailApi;
class ReplyTests
{
 static void Assert(bool v,string m){if(!v)throw new Exception(m);}
 static void RunIn(string dir)
 {
  int sent=0, lookup=0;
  bool changed=false, changedCc=false, fail=false;
  string submittedBody=null;
  var service=new MailReplyService(dir,(id,mode,quoteMode)=>{lookup++;
      if(id=="FF")throw new ReplyFailure("reply_recipient_unresolved");
      return new ReplyTarget(id,changed?"other@example.invalid":"reply@example.invalid","RE: original","sender@example.invalid",cc:mode=="all"?(changedCc?"different@example.invalid":"team@example.invalid"):"",mode:mode,quoteMode:quoteMode,hasReplySignature:false);},
    (target,body)=>{sent++;submittedBody=body;if(fail)throw new IOException("transport");});
  Assert(!service.Handle("prepare","entryId=AA&body=hello").Ok && lookup==0,"disabled prepare");
  service.SetEnabled(true);
  foreach(var invalid in new[]{"entryId=AA&body=hello&to=x","entryId=AA&body=hello&body=bad","entryId=AA&body=","entryId=AA&body=%00","entryId=AA&body=%FF","entryId=ZZ&body=hello","entryId=AA&body=%ZZ","entryId=AA&body=x&replyMode=bad","entryId=AA&body=x&draftId=bad"})
    Assert(!service.Handle("prepare",invalid).Ok,"invalid form: "+invalid);
  Assert(lookup==0,"invalid request ran lookup");
  Assert(service.Handle("prepare","entryId=FF&body=x").Error=="reply_recipient_unresolved","specific safe diagnostic");
  Assert(!service.Handle("send","draftId=00000000000000000000000000000000").Ok,"unknown ID");
  var draft=service.Handle("prepare","entryId=AA&body=%E4%BD%A0%E5%A5%BD%0Ahello");
  Assert(draft.Ok&&draft.DraftId!=null&&draft.To=="reply@example.invalid"&&draft.Subject=="RE: original"&&draft.From=="sender@example.invalid"&&draft.DraftBody=="你好\nhello"&&draft.ReplyMode=="all"&&draft.Cc=="team@example.invalid"&&draft.DraftFormat=="plain"&&draft.HasReplySignature==false,"preview fields");
  Assert(sent==0,"prepare sent mail");
  Assert(!service.Handle("send","draftId="+draft.DraftId+"&body=modified").Ok,"arbitrary payload not accepted");
  Assert(service.Handle("send","draftId="+draft.DraftId).Ok&&sent==1,"send approved preview once");
  Assert(!service.Handle("send","draftId="+draft.DraftId).Ok&&sent==1,"replay rejected");
  draft=service.Handle("prepare","entryId=AA&body=%E4%BD%A0%E5%A5%BD%0Ahello");
  Assert(draft.Ok&&!service.Handle("send","draftId="+draft.DraftId).Ok&&sent==1,"same source and body deduplication");
  draft=service.Handle("prepare","entryId=AB&body=another");
  changed=true;
  Assert(!service.Handle("send","draftId="+draft.DraftId).Ok&&sent==1,"changed recipient rejected");
  changed=false;
  draft=service.Handle("prepare","entryId=AE&body=another");
  changedCc=true;
  Assert(!service.Handle("send","draftId="+draft.DraftId).Ok&&sent==1,"changed CC rejected");
  changedCc=false;
  var single=service.Handle("prepare","entryId=AE&body=single&replyMode=single");
  Assert(single.Ok&&single.ReplyMode=="single"&&single.Cc=="","explicit single reply");
  var rich=service.Handle("prepare","entryId=AF&body=%2A%2Aimportant%2A%2A%20%3Cscript%3E");
  Assert(rich.Ok&&rich.DraftBody=="**important** <script>"&&rich.DraftFormat=="html"&&rich.DraftPlainText=="important <script>"&&rich.DraftHtml=="<strong>important</strong> &lt;script&gt;","rich exact preview");
  Assert(!service.Handle("send","draftId="+rich.DraftId+"&replyMode=single").Ok&&sent==1,"cannot change approved mode");
  Assert(service.Handle("send","draftId="+rich.DraftId).Ok&&sent==2&&submittedBody==rich.DraftBody&&ReplyFormatting.Render(submittedBody).Html==rich.DraftHtml,"exact approved rendering");
  var equivalent=service.Handle("prepare","entryId=AF&body=important%20%3Cscript%3E");
  Assert(equivalent.Ok&&!service.Handle("send","draftId="+equivalent.DraftId).Ok&&sent==2,"format-only changes do not bypass durable dedupe");
  draft=service.Handle("prepare","entryId=AC&body=new");
  service.SetEnabled(false);service.SetEnabled(true);
  Assert(!service.Handle("send","draftId="+draft.DraftId).Ok&&sent==2,"disabling revokes pending previews");
  draft=service.Handle("prepare","entryId=AD&body=unknown");
  fail=true;
  Assert(!service.Handle("send","draftId="+draft.DraftId).Ok&&sent==3,"ambiguous outcome");
  var restarted=new MailReplyService(dir,(id,mode,quoteMode)=>new ReplyTarget(id,"reply@example.invalid","RE: original","sender@example.invalid",mode:mode,quoteMode:quoteMode),(target,body)=>{sent++;});
  restarted.SetEnabled(true);
  draft=restarted.Handle("prepare","entryId=AD&body=unknown");
  Assert(draft.Ok&&!restarted.Handle("send","draftId="+draft.DraftId).Ok&&sent==3,"ambiguous outcome survives restart");
 }
 public static void Run()
 {
  string dir=Path.Combine(Path.GetTempPath(),"outlook-reply-test-"+Guid.NewGuid().ToString("N"));
  try{RunIn(dir);}
  finally{if(Directory.Exists(dir))Directory.Delete(dir,true);}
  var service=new MailReplyService(Path.GetTempPath(),(id,mode,quoteMode)=>new ReplyTarget(id,"to@example.invalid","RE: test","from@example.invalid",mode:mode,quoteMode:quoteMode),(target,body)=>{throw new Exception("prepare must not send");});
  service.SetEnabled(true);
  var original=service.Handle("prepare","entryId=BA&body=hello");
  Assert(original.Ok&&original.QuoteMode=="signature_only","signature-only is default");
  Assert(service.Handle("prepare","entryId=BA&body=hello&quoteMode=native").QuoteMode=="native","explicit native quote");
  Assert(!service.Handle("prepare","entryId=BA&body=hello&quoteMode=invalid").Ok,"unknown quote mode rejected");
  Assert(!service.Handle("send","draftId="+original.DraftId+"&quoteMode=native").Ok,"quote mode cannot be changed at submit");
  var shortA=new ReplyTarget("AB","to@example.invalid","RE: test","from@example.invalid","stable-source",quoteMode:"signature_only",signatureText:"signature",omittedAttachmentCount:1,omissionDigest:"temporary-CID-a");
  var shortB=new ReplyTarget("AB","to@example.invalid","RE: test","from@example.invalid","stable-source",quoteMode:"signature_only",signatureText:"signature",omittedAttachmentCount:1,omissionDigest:"temporary-CID-b");
  Assert(shortA.SameAs(shortB),"discarded temporary attachment identity must not block a signature-only reply");
  Assert(!shortA.SameAs(new ReplyTarget("AB","other@example.invalid","RE: test","from@example.invalid","stable-source",quoteMode:"signature_only",signatureText:"signature",omittedAttachmentCount:1)),"signature-only still verifies recipients");
  Assert(!shortA.SameAs(new ReplyTarget("AB","to@example.invalid","RE: test","from@example.invalid","changed-source",quoteMode:"signature_only",signatureText:"signature",omittedAttachmentCount:1)),"signature-only still verifies source");
  Assert(!shortA.SameAs(new ReplyTarget("AB","to@example.invalid","RE: test","from@example.invalid","stable-source",quoteMode:"signature_only",signatureText:"changed",omittedAttachmentCount:1)),"signature-only still verifies signature");
  Assert(!shortA.SameAs(new ReplyTarget("AB","to@example.invalid","RE: test","from@example.invalid","stable-source",quoteMode:"signature_only",signatureText:"signature",omittedAttachmentCount:2)),"signature-only still verifies omission count");
  Assert(!new ReplyTarget("AB","to@example.invalid","RE: test","from@example.invalid","stable-source",omissionDigest:"a").SameAs(new ReplyTarget("AB","to@example.invalid","RE: test","from@example.invalid","stable-source",omissionDigest:"b")),"native reply retains attachment identity checks");
  Console.WriteLine("Reply preview, exact recipient, separate authorization and durable deduplication tests passed");
 }
}
