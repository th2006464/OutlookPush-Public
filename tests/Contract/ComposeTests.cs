using System;
using System.IO;
using OutlookPush.MailApi;
class ComposeTests
{
 static void Assert(bool x,string m){if(!x)throw new Exception(m);}
 public static void Run()
 {
  string dir=Path.Combine(Path.GetTempPath(),"compose-test-"+Guid.NewGuid().ToString("N"));
  try{
   var htmlBody=ReplyFormatting.Render("Hello **team**\n\nPlease review.");
   Assert(ReplyFormatting.ComposeBodyMatches("Hello\u00a0team\r\n\r\nPlease review.\r\n",htmlBody),"HTML Outlook whitespace normalization");
   Assert(!ReplyFormatting.ComposeBodyMatches("Hello team\r\nPlease approve.",htmlBody),"HTML must reject substantive drift");
   Assert(!ReplyFormatting.ComposeBodyMatches("Hello team\r\nPlease review.\r\nExtra signature",htmlBody),"HTML must reject unreviewed signature");
   var plainBody=ReplyFormatting.Render("Hello  team\nPlease review.");
   Assert(ReplyFormatting.ComposeBodyMatches("Hello  team\r\nPlease review.\r\n",plainBody),"plain text newline normalization");
   Assert(!ReplyFormatting.ComposeBodyMatches("Hello team\r\nPlease review.",plainBody),"plain text retains spacing");
   int sent=0;bool changed=false;
   var s=new MailReplyService(dir,(id,m,q)=>null,(t,b)=>{},(to,cc,subject)=>new ReplyTarget("",to,subject,changed?"other@example.invalid":"from@example.invalid",cc:cc,mode:"compose",quoteMode:"none",hasReplySignature:false,signatureText:""),(t,b)=>{sent++;});
   Assert(!s.Handle("compose_prepare","to=b%40example.invalid&subject=Hi&body=test").Ok,"off");
   s.SetEnabled(true);
   var p=s.Handle("compose_prepare","to=b%40example.invalid%3Ba%40example.invalid&cc=c%40example.invalid&subject=Hi&body=%2A%2Ahello%2A%2A");
   Assert(p.Ok&&p.To=="a@example.invalid; b@example.invalid"&&p.Cc=="c@example.invalid"&&p.DraftHtml=="<strong>hello</strong>"&&sent==0,"preview");
   Assert(!s.Handle("send","draftId="+p.DraftId).Ok&&sent==0,"reply token cannot send compose");
   changed=true;
   Assert(!s.Handle("compose_send","draftId="+p.DraftId).Ok&&sent==0,"account drift");
   changed=false;
   p=s.Handle("compose_prepare","to=b%40example.invalid%3Ba%40example.invalid&cc=c%40example.invalid&subject=Hi&body=%2A%2Ahello%2A%2A");
   Assert(s.Handle("compose_send","draftId="+p.DraftId).Ok&&sent==1,"submit once");
   p=s.Handle("compose_prepare","to=a%40example.invalid%3Bb%40example.invalid&cc=c%40example.invalid&subject=Hi&body=hello");
   Assert(!s.Handle("compose_send","draftId="+p.DraftId).Ok&&sent==1,"same visible text and canonical recipients dedupe");
   foreach(var bad in new[]{"to=Alice%20%3Ca%40example.invalid%3E&subject=S&body=x","to=a%40example.invalid&cc=A%40example.invalid&subject=S&body=x","to=a%40example.invalid&subject=S%0Aevil&body=x","to=a%40example.invalid&subject=S&body=x&bcc=b%40example.invalid","to=abc&subject=S&body=x"})
    Assert(!s.Handle("compose_prepare",bad).Ok,"reject bad compose");
   Console.WriteLine("Compose permission, canonical recipients, exact preview, isolation, drift and dedupe passed");
  }finally{if(Directory.Exists(dir))Directory.Delete(dir,true);}
 }
}
