using System;
using System.IO;
using OutlookPush.MailApi;
class MissingImageTests
{
 static void Assert(bool v,string m){if(!v)throw new Exception(m);}
 static void Reject(string html,string error)
 {
  try{MissingCidImageNormalizer.Normalize(html,new NativeAttachmentInfo[0]);throw new Exception("accepted "+error);}
  catch(ReplyFailure ex){Assert(ex.Code==error,"wrong error: "+ex.Code);}
 }
 public static void Run()
 {
  const string missing="<html><body><p>Original text</p><img alt='old screenshot' src='cid:missing%40test'><p>Preserve me</p></body></html>";
  var normalized=MissingCidImageNormalizer.Normalize(missing,new NativeAttachmentInfo[0]);
  Assert(normalized.OmittedCount==1&&normalized.Html=="<html><body><p>Original text</p>[原邮件图片无法加载]<p>Preserve me</p></body></html>","only unresolved image removed");
  Assert(NativeAttachmentPolicy.Plan(normalized.Html,new NativeAttachmentInfo[0]).InlineIndexes.Length==0,"normal quote policy accepts resolved result");
  var repeated=MissingCidImageNormalizer.Normalize(missing,new NativeAttachmentInfo[0]);
  Assert(repeated.Html==normalized.Html&&repeated.Digest==normalized.Digest&&repeated.OmittedCount==1,"same native quote deterministic");
  var idempotent=MissingCidImageNormalizer.Normalize(normalized.Html,new NativeAttachmentInfo[0]);
  Assert(idempotent.OmittedCount==0&&idempotent.Html==normalized.Html,"already normalized quote not changed");
  var live=new NativeAttachmentInfo(1,1,1,16,"image.png","live@test","image/png",false,0,null);
  var file=new NativeAttachmentInfo(2,1,1,25,"report.pdf",null,"application/pdf",false,0,null);
  string mixed="<body><IMG width='10' src=cid:live@test><img src=\"cid:missing&#64;test\"><img src='https://example.invalid/existing.png'></body>";
  var mix=MissingCidImageNormalizer.Normalize(mixed,new[]{live,file});
  Assert(mix.OmittedCount==1&&mix.Html.Contains("<IMG width='10' src=cid:live@test>")&&mix.Html.Contains("https://example.invalid/existing.png")&&!mix.Html.Contains("missing"),"retain real inline and unrelated existing links");
  var plan=NativeAttachmentPolicy.Plan(mix.Html,new[]{live,file});
  Assert(plan.InlineIndexes.Length==1&&plan.InlineIndexes[0]==1&&plan.OmitIndexes.Length==1&&plan.OmitIndexes[0]==2,"mixed native and regular plan");
  Assert(MissingCidImageNormalizer.Normalize("<body><img src='cid:live@test'></body>",new[]{live}).OmittedCount==0,"don't replace actual native image");
  var changed=MissingCidImageNormalizer.Normalize(missing.Replace("missing%40test","other%40test"),new NativeAttachmentInfo[0]);
  Assert(changed.Html==normalized.Html&&changed.Digest!=normalized.Digest,"different missing image same normalized visible quote rejected by digest");
  string office="<body><!--[if gte vml 1]><v:shape id='x'><v:imagedata src=\"cid:missing@test\" o:title=\"\"/></v:shape><![endif]--><![if !vml]><img src='cid:missing@test' v:shapes='x'><![endif]><p>old</p></body>";
  var vml=MissingCidImageNormalizer.Normalize(office,new NativeAttachmentInfo[0]);
  Assert(vml.OmittedCount==1&&!vml.Html.Contains("cid:missing")&&vml.Html.Contains("<v:shape id='x'></v:shape>")&&vml.Html.Contains("[原邮件图片无法加载]")&&vml.Html.Contains("<p>old</p>"),"Office VML and fallback same resource counted once");
  string liveVml="<body><!--[if gte vml 1]><v:shape id='x'><v:imagedata src='cid:live@test'/></v:shape><![endif]--></body>";
  Assert(MissingCidImageNormalizer.Normalize(liveVml,new[]{live}).OmittedCount==0&&NativeAttachmentPolicy.Plan(liveVml,new[]{live}).InlineIndexes.Length==1,"actual native VML-only raster remains");
  Assert(MissingCidImageNormalizer.Normalize("<body>&lt;img src='cid:literal@test'&gt; url(cid:literal@test)</body>",new NativeAttachmentInfo[0]).OmittedCount==0,"escaped markup and technical text are not actual references");
  Reject("<body><a href='cid:missing@test'>file</a></body>","reply_attachment_reference_context_unsupported");
  Reject("<body><div style='background:url(cid:missing@test)'>x</div></body>","reply_attachment_reference_context_unsupported");
  Reject("<body><img src='cid:missing@test' srcset='https://example.invalid/x.png 2x'></body>","reply_attachment_reference_context_unsupported");
  Reject("<body><img src='cid:missing@test' src='https://example.invalid/x.png'></body>","reply_attachment_reference_context_unsupported");
  Reject("<body><img alt='src=cid:missing@test'></body>","reply_attachment_reference_context_unsupported");
  Reject("<body><!-- <img src='cid:missing@test'> --></body>","reply_attachment_reference_context_unsupported");
  Reject("<body><img src='cid:missing@test","reply_attachment_reference_context_unsupported");
  Reject("<body><v:imagedata src='cid:missing@test'></v:imagedata></body>","reply_attachment_reference_context_unsupported");
  var a=new ReplyTarget("AA","to@example.invalid","s","from@example.invalid",omittedUnresolvedImageCount:1,missingImageDigest:normalized.Digest);
  var b=new ReplyTarget("AA","to@example.invalid","s","from@example.invalid",omittedUnresolvedImageCount:1,missingImageDigest:changed.Digest);
  Assert(!a.SameAs(b),"missing-image identity mismatch requires new review");
  string temp=Path.Combine(Path.GetTempPath(),"outlook-missing-image-test-"+Guid.NewGuid().ToString("N"));
  try
  {
   bool change=false;int sends=0;
   var service=new MailReplyService(temp,(id,mode,quoteMode)=>new ReplyTarget(id,"to@example.invalid","s","from@example.invalid",mode:mode,quoteMode:quoteMode,
    omittedUnresolvedImageCount:1,missingImageDigest:change?changed.Digest:normalized.Digest),(target,body)=>sends++);
   service.SetEnabled(true);var preview=service.Handle("prepare","entryId=AA&body=test");
   Assert(preview.Ok&&preview.OmittedUnresolvedImageCount==1&&sends==0,"preview explicit missing resource count");
   change=true;
   Assert(!service.Handle("send","draftId="+preview.DraftId).Ok&&sends==0,"changed missing resource aborts submission");
  }
  finally{if(Directory.Exists(temp))Directory.Delete(temp,true);}
  Console.WriteLine("Unresolved raster CID normalization, mixed inline/ordinary/VML, unsupported context, idempotency and preview mismatch passed");
 }
}
