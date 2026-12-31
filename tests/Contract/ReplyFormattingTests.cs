using System;
using OutlookPush.MailApi;
class ReplyFormattingTests
{
 static void Assert(bool v,string m){if(!v)throw new Exception(m);}
 public static void Run()
 {
  var rendered=ReplyFormatting.Render("Hello **重要**\r\n\r\n<script>& \"x\"</script>");
  Assert(rendered.HasBold&&rendered.Html=="Hello <strong>重要</strong><br><br>&lt;script&gt;&amp; &quot;x&quot;&lt;/script&gt;","escaped markup and paragraphs");
  Assert(rendered.VisibleText=="Hello 重要\n\n<script>& \"x\"</script>","exact visible text");
  rendered=ReplyFormatting.Render("**<img src=x onerror=alert(1)> & x**");
  Assert(rendered.Html=="<strong>&lt;img src=x onerror=alert(1)&gt; &amp; x</strong>"&&rendered.HasBold,"escape injection even inside bold");
  foreach(var literal in new[]{"**unclosed","***triple***","****","** foo**","**foo **","**a*b**","**one\ntwo**","\\**escaped**"})
  {
   rendered=ReplyFormatting.Render(literal);
   Assert(!rendered.HasBold&&rendered.VisibleText==literal,"malformed marker was interpreted: "+literal);
  }
  rendered=ReplyFormatting.Render("**one** and **two**\n  indented\ttext");
  Assert(rendered.Html=="<strong>one</strong> and <strong>two</strong><br>&nbsp;&nbsp;indented&nbsp;&nbsp;&nbsp;&nbsp;text","multiple spans and whitespace");
  string original="<html><!-- <body>fake</body> --><head><style>.x{content:'<body>'}</style></head><BODY title='>'><p>old</p></BODY></html>";
  string composed=ReplyFormatting.InsertIntoHtml(original,"<strong>new</strong>");
  Assert(composed==original.Replace("<BODY title='>'>","<BODY title='>'><div><strong>new</strong></div><br>"),"insertion preserves native HTML exactly");
  foreach(var unsafeHtml in new[]{"<html><!-- <body>hidden</body> --></html>","<html><script>var x='<body>';</script></html>","<bodyguard>no</bodyguard>","<body title='broken>"})
  {
   bool rejected=false;try{ReplyFormatting.InsertIntoHtml(unsafeHtml,"new");}catch(InvalidOperationException){rejected=true;}
   Assert(rejected,"no safe body insertion point");
  }
  const string headers="From: someone@example.invalid\r\nSent: today\r\nTo: x@example.invalid\r\nSubject: Test\r\n";
  Assert(ReplyFormatting.HasSupportSignature("IT Support\r\n"+headers+"old")==true,"existing signature before original headers");
  Assert(ReplyFormatting.HasSupportSignature(headers+"IT Support")==false,"quoted signature must not count");
  Assert(ReplyFormatting.HasSupportSignature("IT Support\n发件人：x\n发送时间：y\n收件人：z\n主题：test")==true,"localized Outlook quote");
  Assert(ReplyFormatting.HasSupportSignature("IT Support inside unknown content")==null,"unknown quote layout not treated as known signature");
  Assert(ReplyFormatting.HasSupportSignature("  ")==false,"empty reply no signature");
  const string oldText="Actual user request\r\nPlease process this.\r\n"+headers+"IT Support";
  string signature=ReplyFormatting.SafeSignaturePrefix("IT Support\r\nCompany signature\r\n"+headers+oldText,oldText);
  Assert(signature=="IT Support\nCompany signature","extract native signature only, not older sender text or quoted signature");
  Assert(ReplyFormatting.SafeSignaturePrefix("Actual user request\r\n"+headers+"old",oldText)==null,"ambiguous source content is never carried in signature");
  Assert(ReplyFormatting.SafeSignaturePrefix("unrecognized original body",oldText)==null,"unrecognized native boundary omitted");
  var concise=ReplyFormatting.SignatureOnlyText("New text",signature);
  Assert(concise=="New text\n\nIT Support\nCompany signature"&&!concise.Contains("Actual user request"),"signature-only final content excludes original sender text");
  Assert(ReplyFormatting.CompareVisible("New text\r\n\r\nIT Support\r\nCompany signature")==ReplyFormatting.CompareVisible(concise),"Outlook whitespace normalization");

  Assert(ReplyFormatting.ComposePlainQuoteHtml(ReplyFormatting.Render("new & text").Html,"<quote>\r\nold")=="<html><body><div>new &amp; text</div><br>&lt;quote&gt;<br>old</body></html>","plain quote safely encoded with line breaks");
  byte[] png={137,80,78,71,13,10,26,10,0};
  string img="<html><body><img src='cid:image001.png%40test'></body></html>";
  Assert(NativeInlineImage.Fingerprint(img,true,0,true,"<image001.png@test>","image/png","image001.png",png)!=null,"native hidden inline PNG");
  Assert(NativeInlineImage.Fingerprint(img,false,4,true,"image001.png@test","image/png","image001.png",png)!=null,"native MHTML inline PNG");
  Assert(NativeInlineImage.Fingerprint(img,false,0,true,"image001.png@test","image/png","image001.png",png)!=null,"actual CID-linked raster does not require hidden flag");
  Assert(NativeInlineImage.Fingerprint(img,true,0,false,"image001.png@test","image/png","image001.png",png)==null,"not by-value");
  Assert(NativeInlineImage.Fingerprint(img,true,0,true,"other@test","image/png","image001.png",png)==null,"unreferenced CID");
  Assert(NativeInlineImage.Fingerprint(img,true,0,true,"image001.png@test","image/svg+xml","image001.svg",png)==null,"active SVG rejected");
  Assert(NativeInlineImage.Fingerprint(img,true,0,true,"image001.png@test","image/png","image001.exe",png)==null,"nonimage extension");
  Assert(NativeInlineImage.Fingerprint(img,true,0,true,"image001.png@test","image/png","image001.png",new byte[]{1,2,3})==null,"magic bytes required");
  Assert(NativeInlineImage.Fingerprint("<body><img alt=\"src='cid:image001.png@test'\"></body>",true,0,true,"image001.png@test","image/png","image001.png",png)==null,"fake src inside alt not actual");
  Assert(NativeInlineImage.Fingerprint("<body><!-- <img src='cid:image001.png@test'> --></body>",true,0,true,"image001.png@test","image/png","image001.png",png)==null,"comment not actual img");
  Console.WriteLine("Safe bold, literal malformed markers, HTML escaping/insertion, quote and signature tests passed");
 }
}
