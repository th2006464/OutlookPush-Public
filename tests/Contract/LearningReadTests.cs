using System;
using OutlookPush.MailApi;
class LearningReadTests
{
 static void Check(bool x,string msg){if(!x)throw new Exception(msg);}
 public static void Run(){
  var body="最新处理结果\r\n"+new string('甲',11990)+"😀\r\n-----Original Message-----\r\nquoted";
  var first=LearningRead.Chunk(body,0,12000,null);
  Check(first.Ok&&first.BodyLength==body.Length&&first.NextBodyOffset.HasValue&&first.BodyChunk.Length<=12000,"first chunk");
  var second=LearningRead.Chunk(body,first.NextBodyOffset.Value,12000,first.BodyHash);
  Check(second.Ok&&first.BodyChunk+second.BodyChunk==body&&!second.NextBodyOffset.HasValue,"lossless complete Unicode body");
  Check(!LearningRead.Chunk(body+"changed",first.NextBodyOffset.Value,12000,first.BodyHash).Ok,"changed body rejected");
  Check(!LearningRead.Chunk("a😀b",2,3,LearningRead.Hash("a😀b")).Ok,"surrogate offset rejected");
  Check(LearningRead.Chunk("a😀b",0,2,null).BodyChunk=="a","surrogate preserved");
  Check(first.QuoteStart.HasValue&&body.Substring(first.QuoteStart.Value).StartsWith("-----Original Message-----"),"quoted history hint");
  Check(!LearningRead.Chunk("From: one line only",0,100,null).QuoteStart.HasValue,"no false single-line quote");
  Check(LearningRead.IsMail("IPM.Note")&&LearningRead.IsMail("IPM.Note.Custom")&&!LearningRead.IsMail("IPM.Schedule.Meeting.Request")&&!LearningRead.IsMail("IPM.Notebook"),"message class scope");
  var native=new object[3,2]{{"A","B"},{"IPM.Note","IPM.Note"},{DateTime.UtcNow,DateTime.UtcNow}};
  Check(LearningRead.TryTableShape(native,3,out var columnFirst)&&columnFirst&&((string)LearningRead.Cell(native,columnFirst,1,0))=="B","documented table shape");
  var transpose=new object[2,3]{{"A","IPM.Note",DateTime.UtcNow},{"B","IPM.Note",DateTime.UtcNow}};
  Check(LearningRead.TryTableShape(transpose,3,out columnFirst)&&!columnFirst&&((string)LearningRead.Cell(transpose,columnFirst,1,0))=="B","transposed table shape");
  Check(!LearningRead.TryTableShape(new object[2,2],3,out columnFirst),"invalid table shape");
  Console.WriteLine("AI targeted body completeness, stable hash, UTF-16 offsets and mail class scope passed");
 }
}
