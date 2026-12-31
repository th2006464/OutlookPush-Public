using System;
using System.IO;
using OutlookPush.MailApi;
class AttachmentPolicyTests
{
 static void Assert(bool v,string m){if(!v)throw new Exception(m);}
 static NativeAttachmentInfo Item(int index,string name,string cid=null,string mime=null,int type=1,int method=1,bool hidden=false,string location=null)
 {return new NativeAttachmentInfo(index,type,method,12,name,cid,mime,hidden,0,location);}
 static void Reject(string html,NativeAttachmentInfo[] values,string code)
 {
  try{NativeAttachmentPolicy.Plan(html,values);throw new Exception("accepted "+code);}
  catch(ReplyFailure ex){Assert(ex.Code==code,"wrong error "+ex.Code);}
 }
 public static void Run()
 {
  string html="<html><body><img src='cid:img%40test'></body></html>";
  var image=Item(2,"image.png","img@test","image/png");
  var pdf=Item(1,"report.pdf",null,"application/pdf");
  var embedded=Item(3,"old.msg",null,"application/vnd.ms-outlook",type:5,method:5);
  var plan=NativeAttachmentPolicy.Plan(html,new[]{pdf,image,embedded});
  Assert(plan.OmitIndexes.Length==2&&plan.OmitIndexes[0]==3&&plan.OmitIndexes[1]==1,"omit ordinary files and embedded messages in descending order");
  Assert(plan.InlineIndexes.Length==1&&plan.InlineIndexes[0]==2,"retain only actual CID-linked raster even without hidden flag");
  var same=NativeAttachmentPolicy.Plan(html,new[]{pdf,image,embedded});
  Assert(same.OmissionDigest==plan.OmissionDigest,"same omitted multiset stable");
  var changed=NativeAttachmentPolicy.Plan(html,new[]{Item(1,"other.pdf"),image,embedded});
  Assert(changed.OmissionDigest!=plan.OmissionDigest&&changed.OmitIndexes.Length==plan.OmitIndexes.Length,"different omission set with same count changes digest");
  var plain=NativeAttachmentPolicy.Plan("",new[]{pdf,embedded});
  Assert(plain.OmitIndexes.Length==2&&plain.InlineIndexes.Length==0,"plain reply omits regular attachments");
  var notReferenced=NativeAttachmentPolicy.Plan("<html><body>text</body></html>",new[]{image});
  Assert(notReferenced.OmitIndexes.Length==1,"CID metadata alone does not retain attachment");
  Reject(html,new[]{Item(1,"payload.exe","img@test","application/octet-stream")},"reply_attachment_cid_unsupported");
  Reject(html,new[]{Item(1,"image.png","img@test","image/png",type:6,method:6)},"reply_attachment_cid_unsupported");
  Reject(html,new[]{image,Item(3,"duplicate.png","img@test","image/png")},"reply_attachment_cid_duplicate");
  Reject(html,new[]{pdf},"reply_attachment_reference_unresolved");
  Reject("<body><a href='cid:img@test'>file</a></body>",new[]{image},"reply_attachment_cid_unsupported");
  Reject("<body><img src='relative.png'></body>",new[]{Item(1,"image.png",mime:"image/png",location:"relative.png")},"reply_attachment_location_ambiguous");
  Reject("<body><!-- <img src='cid:img@test'> --></body>",new[]{image},"reply_attachment_cid_unsupported");
  var targetA=new ReplyTarget("AA","to@example.invalid","subject","from@example.invalid",omittedAttachmentCount:2,omissionDigest:plan.OmissionDigest);
  var targetB=new ReplyTarget("AA","to@example.invalid","subject","from@example.invalid",omittedAttachmentCount:2,omissionDigest:changed.OmissionDigest);
  Assert(!targetA.SameAs(targetB),"same count but changed omission set requires fresh approval");
  var targetC=new ReplyTarget("AA","to@example.invalid","subject","from@example.invalid",omittedAttachmentCount:1,omissionDigest:plan.OmissionDigest);
  Assert(!targetA.SameAs(targetC),"changed omitted count requires fresh approval");
  var temp=Path.Combine(Path.GetTempPath(),"outlook-native-attachments-"+Guid.NewGuid().ToString("N"));
  try
  {
   int submits=0;
   bool changedOmission=false;
   var service=new MailReplyService(temp,(id,mode,quoteMode)=>new ReplyTarget(id,"to@example.invalid","subject","from@example.invalid",
      mode:mode,quoteMode:quoteMode,omittedAttachmentCount:2,omissionDigest:changedOmission?changed.OmissionDigest:plan.OmissionDigest),
      (target,body)=>{submits++;});
   service.SetEnabled(true);
   var preview=service.Handle("prepare","entryId=AA&body=candidate&replyMode=all&quoteMode=native");
   Assert(preview.Ok&&preview.OmittedAttachmentCount==2&&submits==0,"preview reports omitted count but sends nothing");
   changedOmission=true;
   Assert(!service.Handle("send","draftId="+preview.DraftId).Ok&&submits==0,"changed omission set rejected before submission");
   changedOmission=false;
   preview=service.Handle("prepare","entryId=AA&body=candidate&replyMode=all&quoteMode=native");
   Assert(preview.Ok&&service.Handle("send","draftId="+preview.DraftId).Ok&&submits==1,"reviewed omission set synthetic send");
   Assert(!service.Handle("send","draftId="+preview.DraftId).Ok&&submits==1,"replay after omission rejected");
  }
  finally{if(Directory.Exists(temp))Directory.Delete(temp,true);}
  Console.WriteLine("Native attachment omission, CID linkage, unsupported/duplicate/ambiguous references and preview digest tests passed");
 }
}
