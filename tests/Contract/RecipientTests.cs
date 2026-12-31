using System;
using OutlookPush.MailApi;
class RecipientTests
{
 static void Assert(bool v,string m){if(!v)throw new Exception(m);}
 static void Reject(ReplyAddress[] values,string code)
 {
  try{ReplyRecipientSet.Create(values);throw new Exception("accepted "+code);}
  catch(ReplyFailure ex){Assert(ex.Code==code,"wrong error code");}
 }
 public static void Run()
 {
  var values=new[]{new ReplyAddress(1,"z@example.invalid"),new ReplyAddress(2,"team@example.invalid"),new ReplyAddress(1,"a@example.invalid"),new ReplyAddress(2,"other@example.invalid")};
  var set=ReplyRecipientSet.Create(values);
  Assert(set.To=="a@example.invalid; z@example.invalid"&&set.Cc=="other@example.invalid; team@example.invalid","canonical To and CC roles");
  Reject(new[]{new ReplyAddress(1,"a@example.invalid"),new ReplyAddress(2,"A@example.invalid")},"reply_recipient_duplicate");
  Reject(new[]{new ReplyAddress(1,"a@example.invalid"),new ReplyAddress(3,"hidden@example.invalid")},"reply_recipient_bcc_forbidden");
  Reject(new[]{new ReplyAddress(2,"team@example.invalid")},"reply_recipient_to_missing");
  Reject(new[]{new ReplyAddress(1,"/o=legacy/ou=exchange")},"reply_recipient_smtp_unavailable");
  Reject(new[]{new ReplyAddress(1,"Name <a@example.invalid>")},"reply_recipient_smtp_unavailable");
  Console.WriteLine("Reply-all canonical SMTP recipient roles, duplicates, BCC and unresolved address tests passed");
 }
}
