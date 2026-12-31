using System;
using System.Runtime.InteropServices;
using System.Globalization;
using OL=Microsoft.Office.Interop.Outlook;

namespace OutlookPush.MailApi
{
    // New unsaved item only. No Display, Save, original-message signature,
    // arbitrary HTML, headers, BCC or attachments.
    internal static class OutlookMailCompose
    {
        internal static ReplyTarget Inspect(OL.NameSpace session,string to,string cc,string subject)
        {return Execute(session,to,cc,subject,null,null);}
        internal static void Submit(OL.NameSpace session,ReplyTarget expected,string body)
        {Execute(session,expected.To,expected.Cc,expected.Subject,expected,body);}

        private static ReplyTarget Execute(OL.NameSpace session,string to,string cc,string subject,ReplyTarget expected,string body)
        {
            if(session==null)throw new ReplyFailure("outlook_not_connected");
            OL.MAPIFolder inbox=null; OL.Accounts accounts=null; OL.Account account=null; OL.Application app=null;
            OL.MailItem item=null; OL.Recipients recipients=null; object raw=null;
            string stage="compose_account";
            try
            {
                inbox=session.GetDefaultFolder(OL.OlDefaultFolders.olFolderInbox);
                accounts=session.Accounts;
                for(int i=1;i<=accounts.Count;i++)
                {
                    OL.Account candidate=null;OL.Store store=null;
                    try
                    {
                        candidate=accounts[i];store=candidate.DeliveryStore;
                        if(store==null||!string.Equals(store.StoreID,inbox.StoreID,StringComparison.OrdinalIgnoreCase))continue;
                        if(account!=null)throw new ReplyFailure("compose_account_ambiguous");
                        account=candidate;candidate=null;
                    }
                    finally{Release(store);Release(candidate);}
                }
                if(account==null)throw new ReplyFailure("compose_account_unavailable");
                string from=ReplyRecipientSet.CheckedAddress(account.SmtpAddress,"compose_account_smtp_unavailable");
                stage="compose_create";
                app=session.Application;raw=app.CreateItem(OL.OlItemType.olMailItem);item=raw as OL.MailItem;
                if(item==null)throw new ReplyFailure("compose_item_unavailable");
                item.SendUsingAccount=account;item.Subject=subject;
                // Explicitly replace any automatic body, avoiding unreviewed
                // signatures. User may put an approved signature in body.
                item.BodyFormat=OL.OlBodyFormat.olFormatPlain;item.Body="";
                recipients=item.Recipients;
                if(recipients.Count!=0||!string.IsNullOrEmpty(item.BCC))throw new ReplyFailure("compose_unexpected_recipient");
                stage="compose_recipients";
                var requested=MailReplyService.ParseComposeRecipients(to,cc);
                Add(recipients,requested.To,OL.OlMailRecipientType.olTo);
                Add(recipients,requested.Cc,OL.OlMailRecipientType.olCC);
                var actual=OutlookMailReply.ResolveRecipients(item,"all");
                if(!string.Equals(actual.To,requested.To,StringComparison.OrdinalIgnoreCase)||!string.Equals(actual.Cc,requested.Cc,StringComparison.OrdinalIgnoreCase))
                    throw new ReplyFailure("compose_recipient_changed");
                VerifyAccount(item,from);
                VerifyNoAttachments(item);
                var target=new ReplyTarget("",actual.To,item.Subject??"",from,cc:actual.Cc,mode:"compose",quoteMode:"none",hasReplySignature:false,signatureText:"");
                if(target.Subject!=subject)throw new ReplyFailure("compose_subject_changed");
                if(expected!=null)
                {
                    if(!expected.SameAs(target))throw new ReplyFailure("compose_preview_changed");
                    stage="compose_body";
                    var rendered=ReplyFormatting.Render(body);
                    if(rendered.HasBold)
                    {
                        item.BodyFormat=OL.OlBodyFormat.olFormatHTML;
                        item.HTMLBody="<html><body><div>"+rendered.Html+"</div></body></html>";
                    }
                    else item.Body=rendered.VisibleText.Replace("\n","\r\n");
                    // No signature added, no unreviewed data. Recheck actual
                    // normalized plain content even after Outlook conversion.
                    if(!ReplyFormatting.ComposeBodyMatches(item.Body??"",rendered))
                        throw new ReplyFailure("compose_body_changed");
                    stage="compose_final";
                    var final=OutlookMailReply.ResolveRecipients(item,"all");
                    if(final.To!=expected.To||final.Cc!=expected.Cc||item.Subject!=expected.Subject)
                        throw new ReplyFailure("compose_recipient_changed");
                    VerifyAccount(item,expected.From);VerifyNoAttachments(item);
                    stage="compose_submit";
                    item.Send();
                }
                return target;
            }
            catch(ReplyFailure){throw;}
            catch(COMException ex){throw new ReplyFailure(stage+"_com_"+unchecked((uint)ex.ErrorCode).ToString("x8",CultureInfo.InvariantCulture));}
            catch(Exception){throw new ReplyFailure(stage+"_failed");}
            finally{Release(recipients);Release(raw);Release(app);Release(account);Release(accounts);Release(inbox);}
        }
        private static void Add(OL.Recipients recipients,string list,OL.OlMailRecipientType role)
        {
            if(string.IsNullOrEmpty(list))return;
            foreach(string address in list.Split(';'))
            {
                OL.Recipient r=null;
                try{r=recipients.Add(address.Trim());r.Type=(int)role;}
                finally{Release(r);}
            }
        }
        private static void VerifyAccount(OL.MailItem item,string expected)
        {
            OL.Account selected=null;
            try{selected=item.SendUsingAccount;if(selected==null||ReplyRecipientSet.CheckedAddress(selected.SmtpAddress,"compose_account_smtp_unavailable")!=expected)throw new ReplyFailure("compose_account_changed");}
            finally{Release(selected);}
        }
        private static void VerifyNoAttachments(OL.MailItem item)
        {
            OL.Attachments attachments=null;
            try{attachments=item.Attachments;if(attachments.Count!=0)throw new ReplyFailure("compose_attachment_forbidden");}
            finally{Release(attachments);}
        }
        private static void Release(object obj){if(obj!=null&&Marshal.IsComObject(obj))try{Marshal.ReleaseComObject(obj);}catch{}}
    }
}
