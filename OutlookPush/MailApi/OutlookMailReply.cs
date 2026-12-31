using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using OL=Microsoft.Office.Interop.Outlook;

namespace OutlookPush.MailApi
{
    // Runs only in the Outlook STA. ReplyAll/Reply use Outlook's own Reply-To
    // and original-recipient logic. Preparation saves or sends nothing.
    internal static class OutlookMailReply
    {
        internal static ReplyTarget Inspect(OL.NameSpace session,string entryId,string mode,string quoteMode)
        {
            return Execute(session,entryId,mode,quoteMode,null,null);
        }
        internal static void Submit(OL.NameSpace session,ReplyTarget expected,string body)
        {
            Execute(session,expected.EntryId,expected.Mode,expected.QuoteMode,expected,body);
        }
        private static ReplyTarget Execute(OL.NameSpace session,string entryId,string mode,string quoteMode,ReplyTarget expected,string body)
        {
            if(session==null)throw new ReplyFailure("outlook_not_connected");
            OL.MAPIFolder inbox=null,parent=null;
            OL.MailItem source=null,reply=null;
            object raw=null;
            OL.Accounts accounts=null;
            OL.Account account=null;
            string stage="reply_source_inbox";
            try
            {
                inbox=session.GetDefaultFolder(OL.OlDefaultFolders.olFolderInbox);
                stage="reply_source_lookup";
                raw=session.GetItemFromID(entryId,inbox.StoreID);
                source=raw as OL.MailItem;
                if(source==null)throw new ReplyFailure("reply_source_missing");
                stage="reply_source_folder";
                parent=source.Parent as OL.MAPIFolder;
                if(parent==null||!string.Equals(parent.EntryID,inbox.EntryID,StringComparison.OrdinalIgnoreCase)||
                    !string.Equals(parent.StoreID,inbox.StoreID,StringComparison.OrdinalIgnoreCase)||
                    !string.Equals(source.EntryID,entryId,StringComparison.OrdinalIgnoreCase))
                    throw new ReplyFailure("reply_source_not_inbox");

                stage="reply_native_create";
                if(mode=="all")reply=source.ReplyAll();
                else if(mode=="single")reply=source.Reply();
                else throw new ReplyFailure("reply_mode_invalid");
                if(reply==null)throw new ReplyFailure("reply_native_unavailable");

                stage="reply_account";
                account=reply.SendUsingAccount;
                if(account==null)
                {
                    // The implicit default is safe only if the default Inbox
                    // delivery store identifies exactly one account.
                    accounts=session.Accounts;
                    for(int i=1;i<=accounts.Count;i++)
                    {
                        OL.Account candidate=null;
                        OL.Store store=null;
                        try
                        {
                            candidate=accounts[i];store=candidate.DeliveryStore;
                            if(store==null||!string.Equals(store.StoreID,inbox.StoreID,StringComparison.OrdinalIgnoreCase))continue;
                            if(account!=null)throw new ReplyFailure("reply_account_ambiguous");
                            account=candidate;candidate=null;
                        }
                        finally{Release(store);Release(candidate);}
                    }
                }
                if(account==null)throw new ReplyFailure("reply_account_unavailable");
                string from=ReplyRecipientSet.CheckedAddress(account.SmtpAddress,"reply_account_smtp_unavailable");
                reply.SendUsingAccount=account;

                stage="reply_recipients";
                ReplyRecipientSet set=ResolveRecipients(reply,mode);
                if(quoteMode=="signature_only")
                {
                    stage="reply_signature_only";
                    return SignatureOnly(source,reply,mode,set,from,expected,body);
                }
                if(quoteMode!="native")throw new ReplyFailure("reply_quote_mode_invalid");
                stage="reply_body";
                bool nativeHtml=reply.BodyFormat==OL.OlBodyFormat.olFormatHTML;
                string originalHtml=nativeHtml?(reply.HTMLBody??""):"";
                bool? originalSignature=ReplyFormatting.HasSupportSignature(reply.Body??"");
                if(nativeHtml&&!ReplyFormatting.HasHtmlBody(originalHtml))throw new ReplyFailure("reply_html_body_invalid");
                stage="reply_native_attachments";
                // Only mutate the ephemeral, unsaved Reply/ReplyAll object, never
                // the source. Classify then omit non-CID native files, and read
                // the actual resulting quote rather than trusting the old HTML.
                var policy=ApplyNativeAttachmentPolicy(reply,originalHtml,true,true);
                nativeHtml=reply.BodyFormat==OL.OlBodyFormat.olFormatHTML;
                string quoted=reply.Body??"";
                string quotedHtml=nativeHtml?(reply.HTMLBody??""):"";
                if(nativeHtml&&!ReplyFormatting.HasHtmlBody(quotedHtml))throw new ReplyFailure("reply_html_body_invalid");
                var remaining=ApplyNativeAttachmentPolicy(reply,quotedHtml,false,true);
                if(remaining.InlineDigest!=policy.InlineDigest)
                    throw new ReplyFailure("reply_native_attachments_changed");
                var afterPolicySet=ResolveRecipients(reply,mode);
                if(afterPolicySet.To!=set.To||afterPolicySet.Cc!=set.Cc)
                    throw new ReplyFailure("reply_recipients_or_subject_changed");
                bool? signature=ReplyFormatting.HasSupportSignature(quoted);
                if(signature!=originalSignature)throw new ReplyFailure("reply_signature_changed_after_attachment_omission");
                // Canonical normalization is only in memory at preview. Do
                // not assign HTMLBody to an Outlook item until actual submit.
                quotedHtml=remaining.NormalizedHtml;
                string inlineDigest=remaining.InlineDigest;
                string quoteDigest;
                using(var sha=SHA256.Create())
                    quoteDigest=Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes((nativeHtml?"html":"plain")+"\0"+quoted+"\0"+quotedHtml+"\0"+inlineDigest+"\0"+policy.OmissionDigest+"\0"+remaining.MissingDigest)));
                var result=new ReplyTarget(source.EntryID.ToUpperInvariant(),afterPolicySet.To,reply.Subject??"",from,quoteDigest,
                    cc:afterPolicySet.Cc,mode:mode,nativeHtml:nativeHtml,hasReplySignature:signature,
                    omittedAttachmentCount:policy.OmittedCount,omissionDigest:policy.OmissionDigest,
                    omittedUnresolvedImageCount:remaining.MissingCount,missingImageDigest:remaining.MissingDigest);
                if(expected!=null)
                {
                    if(!expected.SameAs(result))throw new ReplyFailure("reply_preview_changed");
                    stage="reply_format";
                    var rendered=ReplyFormatting.Render(body);
                    // HTML replies keep Outlook's native HTML quote/signature,
                    // with only our escaped new text and explicit bold inserted.
                    // Plain replies stay plain unless approved bold needs HTML.
                    if(nativeHtml)reply.HTMLBody=ReplyFormatting.InsertIntoHtml(quotedHtml,rendered.Html);
                    else if(rendered.HasBold)
                    {
                        reply.BodyFormat=OL.OlBodyFormat.olFormatHTML;
                        reply.HTMLBody=ReplyFormatting.ComposePlainQuoteHtml(rendered.Html,quoted);
                    }
                    else
                    {
                        reply.BodyFormat=OL.OlBodyFormat.olFormatPlain;
                        reply.Body=rendered.VisibleText.Replace("\n","\r\n")+"\r\n\r\n"+quoted;
                    }

                    stage="reply_recipients_final";
                    var finalRecipients=ResolveRecipients(reply,mode);
                    if(finalRecipients.To!=expected.To||finalRecipients.Cc!=expected.Cc||(reply.Subject??"")!=expected.Subject)
                        throw new ReplyFailure("reply_recipients_or_subject_changed");
                    stage="reply_attachments_final";
                    string finalHtml=(nativeHtml||rendered.HasBold)?reply.HTMLBody:"";
                    // No further normalization or implicit omission at send:
                    // Outlook's final object must contain no unresolved CID.
                    if(ApplyNativeAttachmentPolicy(reply,finalHtml,false,false).InlineDigest!=inlineDigest)
                        throw new ReplyFailure("reply_native_attachments_changed");
                    if(signature==true&&ReplyFormatting.HasSupportSignature(reply.Body??"")!=true)
                        throw new ReplyFailure("reply_signature_changed_before_submission");
                    stage="reply_account_final";
                    OL.Account selected=null;
                    try
                    {
                        selected=reply.SendUsingAccount;
                        if(selected==null||ReplyRecipientSet.CheckedAddress(selected.SmtpAddress,"reply_account_smtp_unavailable")!=expected.From)
                            throw new ReplyFailure("reply_account_changed");
                        stage="reply_submit";
                        reply.Send();
                    }
                    finally{Release(selected);}
                }
                return result;
            }
            catch(ReplyFailure){throw;}
            catch(COMException ex){throw new ReplyFailure(stage+"_com_"+unchecked((uint)ex.ErrorCode).ToString("x8",CultureInfo.InvariantCulture));}
            catch(Exception){throw new ReplyFailure(stage+"_failed");}
            finally
            {
                // Release unsaved objects; never Save/Display/Close the source.
                Release(account);Release(accounts);
                Release(reply);Release(parent);Release(raw);Release(inbox);
            }
        }

        // Construct a native threaded reply without the untrusted quoted HTML.
        // The user's signature is a plain-text prefix only; unclear boundaries
        // omit it rather than quoting original sender content.
        private static ReplyTarget SignatureOnly(OL.MailItem source,OL.MailItem reply,string mode,ReplyRecipientSet set,
            string from,ReplyTarget expected,string body)
        {
            string original=reply.Body??"";
            string sourceText=source.Body??"";
            string signature=ReplyFormatting.SafeSignaturePrefix(original,sourceText);
            string signatureText=signature??"";
            bool? hasSignature=signature==null?(bool?)null:!string.IsNullOrWhiteSpace(signature);
            OL.Attachments attachments=null;
            int omittedCount;
            string omissionDigest;
            try
            {
                attachments=reply.Attachments;
                omittedCount=attachments.Count;
                if(omittedCount>NativeAttachmentPolicy.MaximumCount)throw new ReplyFailure("reply_attachment_count_invalid");
                var snapshots=new List<string>();
                for(int i=1;i<=omittedCount;i++)
                {
                    OL.Attachment a=null;
                    try{a=attachments[i];snapshots.Add(SnapshotAttachment(a,i).OmissionFingerprint());}
                    finally{Release(a);}
                }
                omissionDigest=NativeAttachmentPolicy.Hash(string.Join(";",snapshots));
                // Preview only inspects metadata. No mutation is required until submit.
                var target=new ReplyTarget(source.EntryID.ToUpperInvariant(),set.To,reply.Subject??"",from,
                    NativeAttachmentPolicy.Hash("signature_only\0"+sourceText+"\0"+signatureText+"\0"+omissionDigest),
                    cc:set.Cc,mode:mode,nativeHtml:false,hasReplySignature:hasSignature,omittedAttachmentCount:omittedCount,
                    omissionDigest:omissionDigest,quoteMode:"signature_only",signatureText:signature);
                if(expected==null)return target;
                if(!expected.SameAs(target))throw new ReplyFailure("reply_preview_changed");
                for(int i=omittedCount;i>=1;i--)attachments.Remove(i);
                if(attachments.Count!=0)throw new ReplyFailure("reply_attachment_removal_unverified");
                var rendered=ReplyFormatting.Render(body);
                string expectedText=ReplyFormatting.SignatureOnlyText(rendered.VisibleText,signatureText);
                if(rendered.HasBold)
                {
                    reply.BodyFormat=OL.OlBodyFormat.olFormatHTML;
                    reply.HTMLBody=ReplyFormatting.ComposePlainQuoteHtml(rendered.Html,signatureText);
                }
                else
                {
                    reply.BodyFormat=OL.OlBodyFormat.olFormatPlain;
                    reply.Body=expectedText.Replace("\n","\r\n");
                }
                // Outlook can normalize whitespace, but no old quote or extra
                // attachment may be inserted, even by the native object model.
                if(ReplyFormatting.CompareVisible(reply.Body??"")!=ReplyFormatting.CompareVisible(expectedText))
                    throw new ReplyFailure("reply_signature_only_body_changed");
                var final=ResolveRecipients(reply,mode);
                if(final.To!=expected.To||final.Cc!=expected.Cc||(reply.Subject??"")!=expected.Subject)
                    throw new ReplyFailure("reply_recipients_or_subject_changed");
                if(ApplyNativeAttachmentPolicy(reply,rendered.HasBold?reply.HTMLBody:"",false,false).InlineDigest!="")
                    throw new ReplyFailure("reply_native_attachments_changed");
                OL.Account selected=null;
                try
                {
                    selected=reply.SendUsingAccount;
                    if(selected==null||ReplyRecipientSet.CheckedAddress(selected.SmtpAddress,"reply_account_smtp_unavailable")!=expected.From)
                        throw new ReplyFailure("reply_account_changed");
                    reply.Send();
                }
                finally{Release(selected);}
                return target;
            }
            finally{Release(attachments);}
        }

        private static ReplyRecipientSet ResolveRecipients(OL.MailItem reply,string mode)
        {
            OL.Recipients recipients=null;
            try
            {
                recipients=reply.Recipients;
                int count=recipients.Count;
                if(count<1||count>100||(mode=="single"&&count!=1))throw new ReplyFailure("reply_recipient_count_invalid");
                if(!string.IsNullOrWhiteSpace(reply.BCC))
                    throw new ReplyFailure("reply_recipient_bcc_forbidden");
                if(!recipients.ResolveAll())throw new ReplyFailure("reply_recipient_unresolved");
                var values=new List<ReplyAddress>();
                for(int i=1;i<=recipients.Count;i++)
                {
                    OL.Recipient recipient=null;
                    try
                    {
                        recipient=recipients[i];
                        if(recipient==null||!recipient.Resolved)throw new ReplyFailure("reply_recipient_unresolved");
                        int role=recipient.Type;
                        if(role==(int)OL.OlMailRecipientType.olBCC)throw new ReplyFailure("reply_recipient_bcc_forbidden");
                        if(role!=(int)OL.OlMailRecipientType.olTo&&role!=(int)OL.OlMailRecipientType.olCC)
                            throw new ReplyFailure("reply_recipient_role_invalid");
                        values.Add(new ReplyAddress(role,SmtpAddress(recipient)));
                    }
                    finally{Release(recipient);}
                }
                if(values.Count!=count)throw new ReplyFailure("reply_recipient_count_changed");
                var set=ReplyRecipientSet.Create(values);
                if(mode=="single"&&!string.IsNullOrEmpty(set.Cc))throw new ReplyFailure("reply_recipient_count_invalid");
                return set;
            }
            finally{Release(recipients);}
        }

        private const string Mapi="http://schemas.microsoft.com/mapi/proptag/";
        private static object TryProperty(OL.PropertyAccessor accessor,string tag)
        {
            if(accessor==null)return null;
            try{return accessor.GetProperty(Mapi+tag);}
            catch(COMException){return null;}
        }
        private static string TryStringProperty(OL.PropertyAccessor accessor,string unicode,string ansi)
        {return (TryProperty(accessor,unicode) as string)??(TryProperty(accessor,ansi) as string);}
        private static string TryAddress(string candidate)
        {
            try{return ReplyRecipientSet.CheckedAddress(candidate,"reply_recipient_smtp_unavailable");}
            catch(ReplyFailure){return null;}
        }
        private static string SmtpAddress(OL.Recipient recipient)
        {
            OL.AddressEntry entry=null;
            OL.ExchangeUser user=null;
            OL.ExchangeDistributionList group=null;
            OL.PropertyAccessor recipientProperties=null,entryProperties=null;
            try
            {
                // These are Outlook's documented recipient properties, not a
                // separate address book or guessed address. Try both Unicode
                // and ANSI SMTP variants, then native Exchange user/list.
                try
                {
                    recipientProperties=recipient.PropertyAccessor;
                    string actual=TryAddress(TryStringProperty(recipientProperties,"0x39FE001F","0x39FE001E"));
                    if(actual!=null)return actual;
                }
                catch(COMException){}
                entry=recipient.AddressEntry;
                if(entry!=null)
                {
                    try
                    {
                        entryProperties=entry.PropertyAccessor;
                        string actual=TryAddress(TryStringProperty(entryProperties,"0x39FE001F","0x39FE001E"));
                        if(actual!=null)return actual;
                    }
                    catch(COMException){}
                    if(string.Equals(entry.Type,"EX",StringComparison.OrdinalIgnoreCase))
                    {
                        try
                        {
                            user=entry.GetExchangeUser();
                            string actual=user==null?null:TryAddress(user.PrimarySmtpAddress);
                            if(actual!=null)return actual;
                        }
                        catch(COMException){}
                        try
                        {
                            group=entry.GetExchangeDistributionList();
                            string actual=group==null?null:TryAddress(group.PrimarySmtpAddress);
                            if(actual!=null)return actual;
                        }
                        catch(COMException){}
                    }
                    string direct=TryAddress(entry.Address);
                    if(direct!=null)return direct;
                }
                string fallback=TryAddress(recipient.Address);
                if(fallback!=null)return fallback;
                throw new ReplyFailure("reply_recipient_smtp_unavailable");
            }
            finally{Release(entryProperties);Release(recipientProperties);Release(group);Release(user);Release(entry);}
        }
        private sealed class AttachmentPolicyResult
        {
            public string InlineDigest,OmissionDigest,NormalizedHtml,MissingDigest;
            public int OmittedCount,MissingCount;
        }
        private static int OptionalInt(object raw,int fallback)
        {
            if(raw is int)return (int)raw;
            if(raw is short)return (short)raw;
            return fallback;
        }
        private static NativeAttachmentInfo SnapshotAttachment(OL.Attachment attachment,int index)
        {
            OL.PropertyAccessor props=null;
            try
            {
                try{props=attachment.PropertyAccessor;}catch(COMException){}
                var hiddenRaw=TryProperty(props,"0x7FFE000B");
                string name;
                try{name=attachment.FileName;}catch(COMException){name="";}
                return new NativeAttachmentInfo(index,(int)attachment.Type,OptionalInt(TryProperty(props,"0x37050003"),-1),
                    attachment.Size,name,TryStringProperty(props,"0x3712001F","0x3712001E"),
                    TryStringProperty(props,"0x370E001F","0x370E001E"),
                    hiddenRaw is bool&&(bool)hiddenRaw,OptionalInt(TryProperty(props,"0x37140003"),0),
                    TryStringProperty(props,"0x3713001F","0x3713001E"));
            }
            finally{Release(props);}
        }
        private static AttachmentPolicyResult ApplyNativeAttachmentPolicy(OL.MailItem reply,string quotedHtml,bool permitOmission,bool permitMissingNormalization)
        {
            OL.Attachments attachments=null;
            try
            {
                attachments=reply.Attachments;
                int count=attachments.Count;
                if(count>NativeAttachmentPolicy.MaximumCount)throw new ReplyFailure("reply_attachment_count_invalid");
                var snapshots=new List<NativeAttachmentInfo>();
                for(int i=1;i<=count;i++)
                {
                    OL.Attachment attachment=null;
                    try{attachment=attachments[i];snapshots.Add(SnapshotAttachment(attachment,i));}
                    finally{Release(attachment);}
                }
                var normalized=permitMissingNormalization?MissingCidImageNormalizer.Normalize(quotedHtml,snapshots):
                    new MissingImageNormalization(quotedHtml??"",0,NativeAttachmentPolicy.Hash(""));
                quotedHtml=normalized.Html;
                var plan=NativeAttachmentPolicy.Plan(quotedHtml,snapshots);
                if(!permitOmission&&plan.OmitIndexes.Length!=0)
                    throw new ReplyFailure("reply_attachment_unexpected_after_omission");
                var fingerprints=new List<string>();
                long total=0;
                // Read content ONLY for already identified CID-linked raster
                // images, not omitted documents or embedded Outlook items.
                foreach(int i in plan.InlineIndexes)
                {
                    var info=snapshots[i-1];
                    OL.Attachment attachment=null;
                    OL.PropertyAccessor props=null;
                    byte[] data=null;
                    try
                    {
                        if(info.Size>NativeInlineImage.MaxImageBytes)
                            throw new ReplyFailure("reply_inline_image_too_large",info.Diagnostic(true));
                        attachment=attachments[i];props=attachment.PropertyAccessor;
                        data=TryProperty(props,"0x37010102") as byte[];
                        if(data==null)throw new ReplyFailure("reply_inline_image_content_unavailable",info.Diagnostic(true));
                        total+=data.Length;
                        if(total>NativeInlineImage.MaxTotalBytes)
                            throw new ReplyFailure("reply_inline_image_too_large",info.Diagnostic(true));
                        string fingerprint=NativeInlineImage.Fingerprint(quotedHtml,info.Hidden,info.Flags,
                            info.ByValue,info.ContentId,info.Mime,info.FileName,data);
                        if(fingerprint==null)
                            throw new ReplyFailure("reply_inline_image_unverified",info.Diagnostic(true));
                        fingerprints.Add(fingerprint);
                    }
                    finally
                    {
                        if(data!=null)Array.Clear(data,0,data.Length);
                        Release(props);Release(attachment);
                    }
                }
                // Only native non-linked attachments on this UNSAVED reply.
                // Descending indices preserve the identity of later removals.
                foreach(int index in plan.OmitIndexes)attachments.Remove(index);
                if(attachments.Count!=count-plan.OmitIndexes.Length)
                    throw new ReplyFailure("reply_attachment_removal_unverified");
                fingerprints.Sort(StringComparer.Ordinal);
                return new AttachmentPolicyResult
                {
                    InlineDigest=string.Join(";",fingerprints),OmissionDigest=plan.OmissionDigest,
                    OmittedCount=plan.OmitIndexes.Length,NormalizedHtml=quotedHtml,MissingCount=normalized.OmittedCount,MissingDigest=normalized.Digest
                };
            }
            finally{Release(attachments);}
        }
        private static void Release(object obj)
        {if(obj!=null&&Marshal.IsComObject(obj)){try{Marshal.ReleaseComObject(obj);}catch{}}}
    }
}
