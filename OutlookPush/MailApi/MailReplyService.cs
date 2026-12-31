using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookPush.MailApi
{
    internal sealed class ReplyTarget
    {
        public readonly string EntryId, To, Cc, Subject, From, QuoteDigest, Mode, OmissionDigest, MissingImageDigest, QuoteMode, SignatureText;
        public readonly int OmittedAttachmentCount,OmittedUnresolvedImageCount;
        public readonly bool NativeHtml;
        public readonly bool? HasReplySignature;
        public ReplyTarget(string entryId,string to,string subject,string from,string quoteDigest="",string cc="",string mode="all",bool nativeHtml=false,bool? hasReplySignature=null,int omittedAttachmentCount=0,string omissionDigest="",int omittedUnresolvedImageCount=0,string missingImageDigest="",string quoteMode="native",string signatureText=null)
        {EntryId=entryId;To=to;Cc=cc;Subject=subject;From=from;QuoteDigest=quoteDigest;Mode=mode;NativeHtml=nativeHtml;HasReplySignature=hasReplySignature;OmittedAttachmentCount=omittedAttachmentCount;OmissionDigest=omissionDigest;OmittedUnresolvedImageCount=omittedUnresolvedImageCount;MissingImageDigest=missingImageDigest;QuoteMode=quoteMode;SignatureText=signatureText;}
        // Safe field names only: never return mail content or addresses in diagnostics.
        public string Difference(ReplyTarget other)
        {
            if(other==null)return "target_missing";
            var fields=new List<string>();
            if(EntryId!=other.EntryId)fields.Add("entry");
            if(To!=other.To||Cc!=other.Cc)fields.Add("recipients");
            if(Subject!=other.Subject)fields.Add("subject");
            if(From!=other.From)fields.Add("account");
            if(QuoteDigest!=other.QuoteDigest)fields.Add("source_or_quote");
            if(Mode!=other.Mode||QuoteMode!=other.QuoteMode||NativeHtml!=other.NativeHtml)fields.Add("mode");
            if(HasReplySignature!=other.HasReplySignature||SignatureText!=other.SignatureText)fields.Add("signature");
            if(OmittedAttachmentCount!=other.OmittedAttachmentCount)fields.Add("attachment_count");
            if(QuoteMode!="signature_only"&&OmissionDigest!=other.OmissionDigest)fields.Add("attachment_identity");
            if(OmittedUnresolvedImageCount!=other.OmittedUnresolvedImageCount||MissingImageDigest!=other.MissingImageDigest)fields.Add("missing_images");
            return string.Join("_",fields);
        }
        public bool SameAs(ReplyTarget other)
        {return other!=null&&EntryId==other.EntryId&&To==other.To&&Cc==other.Cc&&Subject==other.Subject&&From==other.From&&QuoteDigest==other.QuoteDigest&&Mode==other.Mode&&NativeHtml==other.NativeHtml&&HasReplySignature==other.HasReplySignature&&OmittedAttachmentCount==other.OmittedAttachmentCount&&(QuoteMode=="signature_only"||OmissionDigest==other.OmissionDigest)&&OmittedUnresolvedImageCount==other.OmittedUnresolvedImageCount&&MissingImageDigest==other.MissingImageDigest&&QuoteMode==other.QuoteMode&&SignatureText==other.SignatureText;}
    }
    // Invoked exclusively on the Outlook STA. The paired client must first show
    // the user the returned exact draft and get explicit authorization to send.
    // Native ReplyAll/Reply or composed MailItem; no raw HTML, arbitrary headers, BCC or user-supplied attachments.
    internal sealed class MailReplyService
    {
        private sealed class Draft
        {
            public ReplyTarget Target;
            public string Body;
            public DateTime Expires;
        }
        private readonly Dictionary<string,Draft> _pending=new Dictionary<string,Draft>(StringComparer.Ordinal);
        private readonly string _ledger;
        private readonly Func<string,string,string,ReplyTarget> _lookup;
        private readonly Action<ReplyTarget,string> _send;
        private readonly Func<string,string,string,ReplyTarget> _composeLookup;
        private readonly Action<ReplyTarget,string> _composeSend;
        public bool ComposeAvailable {get{return _composeLookup!=null&&_composeSend!=null;}}
        private volatile bool _enabled;
        public bool Enabled {get{return _enabled;}}
        public MailReplyService(string ledger,Func<string,string,string,ReplyTarget> lookup,Action<ReplyTarget,string> send,Func<string,string,string,ReplyTarget> composeLookup=null,Action<ReplyTarget,string> composeSend=null)
        { _ledger=ledger;_lookup=lookup;_send=send;_composeLookup=composeLookup;_composeSend=composeSend; }
        public void SetEnabled(bool enabled)
        {
            if(Enabled==enabled)return;
            _enabled=enabled;
            _pending.Clear();
        }
        public MailQueryResult Handle(string action,string form)
        {
            if(!Enabled)return MailQueryResult.Fail("reply_disabled");
            Dictionary<string,string> values;
            if(!TryDecode(form,out values))return MailQueryResult.Fail("invalid_reply_request");
            foreach(var key in _pending.Where(pair=>pair.Value.Expires<=DateTime.UtcNow).Select(pair=>pair.Key).ToList())
                _pending.Remove(key);
            if(action=="compose_prepare")
            {
                if(!ComposeAvailable)return MailQueryResult.Fail("compose_unavailable");
                string to,cc,subject,body;
                if(!values.TryGetValue("cc",out cc))cc="";
                if(values.Count!=3+(values.ContainsKey("cc")?1:0)||!values.TryGetValue("to",out to)||
                    !values.TryGetValue("subject",out subject)||!values.TryGetValue("body",out body)||
                    string.IsNullOrWhiteSpace(subject)||subject.Length>500||subject.Any(char.IsControl)||
                    string.IsNullOrWhiteSpace(body)||body.Length>12000||body.Any(c=>char.IsControl(c)&&c!='\r'&&c!='\n'&&c!='\t'))
                    return MailQueryResult.Fail("invalid_compose_request");
                if(_pending.Count>=20)return MailQueryResult.Fail("too_many_pending_replies");
                body=ReplyFormatting.Normalize(body);
                ReplyTarget target;
                try
                {
                    var recipients=ParseComposeRecipients(to,cc);
                    target=_composeLookup(recipients.To,recipients.Cc,subject);
                    if(target==null||target.Mode!="compose"||target.Subject!=subject||string.IsNullOrWhiteSpace(target.From)||
                        !string.Equals(target.To,recipients.To,StringComparison.OrdinalIgnoreCase)||
                        !string.Equals(target.Cc,recipients.Cc,StringComparison.OrdinalIgnoreCase))
                        return MailQueryResult.Fail("compose_recipient_changed");
                }
                catch(ReplyFailure ex){return new MailQueryResult{Ok=false,Error=ex.Code,Diagnostic=ex.Diagnostic};}
                catch(Exception){return MailQueryResult.Fail("compose_unavailable");}
                string token=Guid.NewGuid().ToString("N");
                _pending[token]=new Draft{Target=target,Body=body,Expires=DateTime.UtcNow.AddMinutes(30)};
                var rendered=ReplyFormatting.Render(body);
                return new MailQueryResult{Ok=true,Connected=true,DraftId=token,To=target.To,Cc=target.Cc,Subject=target.Subject,From=target.From,DraftBody=body,
                    ReplyMode="compose",QuoteMode="none",SignatureText=target.SignatureText,DraftFormat=rendered.HasBold?"html":"plain",DraftHtml=rendered.HasBold?rendered.Html:null,
                    DraftPlainText=rendered.VisibleText,HasReplySignature=target.HasReplySignature,SendState="prepared"};
            }
            if(action=="prepare")
            {
                string id,body,mode,quoteMode;
                if(!values.TryGetValue("replyMode",out mode))mode="all";
                if(!values.TryGetValue("quoteMode",out quoteMode))quoteMode="signature_only";
                if((values.Count!=2+(values.ContainsKey("replyMode")?1:0)+(values.ContainsKey("quoteMode")?1:0))||(mode!="all"&&mode!="single")||
                    (quoteMode!="signature_only"&&quoteMode!="native")||!values.TryGetValue("entryId",out id)||!values.TryGetValue("body",out body)||
                    id.Length>1024||!Regex.IsMatch(id,@"\A(?:[A-Fa-f0-9]{2})+\z")||
                    string.IsNullOrWhiteSpace(body)||body.Length>12000||
                    body.Any(c=>char.IsControl(c)&&c!='\r'&&c!='\n'&&c!='\t'))
                    return MailQueryResult.Fail("invalid_reply_request");
                if(_pending.Count>=20)return MailQueryResult.Fail("too_many_pending_replies");
                body=ReplyFormatting.Normalize(body);
                ReplyTarget target;
                try{target=_lookup(id.ToUpperInvariant(),mode,quoteMode);}
                catch(ReplyFailure ex){return new MailQueryResult{Ok=false,Error=ex.Code,Diagnostic=ex.Diagnostic};}
                catch(Exception){return MailQueryResult.Fail("source_or_recipient_unavailable");}
                if(target==null||string.IsNullOrEmpty(target.To)||target.To.Length>32000||target.Cc==null||target.Cc.Length>32000||target.Mode!=mode||target.QuoteMode!=quoteMode||target.Subject==null||target.Subject.Length>500||string.IsNullOrEmpty(target.From)||target.From.Length>320)
                    return MailQueryResult.Fail("source_or_recipient_unavailable");
                string token=Guid.NewGuid().ToString("N");
                _pending[token]=new Draft{Target=target,Body=body,Expires=DateTime.UtcNow.AddMinutes(30)};
                var rendered=ReplyFormatting.Render(body);
                bool html=target.NativeHtml||rendered.HasBold;
                return new MailQueryResult{Ok=true,Connected=true,DraftId=token,To=target.To,Cc=target.Cc,Subject=target.Subject,From=target.From,DraftBody=body,
                    ReplyMode=mode,QuoteMode=target.QuoteMode,SignatureText=target.SignatureText,DraftFormat=html?"html":"plain",DraftHtml=html?rendered.Html:null,DraftPlainText=rendered.VisibleText,
                    HasReplySignature=target.HasReplySignature,OmittedAttachmentCount=target.OmittedAttachmentCount,OmittedUnresolvedImageCount=target.OmittedUnresolvedImageCount,SendState="prepared"};
            }
            if(action!="send"&&action!="compose_send")return MailQueryResult.Fail("invalid_reply_request");
            string draftId;
            Draft draft;
            if(values.Count!=1||!values.TryGetValue("draftId",out draftId)||!Regex.IsMatch(draftId,@"\A[a-f0-9]{32}\z")||
                !_pending.TryGetValue(draftId,out draft))
                return MailQueryResult.Fail("preview_missing_or_expired");
            bool compose=draft.Target.Mode=="compose";
            if(compose!=(action=="compose_send")||(compose&&!ComposeAvailable))
                return MailQueryResult.Fail("preview_mode_mismatch");
            _pending.Remove(draftId);
            ReplyTarget fresh;
            try{fresh=compose?_composeLookup(draft.Target.To,draft.Target.Cc,draft.Target.Subject):_lookup(draft.Target.EntryId,draft.Target.Mode,draft.Target.QuoteMode);}
            catch(ReplyFailure ex){return new MailQueryResult{Ok=false,Error=ex.Code,Diagnostic=ex.Diagnostic};}
            catch(Exception){return MailQueryResult.Fail("source_or_recipient_unavailable");}
            if(!Enabled)return MailQueryResult.Fail("reply_disabled");
            if(!draft.Target.SameAs(fresh))return new MailQueryResult{Ok=false,Error="source_or_recipient_changed",Diagnostic=draft.Target.Difference(fresh)};
            // Keep only opaque hashes and attempt status/date, never plaintext
            // recipients/subjects/IDs/bodies. CreateNew and Flush(true) precede
            // any possible Outlook send, so uncertain attempts are not retried.
            // Treat formatting-only edits as the same visible message. Also
            // recognize a legacy v1.0.7/v1.0.8 raw-body attempt marker.
            string attemptKey=compose?"compose\0"+draft.Target.From.ToLowerInvariant()+"\0"+draft.Target.To.ToLowerInvariant()+"\0"+draft.Target.Cc.ToLowerInvariant()+"\0"+draft.Target.Subject:draft.Target.EntryId;
            string digest=AttemptDigest(attemptKey,ReplyFormatting.Render(draft.Body).VisibleText);
            string legacy=AttemptDigest(attemptKey,draft.Body);
            string record=Path.Combine(_ledger,digest+".attempt");
            try
            {
                Directory.CreateDirectory(_ledger);
                if(legacy!=digest&&File.Exists(Path.Combine(_ledger,legacy+".attempt")))
                    return MailQueryResult.Fail("duplicate_or_previous_attempt");
                using(var file=new FileStream(record,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                {
                    byte[] marker=Encoding.ASCII.GetBytes(DateTime.UtcNow.ToString("o",CultureInfo.InvariantCulture)+" attempted\n");
                    file.Write(marker,0,marker.Length);file.Flush(true);
                }
            }
            catch(IOException){return MailQueryResult.Fail(File.Exists(record)?"duplicate_or_previous_attempt":"audit_unavailable");}
            catch(Exception){return MailQueryResult.Fail("audit_unavailable");}
            try
            {
                if(compose)_composeSend(fresh,draft.Body);else _send(fresh,draft.Body);
            }
            catch(ReplyFailure ex)
            {
                AppendStatus(record,"unknown");
                return new MailQueryResult{Ok=false,Error="send_outcome_unknown",SendState="unknown",Diagnostic=ex.Diagnostic==null?ex.Code:ex.Code+"_"+ex.Diagnostic};
            }
            catch(Exception)
            {
                AppendStatus(record,"unknown");
                return new MailQueryResult{Ok=false,Error="send_outcome_unknown",SendState="unknown"};
            }
            AppendStatus(record,"submitted");
            return new MailQueryResult{Ok=true,Connected=true,SendState="submitted"};
        }
        internal static ReplyRecipientSet ParseComposeRecipients(string to,string cc)
        {
            if(to==null||cc==null||to.Length>32000||cc.Length>32000)throw new ReplyFailure("compose_recipient_invalid");
            var values=new List<ReplyAddress>();
            foreach(var role in new[]{1,2})
            {
                string list=role==1?to:cc;
                if(role==2&&list=="")continue;
                foreach(string raw in list.Split(';'))
                {
                    string address=raw.Trim();
                    if(!Regex.IsMatch(address,@"\A[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+(?:\.[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+)*@[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?)+\z"))
                        throw new ReplyFailure("compose_recipient_invalid");
                    values.Add(new ReplyAddress(role,address));
                }
            }
            return ReplyRecipientSet.Create(values);
        }
        private static string AttemptDigest(string entryId,string body)
        {
            using(var sha=SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(entryId+"\0"+body))).Replace("-","").ToLowerInvariant();
        }
        private static void AppendStatus(string path,string status)
        {
            try{File.AppendAllText(path,DateTime.UtcNow.ToString("o",CultureInfo.InvariantCulture)+" "+status+"\n",Encoding.ASCII);}
            catch{ /* Attempt marker remains, preventing duplicate sends. */ }
        }
        private static bool TryDecode(string form,out Dictionary<string,string> fields)
        {
            fields=new Dictionary<string,string>(StringComparer.Ordinal);
            if(string.IsNullOrEmpty(form)||form.Length>150000)return false;
            var strictUtf8=new UTF8Encoding(false,true);
            foreach(var item in form.Split('&'))
            {
                int equ=item.IndexOf('=');
                if(equ<1)return false;
                string key=item.Substring(0,equ),value=item.Substring(equ+1);
                if(fields.ContainsKey(key)||key!="entryId"&&key!="body"&&key!="draftId"&&key!="replyMode"&&key!="quoteMode"&&key!="to"&&key!="cc"&&key!="subject")return false;
                try
                {
                    using(var buffer=new MemoryStream())
                    {
                        for(int i=0;i<value.Length;i++)
                        {
                            char c=value[i];
                            if(c=='%')
                            {
                                byte b;
                                if(i+2>=value.Length||!byte.TryParse(value.Substring(i+1,2),NumberStyles.HexNumber,CultureInfo.InvariantCulture,out b))return false;
                                buffer.WriteByte(b);i+=2;
                            }
                            else if(c>=32&&c<=126)buffer.WriteByte(c=='+'?(byte)32:(byte)c);
                            else return false;
                        }
                        fields[key]=strictUtf8.GetString(buffer.ToArray());
                    }
                }
                catch(Exception){return false;}
            }
            return true;
        }
    }
}
