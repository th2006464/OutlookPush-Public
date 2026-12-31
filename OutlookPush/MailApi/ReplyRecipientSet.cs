using System;
using System.Collections.Generic;
using System.Net.Mail;

namespace OutlookPush.MailApi
{
    // Safe, finite error identifiers only. Do not include Outlook exception
    // messages, addresses, original text or other mailbox details.
    internal sealed class ReplyFailure : Exception
    {
        public readonly string Code,Diagnostic;
        public ReplyFailure(string code,string diagnostic=null):base(code){Code=code;Diagnostic=diagnostic;}
    }
    internal sealed class ReplyAddress
    {
        public readonly int Role;
        public readonly string Address;
        public ReplyAddress(int role,string address){Role=role;Address=address;}
    }
    internal sealed class ReplyRecipientSet
    {
        public readonly string To,Cc;
        private ReplyRecipientSet(string to,string cc){To=to;Cc=cc;}
        public static ReplyRecipientSet Create(IEnumerable<ReplyAddress> recipients)
        {
            var to=new List<string>();var cc=new List<string>();
            var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(var recipient in recipients)
            {
                if(recipient.Role==3)throw new ReplyFailure("reply_recipient_bcc_forbidden");
                if(recipient.Role!=1&&recipient.Role!=2)throw new ReplyFailure("reply_recipient_role_invalid");
                string address=CheckedAddress(recipient.Address,"reply_recipient_smtp_unavailable");
                if(!seen.Add(address))throw new ReplyFailure("reply_recipient_duplicate");
                if(seen.Count>100)throw new ReplyFailure("reply_recipient_count_invalid");
                (recipient.Role==1?to:cc).Add(address);
            }
            if(to.Count==0)throw new ReplyFailure("reply_recipient_to_missing");
            to.Sort(StringComparer.Ordinal);cc.Sort(StringComparer.Ordinal);
            return new ReplyRecipientSet(string.Join("; ",to),string.Join("; ",cc));
        }
        public static string CheckedAddress(string value,string code)
        {
            if(string.IsNullOrWhiteSpace(value)||value.Length>320||value.IndexOfAny(new[]{'\r','\n',';'})>=0)
                throw new ReplyFailure(code);
            try
            {
                var parsed=new MailAddress(value);
                if(string.IsNullOrEmpty(parsed.User)||string.IsNullOrEmpty(parsed.Host)||
                    !string.Equals(parsed.Address,value,StringComparison.OrdinalIgnoreCase))
                    throw new ReplyFailure(code);
                return parsed.Address;
            }
            catch(FormatException){throw new ReplyFailure(code);}
        }
    }
}
