using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using OL = Microsoft.Office.Interop.Outlook;

namespace OutlookPush.MailApi
{
    internal static class OutlookMailQuery
    {
        // COM access is exclusively on the owner's existing Outlook STA context.
        // No Display/Save/Send/UnRead setters, no modification, no PushPlus or dedupe.
        public static MailQueryResult Run(OL.NameSpace session, MailRequest request)
        {
            if (session == null) return MailQueryResult.Fail("outlook_not_connected");
            var result = new MailQueryResult { Ok=true,Connected=true,Folder=request.Folder,Items=new List<MailQueryItem>() };
            OL.MAPIFolder folder=null; OL.Items items=null;
            try
            {
                bool sent=request.Folder=="sent";
                folder=session.GetDefaultFolder(sent?OL.OlDefaultFolders.olFolderSentMail:OL.OlDefaultFolders.olFolderInbox);
                items=folder.Items;
                items.Sort(sent?"[SentOn]":"[ReceivedTime]",true);
                var cutoff=DateTime.Now.AddDays(-request.Days);
                int count=items.Count, i=request.Offset+1;
                bool reachedCutoff=false;
                for (; i<=count && result.Scanned<300 && result.Items.Count<request.Limit; i++)
                {
                    object raw=null;
                    try
                    {
                        raw=items[i];
                        result.Scanned++;
                        var mail=raw as OL.MailItem;
                        if(mail==null) continue;
                        var date=sent?mail.SentOn:mail.ReceivedTime;
                        if(date<cutoff){reachedCutoff=true;break;}
                        string subject=Safe(()=>mail.Subject),name=Safe(()=>mail.SenderName);
                        string address=Safe(()=>mail.SenderEmailAddress);
                        string to=Safe(()=>mail.To),cc=Safe(()=>mail.CC);
                        string body=null;
                        var q=request.Query;
                        bool match=MailApiContract.Match(subject,q)||MailApiContract.Match(name,q)||
                            MailApiContract.Match(address,q)||MailApiContract.Match(to,q)||MailApiContract.Match(cc,q);
                        if(!match && request.Body){body=Safe(()=>mail.Body);match=MailApiContract.Match(body,q);}
                        if(!match)continue;
                        if(request.Body && body==null)body=Safe(()=>mail.Body);
                        result.Items.Add(new MailQueryItem {
                            EntryId=MailApiContract.Clip(Safe(()=>mail.EntryID),1024),
                            Subject=MailApiContract.Clip(subject,500),Sender=MailApiContract.Clip(name,300),
                            SenderAddress=MailApiContract.Clip(address,320),To=MailApiContract.Clip(to,1000),Cc=MailApiContract.Clip(cc,1000),
                            Time=date.ToUniversalTime().ToString("o"),Unread=mail.UnRead,
                            Body=request.Body?MailApiContract.Clip(body,12000):null,
                            BodyTruncated=request.Body&&body!=null&&body.Length>12000
                        });
                    }
                    catch(COMException){result.Skipped++;}
                    finally{Release(raw);}
                }
                if(!reachedCutoff && i<=count && i<=100000)result.NextOffset=i-1;
                return result;
            }
            catch(COMException){return MailQueryResult.Fail("outlook_unavailable");}
            catch(InvalidOperationException){return MailQueryResult.Fail("outlook_unavailable");}
            finally{Release(items);Release(folder);}
        }
        private static string Safe(Func<string> read)
        {
            try{return read()??"";}catch(COMException){return "";}
        }
        private static void Release(object obj)
        {
            if(obj!=null&&Marshal.IsComObject(obj)){try{Marshal.ReleaseComObject(obj);}catch{}}
        }
    }
}
