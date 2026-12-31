using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using OL=Microsoft.Office.Interop.Outlook;

namespace OutlookPush.MailApi
{
    // Read-only lightweight table and bounded in-memory index. All COM access on existing STA.
    internal sealed class OutlookMailLearning
    {
        private sealed class Snapshot
        {
            internal string Id,FolderKey,Folder;
            internal int Days;
            internal DateTime Expires;
            internal MailQueryResult Summary;
            internal List<MailIndexItem> Rows;
        }
        private Snapshot _snapshot; // one active index, never persisted
        internal void Clear(){_snapshot=null;}
        public MailQueryResult Run(OL.NameSpace session,MailRequest req)
        {
            if(session==null)return MailQueryResult.Fail("outlook_not_connected");
            if(_snapshot!=null&&_snapshot.Expires<=DateTime.UtcNow)_snapshot=null;
            OL.MAPIFolder folder=null;
            try
            {
                folder=session.GetDefaultFolder(req.Folder=="sent"?OL.OlDefaultFolders.olFolderSentMail:OL.OlDefaultFolders.olFolderInbox);
                if(req.Kind=="entry")return ReadBody(session,folder,req);
                string key=folder.StoreID+"|"+folder.EntryID;
                if(req.Kind=="index"&&req.SnapshotId!=null)
                {
                    var state=_snapshot;
                    if(state==null||state.Id!=req.SnapshotId||state.FolderKey!=key||state.Folder!=req.Folder||state.Days!=req.Days)
                        return MailQueryResult.Fail("index_snapshot_expired_restart");
                    return Page(state,req);
                }
                if(req.Kind=="index")_snapshot=null;
                var result=Scan(folder,req,out var rows);
                if(!result.Ok||req.Kind=="stats")return result;
                _snapshot=new Snapshot{Id=Guid.NewGuid().ToString("N"),FolderKey=key,Folder=req.Folder,Days=req.Days,
                    Expires=DateTime.UtcNow.AddMinutes(5),Summary=result,Rows=rows};
                return Page(_snapshot,req);
            }
            catch(COMException){return MailQueryResult.Fail("learning_outlook_unavailable");}
            catch(InvalidOperationException){return MailQueryResult.Fail("learning_outlook_unavailable");}
            finally{Release(folder);}
        }
        private static MailQueryResult Page(Snapshot s,MailRequest req)
        {
            if(req.Offset<0||req.Offset>s.Rows.Count)return MailQueryResult.Fail("index_offset_out_of_range");
            int end=Math.Min(s.Rows.Count,req.Offset+req.Limit);
            var v=s.Summary;
            return new MailQueryResult{Ok=true,Connected=true,Folder=req.Folder,Scope=v.Scope,
                Total=v.Total,Oldest=v.Oldest,Newest=v.Newest,Scanned=v.Scanned,Skipped=v.Skipped,NonMail=v.NonMail,Duplicates=v.Duplicates,
                SnapshotId=s.Id,IndexItems=s.Rows.GetRange(req.Offset,end-req.Offset),
                NextOffset=end<s.Rows.Count?(int?)end:null};
        }
        private static MailQueryResult Scan(OL.MAPIFolder folder,MailRequest req,out List<MailIndexItem> rows)
        {
            bool index=req.Kind=="index";
            rows=index?new List<MailIndexItem>():null;
            var r=new MailQueryResult{Ok=true,Connected=true,Folder=req.Folder,Scope="default_folder_ipm_note",NonMail=0,Duplicates=0,Total=0};
            var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            OL.Table table=null;OL.Columns columns=null;
            var watch=Stopwatch.StartNew();
            try
            {
                string dateColumn=req.Folder=="sent"?"SentOn":"ReceivedTime";
                table=folder.GetTable(Type.Missing,OL.OlTableContents.olUserItems);
                columns=table.Columns;columns.RemoveAll();
                string[] selected=index?new[]{"EntryID","MessageClass",dateColumn,"Subject","LastModificationTime"}:
                    new[]{"EntryID","MessageClass",dateColumn};
                foreach(string field in selected){OL.Column column=null;try{column=columns.Add(field);}finally{Release(column);}}
                table.Sort(dateColumn,true);
                var cutoff=DateTime.Now.AddDays(-req.Days).ToUniversalTime();
                bool done=false;
                while(!done&&!table.EndOfTable)
                {
                    if(watch.ElapsedMilliseconds>18000)return MailQueryResult.Fail("learning_index_timeout_narrow_days");
                    if(r.Scanned>=100000)return MailQueryResult.Fail("learning_scan_limit_narrow_days");
                    var values=table.GetArray(Math.Min(512,100000-r.Scanned)) as Array;
                    if(values==null)return MailQueryResult.Fail("learning_table_shape");
                    if(values.Length==0)break;
                    if(!LearningRead.TryTableShape(values,selected.Length,out var columnsFirst))return MailQueryResult.Fail("learning_table_shape");
                    int rowCount=values.GetLength(columnsFirst?1:0);
                    for(int j=0;j<rowCount;j++)
                    {
                        r.Scanned++;
                        string cls=LearningRead.Cell(values,columnsFirst,j,1) as string;
                        if(string.IsNullOrEmpty(cls)){r.Skipped++;continue;}
                        if(!LearningRead.IsMail(cls)){r.NonMail++;continue;}
                        var date=LearningRead.Cell(values,columnsFirst,j,2);
                        if(!(date is DateTime)){r.Skipped++;continue;}
                        DateTime utc=((DateTime)date).ToUniversalTime();
                        if(utc<cutoff){done=true;break;}
                        string id=LearningRead.Cell(values,columnsFirst,j,0) as string;
                        if(string.IsNullOrEmpty(id)||id.Length>1024){r.Skipped++;continue;}
                        if(!seen.Add(id)){r.Duplicates++;continue;}
                        string time=utc.ToString("o");
                        if(r.Newest==null||string.CompareOrdinal(time,r.Newest)>0)r.Newest=time;
                        if(r.Oldest==null||string.CompareOrdinal(time,r.Oldest)<0)r.Oldest=time;
                        r.Total++;
                        if(index)
                        {
                            if(rows.Count>=30000)return MailQueryResult.Fail("index_snapshot_limit_narrow_days");
                            var modified=LearningRead.Cell(values,columnsFirst,j,4);
                            rows.Add(new MailIndexItem{EntryId=id,Time=time,Subject=MailApiContract.Clip(LearningRead.Cell(values,columnsFirst,j,3) as string,500),
                                ModifiedAt=modified is DateTime?((DateTime)modified).ToUniversalTime().ToString("o"):null});
                        }
                    }
                }
                return r;
            }
            finally{Release(columns);Release(table);}
        }
        private static MailQueryResult ReadBody(OL.NameSpace session,OL.MAPIFolder folder,MailRequest req)
        {
            object raw=null;OL.MAPIFolder parent=null;
            try
            {
                raw=session.GetItemFromID(req.EntryId,folder.StoreID);
                var mail=raw as OL.MailItem;
                if(mail==null)return MailQueryResult.Fail("entry_not_mail");
                parent=mail.Parent as OL.MAPIFolder;
                if(parent==null||!string.Equals(parent.EntryID,folder.EntryID,StringComparison.OrdinalIgnoreCase)||
                    !string.Equals(parent.StoreID,folder.StoreID,StringComparison.OrdinalIgnoreCase))
                    return MailQueryResult.Fail("entry_outside_default_folder");
                var r=LearningRead.Chunk(mail.Body,req.Offset,req.Limit,req.BodyHash);
                if(!r.Ok)return r;
                r.Folder=req.Folder;r.Items=new List<MailQueryItem>{new MailQueryItem{
                    EntryId=mail.EntryID,Subject=MailApiContract.Clip(mail.Subject,500),Sender=MailApiContract.Clip(mail.SenderName,300),
                    SenderAddress=MailApiContract.Clip(mail.SenderEmailAddress,320),To=MailApiContract.Clip(mail.To,1000),Cc=MailApiContract.Clip(mail.CC,1000),
                    Time=(req.Folder=="sent"?mail.SentOn:mail.ReceivedTime).ToUniversalTime().ToString("o"),Unread=mail.UnRead}};
                return r;
            }
            finally{Release(parent);Release(raw);}
        }
        private static void Release(object obj)
        {if(obj!=null&&Marshal.IsComObject(obj)){try{Marshal.ReleaseComObject(obj);}catch{}}}
    }
}
