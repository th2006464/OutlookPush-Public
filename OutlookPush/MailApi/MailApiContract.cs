using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace OutlookPush.MailApi
{
    public sealed class MailRequest
    {
        public bool IsHealth;
        public string Folder, Query, Kind, EntryId, SnapshotId, BodyHash;
        public int Days, Limit, Offset;
        public bool Body;
    }

    // Fixed, read-only protocol. Never pass user query strings to MAPI or a shell.
    public static class MailApiContract
    {
        public static bool TryParse(string method, string target, out MailRequest result)
        {
            result = null;
            if (method != "GET" || string.IsNullOrEmpty(target) || target.Length > 4096 || target.Contains("#")) return false;
            if (target == "/health") { result = new MailRequest { IsHealth = true }; return true; }
            int i = target.IndexOf('?');
            if (i < 0) return false;
            var route=target.Substring(0,i);
            if(route!="/v1/mail"&&route!="/v1/mail-stats"&&route!="/v1/mail-index"&&route!="/v1/mail-body")return false;
            var values = new Dictionary<string,string>(StringComparer.Ordinal);
            foreach (var part in target.Substring(i+1).Split('&'))
            {
                int eq = part.IndexOf('=');
                if (eq < 1) return false;
                string k = part.Substring(0,eq);
                string v = part.Substring(eq+1);
                string allowed=route=="/v1/mail"? "|folder|days|limit|offset|body|q|" :
                    route=="/v1/mail-stats"? "|folder|days|" :
                    route=="/v1/mail-index"? "|folder|days|limit|offset|snapshot|" : "|folder|entryId|limit|offset|sha256|";
                if(k.Contains("|")||!allowed.Contains("|"+k+"|"))return false;
                if (values.ContainsKey(k) || Regex.IsMatch(v, "%(?![0-9A-Fa-f]{2})")) return false;
                try { v = Uri.UnescapeDataString(v.Replace("+"," ")); } catch { return false; }
                foreach(char c in v) if(char.IsControl(c))return false;
                values[k]=v;
            }
            string folder, q, body;
            if(!values.TryGetValue("folder",out folder)||(folder!="inbox"&&folder!="sent"))return false;
            if(route!="/v1/mail")
            {
                int daysNew,limitNew,offsetNew;
                if(route=="/v1/mail-body")
                {
                    string entry,hash;
                    if(!values.TryGetValue("entryId",out entry)||!Regex.IsMatch(entry,@"\A[0-9A-Fa-f]{1,1024}\z"))return false;
                    if(!ReadInt(values,"limit",12000,2,12000,out limitNew)||!ReadInt(values,"offset",0,0,int.MaxValue,out offsetNew))return false;
                    values.TryGetValue("sha256",out hash);
                    if((offsetNew>0&&hash==null)||(hash!=null&&!Regex.IsMatch(hash,@"\A[0-9A-Fa-f]{64}\z")))return false;
                    result=new MailRequest{Kind="entry",Folder=folder,EntryId=entry,Limit=limitNew,Offset=offsetNew,BodyHash=hash};return true;
                }
                if(!ReadInt(values,"days",365,1,3650,out daysNew))return false;
                if(route=="/v1/mail-stats"){result=new MailRequest{Kind="stats",Folder=folder,Days=daysNew};return true;}
                string snapshot;values.TryGetValue("snapshot",out snapshot);
                if(!ReadInt(values,"limit",250,1,250,out limitNew)||!ReadInt(values,"offset",0,0,30000,out offsetNew))return false;
                if((offsetNew>0&&snapshot==null)||(snapshot!=null&&!Regex.IsMatch(snapshot,@"\A[0-9a-f]{32}\z")))return false;
                result=new MailRequest{Kind="index",Folder=folder,Days=daysNew,Limit=limitNew,Offset=offsetNew,SnapshotId=snapshot};return true;
            }
            if(!values.TryGetValue("q",out q))q="";
            if(q.Length>200)return false;
            if(!values.TryGetValue("body",out body))body="0";
            if(body!="0"&&body!="1")return false;
            int days,limit,offset;
            if(!ReadInt(values,"days",30,1,3650,out days)||
               !ReadInt(values,"limit",20,1,body=="1"?20:50,out limit)||
               !ReadInt(values,"offset",0,0,100000,out offset))return false;
            result=new MailRequest{Folder=folder,Days=days,Limit=limit,Offset=offset,Body=body=="1",Query=q.Trim()};
            return true;
        }

        private static bool ReadInt(Dictionary<string,string> v,string key,int fallback,int min,int max,out int number)
        {
            string s;
            if(!v.TryGetValue(key,out s)){number=fallback;return true;}
            return int.TryParse(s,NumberStyles.None,CultureInfo.InvariantCulture,out number)&&number>=min&&number<=max;
        }
        public static string Clip(string value,int max)
        {
            if(string.IsNullOrEmpty(value))return "";
            return value.Length<=max?value:value.Substring(0,max);
        }
        public static bool Match(string value,string q)
        {
            return string.IsNullOrEmpty(q)||(!string.IsNullOrEmpty(value)&&value.IndexOf(q,StringComparison.OrdinalIgnoreCase)>=0);
        }
    }
}
