using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace OutlookPush.MailApi
{
    public sealed class MailRequest
    {
        public bool IsHealth;
        public string Folder, Query;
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
            if (i < 0 || target.Substring(0,i) != "/v1/mail") return false;
            var values = new Dictionary<string,string>(StringComparer.Ordinal);
            foreach (var part in target.Substring(i+1).Split('&'))
            {
                int eq = part.IndexOf('=');
                if (eq < 1) return false;
                string k = part.Substring(0,eq);
                string v = part.Substring(eq+1);
                if (k!="folder" && k!="days" && k!="limit" && k!="offset" && k!="body" && k!="q") return false;
                if (values.ContainsKey(k) || Regex.IsMatch(v, "%(?![0-9A-Fa-f]{2})")) return false;
                try { v = Uri.UnescapeDataString(v.Replace("+"," ")); } catch { return false; }
                foreach(char c in v) if(char.IsControl(c))return false;
                values[k]=v;
            }
            string folder, q, body;
            if(!values.TryGetValue("folder",out folder)||(folder!="inbox"&&folder!="sent"))return false;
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
