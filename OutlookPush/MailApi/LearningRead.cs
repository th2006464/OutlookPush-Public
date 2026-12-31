using System;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookPush.MailApi
{
    // Only hints at quoted material; raw text is never altered.
    internal static class LearningRead
    {
        // SAFEARRAY dimension order follows the PIA contract. Accept a transposed
        // marshaled representation only if the dimension/date columns identify it.
        public static bool TryTableShape(Array values,int columns,out bool columnsFirst)
        {
            columnsFirst=true;
            if(values==null||values.Rank!=2)return false;
            bool a=values.GetLength(0)==columns,b=values.GetLength(1)==columns;
            if(!a&&!b)return false;
            if(a&&!b)return true;
            if(b&&!a){columnsFirst=false;return true;}
            int left=0,right=0,base0=values.GetLowerBound(0),base1=values.GetLowerBound(1);
            for(int i=0;i<columns;i++)
            {
                if(values.GetValue(base0+2,base1+i) is DateTime)left++;
                if(values.GetValue(base0+i,base1+2) is DateTime)right++;
            }
            columnsFirst=left>=right;return left!=right||left==0;
        }
        public static object Cell(Array values,bool columnsFirst,int row,int column)
        {
            return values.GetValue(values.GetLowerBound(0)+(columnsFirst?column:row),
                values.GetLowerBound(1)+(columnsFirst?row:column));
        }
        public static bool IsMail(string cls)
        {return string.Equals(cls,"IPM.Note",StringComparison.OrdinalIgnoreCase)||(cls!=null&&cls.StartsWith("IPM.Note.",StringComparison.OrdinalIgnoreCase));}
        public static string Hash(string body)
        {
            using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(body))).Replace("-","").ToLowerInvariant();
        }
        public static MailQueryResult Chunk(string body,int offset,int limit,string expected)
        {
            body=body??"";
            if(offset<0||offset>body.Length||limit<2||limit>12000||(offset>0&&expected==null)||
                (offset<body.Length&&offset>0&&char.IsLowSurrogate(body[offset])&&char.IsHighSurrogate(body[offset-1])))
                return MailQueryResult.Fail("invalid_body_offset");
            var hash=Hash(body);
            if(expected!=null&&!string.Equals(hash,expected,StringComparison.OrdinalIgnoreCase))return MailQueryResult.Fail("body_changed_restart");
            int end=offset+Math.Min(limit,body.Length-offset);
            if(end<body.Length&&end>offset&&char.IsHighSurrogate(body[end-1])&&char.IsLowSurrogate(body[end]))end--;
            // Only a standard reply separator or a complete header block, not arbitrary "From:".
            var separator=Regex.Match(body,@"(?im)^[ \t]*-{3,}[ \t]*(?:Original Message|原始邮件|转发邮件)[ \t]*-{3,}[ \t]*\r?$");
            var headers=Regex.Match(body,@"(?im)^[ \t]*(?:From|发件人|寄件者)\s*[:：][^\r\n]*\r?\n[ \t]*(?:Sent|发送时间|发送日期|寄件日期)\s*[:：][^\r\n]*\r?\n[ \t]*(?:To|收件人)\s*[:：][^\r\n]*\r?\n(?:[ \t]*(?:Cc|抄送)\s*[:：][^\r\n]*\r?\n)?[ \t]*(?:Subject|主题|主旨)\s*[:：]");
            int? quote=separator.Success?(int?)separator.Index:null;
            if(headers.Success&&(!quote.HasValue||headers.Index<quote.Value))quote=headers.Index;
            return new MailQueryResult{Ok=true,Connected=true,BodyChunk=body.Substring(offset,end-offset),BodyLength=body.Length,BodyOffset=offset,NextBodyOffset=end<body.Length?(int?)end:null,BodyHash=hash,QuoteStart=quote};
        }
    }
}
