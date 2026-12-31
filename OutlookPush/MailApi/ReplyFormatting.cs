using System;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookPush.MailApi
{
    internal sealed class FormattedReply
    {
        public readonly string Html, VisibleText;
        public readonly bool HasBold;
        public FormattedReply(string html,string visibleText,bool hasBold)
        {Html=html;VisibleText=visibleText;HasBold=hasBold;}
    }
    internal static class ReplyFormatting
    {
        // One deliberately small markup vocabulary: exactly two asterisks,
        // non-empty non-whitespace-edged text on one line, no nested asterisks.
        // All unmatched or malformed syntax stays literal.
        private static readonly Regex Bold=new Regex(@"(?<![\\*])\*\*(?![\s*])(?<text>[^*\r\n]+?)(?<!\s)\*\*(?!\*)",RegexOptions.CultureInvariant);
        public static FormattedReply Render(string body)
        {
            body=Normalize(body);
            var html=new StringBuilder();
            var visible=new StringBuilder();
            bool bold=false;
            string[] lines=body.Split('\n');
            for(int l=0;l<lines.Length;l++)
            {
                if(l>0){html.Append("<br>");visible.Append('\n');}
                string line=lines[l];
                int at=0;
                foreach(Match match in Bold.Matches(line))
                {
                    string literal=line.Substring(at,match.Index-at);
                    AppendEscaped(html,line,at,match.Index-at);visible.Append(literal);
                    string emphasis=match.Groups["text"].Value;
                    html.Append("<strong>");AppendEscaped(html,line,match.Groups["text"].Index,match.Groups["text"].Length);html.Append("</strong>");
                    visible.Append(emphasis);bold=true;at=match.Index+match.Length;
                }
                string tail=line.Substring(at);
                AppendEscaped(html,line,at,line.Length-at);visible.Append(tail);
            }
            return new FormattedReply(html.ToString(),visible.ToString(),bold);
        }
        public static string Normalize(string text)
        {return (text??"").Replace("\r\n","\n").Replace("\r","\n");}
        private static void AppendEscaped(StringBuilder html,string value)
        {AppendEscaped(html,value,0,value.Length);}
        private static void AppendEscaped(StringBuilder html,string value,int start,int count)
        {
            for(int i=start;i<start+count;i++)
            {
                switch(value[i])
                {
                    case '&':html.Append("&amp;");break;
                    case '<':html.Append("&lt;");break;
                    case '>':html.Append("&gt;");break;
                    case '"':html.Append("&quot;");break;
                    case '\'':html.Append("&#39;");break;
                    case '\t':html.Append("&nbsp;&nbsp;&nbsp;&nbsp;");break;
                    case ' ':
                        if(i==0||i==value.Length-1||value[i-1]==' ')html.Append("&nbsp;");
                        else html.Append(' ');
                        break;
                    default:html.Append(value[i]);break;
                }
            }
        }
        private static string EscapePlain(string text)
        {
            var sb=new StringBuilder();
            string[] lines=Normalize(text).Split('\n');
            for(int i=0;i<lines.Length;i++){if(i>0)sb.Append("<br>");AppendEscaped(sb,lines[i]);}
            return sb.ToString();
        }
        // No HTML supplied by the caller. The fragment is exclusively Render()'s
        // escaped text plus <strong>/<br>; a native Outlook HTML reply is kept
        // verbatim below that fragment, including formatting and signature.
        public static string ComposePlainQuoteHtml(string fragment,string quotedText)
        {return "<html><body><div>"+fragment+"</div><br>"+EscapePlain(quotedText)+"</body></html>";}
        public static string InsertIntoHtml(string original,string fragment)
        {
            int at=BodyStart(original);
            if(at<0)throw new InvalidOperationException("No unambiguous HTML body");
            return original.Insert(at,"<div>"+fragment+"</div><br>");
        }
        public static bool HasHtmlBody(string html){return BodyStart(html)>=0;}
        // Scan actual tags before the body. Skip comments, quoted attributes and
        // raw-text elements; never insert into a script/style/attribute/comment.
        private static int BodyStart(string html)
        {
            if(string.IsNullOrEmpty(html))return -1;
            int i=0;
            while(i<html.Length)
            {
                i=html.IndexOf('<',i);
                if(i<0)return -1;
                if(i+4<=html.Length&&string.CompareOrdinal(html,i,"<!--",0,4)==0)
                {
                    int end=html.IndexOf("-->",i+4,StringComparison.Ordinal);
                    if(end<0)return -1;
                    i=end+3;continue;
                }
                int j=i+1;
                bool close=j<html.Length&&html[j]=='/';
                if(close)j++;
                int start=j;
                while(j<html.Length&&(char.IsLetterOrDigit(html[j])||html[j]==':'||html[j]=='-'||html[j]=='_'))j++;
                string tag=html.Substring(start,j-start).ToLowerInvariant();
                int endTag=TagEnd(html,j);
                if(endTag<0)return -1;
                if(!close&&tag=="body"&&(j==endTag||char.IsWhiteSpace(html[j]))&&html[endTag-1]!='/')
                    return endTag+1;
                i=endTag+1;
                if(!close&&(tag=="script"||tag=="style"||tag=="title"||tag=="textarea"||tag=="template"||tag=="noscript"))
                {
                    int end=html.IndexOf("</"+tag,i,StringComparison.OrdinalIgnoreCase);
                    if(end<0)return -1;
                    i=end;
                }
            }
            return -1;
        }
        private static int TagEnd(string html,int i)
        {
            char quote='\0';
            for(;i<html.Length;i++)
            {
                char c=html[i];
                if(quote!='\0'){if(c==quote)quote='\0';}
                else if(c=='\''||c=='"')quote=c;
                else if(c=='>')return i;
                else if(c=='<')return -1;
            }
            return -1;
        }

        // A marker is only trusted in a recognizable new-reply prefix.
        // Unknown layout is reported as null, not absence.
        public static bool? HasSupportSignature(string quoted)
        {
            if(string.IsNullOrWhiteSpace(quoted))return false;
            string[] lines=Normalize(quoted).Split('\n');
            for(int i=0;i<lines.Length;i++)
            {
                string line=lines[i].Trim();
                bool separator=Regex.IsMatch(line,@"^[-_]+\s*(Original Message|原始邮件|原邮件)\s*[-_]+$",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
                bool wrote=Regex.IsMatch(line,@"^On .+ wrote:$",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
                bool from=Regex.IsMatch(line,@"^(From|发件人)\s*[:：]",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
                if(!separator&&!wrote&&!from)continue;
                if(from&&!separator&&!wrote)
                {
                    int mask=0;
                    for(int j=i+1;j<lines.Length&&j<=i+12;j++)
                    {
                        string next=lines[j].Trim();
                        if(Regex.IsMatch(next,@"^(Sent|Date|发送时间|发件时间|发送日期)\s*[:：]",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant))mask|=1;
                        if(Regex.IsMatch(next,@"^(To|收件人)\s*[:：]",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant))mask|=2;
                        if(Regex.IsMatch(next,@"^(Subject|主题)\s*[:：]",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant))mask|=4;
                    }
                    if(mask!=3&&mask!=5&&mask!=6&&mask!=7)continue;
                }
                string prefix=string.Join("\n",lines,0,i);
                return Regex.IsMatch(prefix,@"\bIT\s+Support\b",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
            }
            return null;
        }
    }
}
