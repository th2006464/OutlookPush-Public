using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookPush.MailApi
{
    internal sealed class MissingImageNormalization
    {
        public readonly string Html,Digest;
        public readonly int OmittedCount;
        public MissingImageNormalization(string html,int count,string digest)
        {Html=html;OmittedCount=count;Digest=digest;}
    }

    // No general HTML rewriting. Only exact unresolved image src tags from
    // the UNSAVED Outlook quote may be replaced, never source messages or
    // user-provided raw markup. Unsupported reference contexts fail closed.
    internal static class MissingCidImageNormalizer
    {
        private const string Placeholder="[原邮件图片无法加载]";
        private static readonly Regex ConditionalStart=new Regex(@"\A<!--\s*\[if\s+(?:gte\s+vml\s+1|vml|gte\s+mso\s+[0-9]{1,3}|mso|!vml|!mso)\]\s*>",
            RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
        private static readonly Regex ConditionalEnd=new Regex(@"<!\s*\[endif\]\s*-->\z",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);

        public static MissingImageNormalization Normalize(string html,IEnumerable<NativeAttachmentInfo> attachments)
        {
            html=html??"";
            var missing=NativeAttachmentPolicy.PotentialCids(html);
            foreach(var item in attachments)
            {
                string id=NativeInlineImage.NormalizeId(item.ContentId);
                if(id!=null)missing.Remove(id);
            }
            if(missing.Count==0)return new MissingImageNormalization(html,0,NativeAttachmentPolicy.Hash(""));
            var removed=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var edits=new List<string>();
            string normalized=Scan(html,0,html.Length,missing,removed,edits,0);
            if(!removed.SetEquals(missing)||NativeAttachmentPolicy.PotentialCids(normalized).Overlaps(missing))
                throw Unsupported();
            string digest=NativeAttachmentPolicy.Hash(string.Join(";",missing.OrderBy(x=>x,StringComparer.OrdinalIgnoreCase))+
                "\0"+string.Join(";",edits));
            return new MissingImageNormalization(normalized,missing.Count,digest);
        }

        internal static bool TryOfficeConditional(string comment,out int start,out int end)
        {
            var first=ConditionalStart.Match(comment);
            var last=ConditionalEnd.Match(comment);
            start=first.Length;end=last.Index;
            return first.Success&&last.Success&&start<=end;
        }

        private static ReplyFailure Unsupported()
        {return new ReplyFailure("reply_attachment_reference_context_unsupported","cid_ref_1_resolved_0_safe_image_context_0");}

        private static string Scan(string html,int start,int end,HashSet<string> missing,HashSet<string> removed,List<string> edits,int depth)
        {
            var result=new StringBuilder(end-start);
            int at=start,pictureDepth=0;
            while(at<end)
            {
                int begin=html.IndexOf('<',at,end-at);
                if(begin<0){result.Append(html,at,end-at);break;}
                result.Append(html,at,begin-at);
                if(begin+4<=end&&string.CompareOrdinal(html,begin,"<!--",0,4)==0)
                {
                    int finish=html.IndexOf("-->",begin+4,end-begin-4,StringComparison.Ordinal);
                    if(finish<0){result.Append(html,begin,end-begin);break;}
                    int next=finish+3;
                    string comment=html.Substring(begin,next-begin);
                    // Recognized Outlook Office/VML conditional comments only.
                    // Ordinary comments and nested/unknown directives unchanged.
                    int contentStart,contentEnd;
                    if(depth==0&&TryOfficeConditional(comment,out contentStart,out contentEnd))
                    {
                        result.Append(html,begin,contentStart);
                        result.Append(Scan(html,begin+contentStart,begin+contentEnd,missing,removed,edits,depth+1));
                        result.Append(html,begin+contentEnd,comment.Length-contentEnd);
                    }
                    else result.Append(comment);
                    at=next;continue;
                }
                int j=begin+1;
                bool close=j<end&&html[j]=='/';
                if(close)j++;
                int nameStart=j;
                while(j<end&&(char.IsLetterOrDigit(html[j])||html[j]==':'||html[j]=='-'||html[j]=='_'))j++;
                string tag=html.Substring(nameStart,j-nameStart).ToLowerInvariant();
                int tagEnd=TagEnd(html,j,end);
                if(tagEnd<0){result.Append(html,begin,end-begin);break;}
                string raw=html.Substring(begin,tagEnd-begin+1);
                at=tagEnd+1;
                if(tag=="picture")
                {
                    pictureDepth=close?Math.Max(0,pictureDepth-1):pictureDepth+1;
                }
                if(!close&&(tag=="img"||tag=="v:imagedata"))
                {
                    Dictionary<string,string> attrs=Attributes(html,j,tagEnd);
                    string value,id=null;
                    if(attrs!=null&&attrs.TryGetValue("src",out value))
                    {
                        value=WebUtility.HtmlDecode(value);
                        if(value.StartsWith("cid:",StringComparison.OrdinalIgnoreCase))
                        {
                            try{id=NativeInlineImage.NormalizeId(Uri.UnescapeDataString(value.Substring(4)));}
                            catch{throw Unsupported();}
                        }
                    }
                    if(id!=null&&missing.Contains(id))
                    {
                        // Don't remove any img having alternate/live resource
                        // paths, extra CID IDs, or a picture parent's sources.
                        var tagReferences=NativeAttachmentPolicy.PotentialCids(raw);
                        if(pictureDepth!=0||tagReferences.Count!=1||!tagReferences.Contains(id)||
                            HasAlternateResource(attrs))throw Unsupported();
                        if(tag=="v:imagedata"&&!SelfClosing(html,j,tagEnd))
                            throw Unsupported();
                        removed.Add(id);
                        edits.Add(begin.ToString(CultureInfo.InvariantCulture)+":"+NativeAttachmentPolicy.Hash(raw));
                        if(tag=="img")result.Append(Placeholder);
                        // Self-closing VML image removed without editing its
                        // shape or inserting text into Office XML markup.
                        continue;
                    }
                }
                result.Append(raw);
                if(!close&&(tag=="script"||tag=="style"||tag=="title"||tag=="textarea"||tag=="template"||tag=="noscript"))
                {
                    int rawEnd=FindRawEnd(html,at,end,tag);
                    if(rawEnd<0){result.Append(html,at,end-at);break;}
                    result.Append(html,at,rawEnd-at);at=rawEnd;
                }
            }
            return result.ToString();
        }

        private static int FindRawEnd(string html,int at,int end,string tag)
        {
            string marker="</"+tag;
            while(at<end)
            {
                int i=html.IndexOf(marker,at,end-at,StringComparison.OrdinalIgnoreCase);
                if(i<0)return -1;
                int j=i+marker.Length;
                if(j>=end||char.IsWhiteSpace(html[j])||html[j]=='>')return i;
                at=j;
            }
            return -1;
        }
        private static bool SelfClosing(string html,int start,int end)
        {
            int i=end-1;while(i>=start&&char.IsWhiteSpace(html[i]))i--;
            return i>=start&&html[i]=='/';
        }
        private static bool HasAlternateResource(Dictionary<string,string> attrs)
        {
            foreach(string name in new[]{"srcset","data-src","dynsrc","lowsrc","background","href","data","poster","longdesc"})
            {
                string value;
                if(attrs.TryGetValue(name,out value)&&!string.IsNullOrWhiteSpace(value))return true;
            }
            string style;
            return attrs.TryGetValue("style",out style)&&WebUtility.HtmlDecode(style).IndexOf("url(",StringComparison.OrdinalIgnoreCase)>=0;
        }
        private static int TagEnd(string html,int start,int end)
        {
            char quote='\0';
            for(int i=start;i<end;i++)
            {
                char c=html[i];
                if(quote!='\0'){if(c==quote)quote='\0';}
                else if(c=='\''||c=='"')quote=c;
                else if(c=='>')return i;
                else if(c=='<')return -1;
            }
            return -1;
        }
        private static Dictionary<string,string> Attributes(string html,int at,int end)
        {
            var attrs=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            while(at<end)
            {
                while(at<end&&char.IsWhiteSpace(html[at]))at++;
                if(at==end)break;
                if(html[at]=='/')
                {
                    at++;while(at<end&&char.IsWhiteSpace(html[at]))at++;
                    return at==end?attrs:null;
                }
                int start=at;
                while(at<end&&!char.IsWhiteSpace(html[at])&&html[at]!='='&&html[at]!='/'&&html[at]!='\''&&html[at]!='"')at++;
                if(at==start)return null;
                string name=html.Substring(start,at-start),value="";
                while(at<end&&char.IsWhiteSpace(html[at]))at++;
                if(at<end&&html[at]=='=')
                {
                    at++;while(at<end&&char.IsWhiteSpace(html[at]))at++;
                    if(at==end)return null;
                    char quote=html[at];
                    if(quote=='\''||quote=='"')
                    {
                        start=++at;while(at<end&&html[at]!=quote)at++;
                        if(at==end)return null;value=html.Substring(start,at-start);at++;
                    }
                    else
                    {
                        start=at;while(at<end&&!char.IsWhiteSpace(html[at]))at++;
                        value=html.Substring(start,at-start);
                    }
                }
                if(attrs.ContainsKey(name))return null;
                attrs.Add(name,value);
            }
            return attrs;
        }
    }
}
