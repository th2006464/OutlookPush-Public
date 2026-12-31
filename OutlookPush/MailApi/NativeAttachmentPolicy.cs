using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookPush.MailApi
{
    internal sealed class NativeAttachmentInfo
    {
        public readonly int Index,Type,Method,Size,Flags;
        public readonly string FileName,ContentId,Mime,Location;
        public readonly bool Hidden;
        public NativeAttachmentInfo(int index,int type,int method,int size,string filename,string contentId,string mime,bool hidden,int flags,string location)
        {Index=index;Type=type;Method=method;Size=size;FileName=filename;ContentId=contentId;Mime=mime;Hidden=hidden;Flags=flags;Location=location;}
        public bool ByValue {get{return Type==1&&(Method<0||Method==1);}}
        public bool RasterMime {get{return NativeAttachmentPolicy.IsRasterMime(Mime);}}
        public string Diagnostic(bool referenced)
        {
            // Only bounded codes and booleans, never actual names/CIDs/MIME strings.
            return "type_"+Math.Max(-1,Math.Min(100,Type)).ToString(CultureInfo.InvariantCulture).Replace("-","n")+
                "_method_"+Math.Max(-1,Math.Min(100,Method)).ToString(CultureInfo.InvariantCulture).Replace("-","n")+
                "_hidden_"+(Hidden?"1":"0")+"_mhtml_"+((Flags&4)!=0?"1":"0")+
                "_cid_ref_"+(referenced?"1":"0")+"_raster_mime_"+(RasterMime?"1":"0");
        }
        public string OmissionFingerprint()
        {
            // An omitted file is never opened. Fingerprint its original identity
            // and metadata, including position, type, size, and name, only in RAM.
            var data=new StringBuilder();
            foreach(string value in new[]{Index.ToString(CultureInfo.InvariantCulture),Type.ToString(CultureInfo.InvariantCulture),
                Method.ToString(CultureInfo.InvariantCulture),Size.ToString(CultureInfo.InvariantCulture),FileName,ContentId,Mime,
                Hidden?"1":"0",Flags.ToString(CultureInfo.InvariantCulture),Location})
            {
                string s=value??"";
                data.Append(s.Length.ToString(CultureInfo.InvariantCulture)).Append(':').Append(s);
            }
            return NativeAttachmentPolicy.Hash(data.ToString());
        }
    }
    internal sealed class NativeAttachmentPlan
    {
        public readonly int[] InlineIndexes,OmitIndexes;
        public readonly string OmissionDigest;
        public NativeAttachmentPlan(int[] inline,int[] omit,string digest)
        {InlineIndexes=inline;OmitIndexes=omit;OmissionDigest=digest;}
    }
    internal static class NativeAttachmentPolicy
    {
        internal const int MaximumCount=100;
        private static readonly Regex Tags=new Regex(@"<[A-Za-z][A-Za-z0-9:_-]*(?:[^<>""']|""[^""]*""|'[^']*')*>",RegexOptions.CultureInvariant);
        private static readonly Regex CidPattern=new Regex(@"\bcid\s*:\s*(?:<(?<id>[^<>\s]+)>|(?<id>[^<>\s""'(),;]+))",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
        private static readonly Regex ImageStart=new Regex(@"<(?:img|v:imagedata)(?=[\s/>])",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
        private static readonly Regex StyleBlock=new Regex(@"<style\b[^>]*>(?<css>[\s\S]*?)</style\s*>",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
        private static readonly Regex CssCid=new Regex(@"url\(\s*['""]?cid\s*:\s*(?<id>[^<>\s""'(),;]+)",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);

        public static NativeAttachmentPlan Plan(string quotedHtml,IEnumerable<NativeAttachmentInfo> attachments)
        {
            string html=quotedHtml??"";
            var items=attachments.OrderBy(x=>x.Index).ToList();
            if(items.Count>MaximumCount)throw new ReplyFailure("reply_attachment_count_invalid");
            var references=PotentialCids(html);
            var retainedIds=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var inline=new List<int>();
            var omitted=new List<int>();
            var omittedHashes=new List<string>();
            var indexes=new HashSet<int>();
            foreach(var attachment in items)
            {
                if(attachment.Index<1||!indexes.Add(attachment.Index))throw new ReplyFailure("reply_attachment_index_invalid");
                string cid=NativeInlineImage.NormalizeId(attachment.ContentId);
                bool referenced=cid!=null&&references.Contains(cid);
                if(referenced)
                {
                    if(!retainedIds.Add(cid))throw new ReplyFailure("reply_attachment_cid_duplicate",attachment.Diagnostic(true));
                    if(!attachment.ByValue||!attachment.RasterMime||!NativeInlineImage.ReferencesImage(html,cid))
                        throw new ReplyFailure("reply_attachment_cid_unsupported",attachment.Diagnostic(true));
                    inline.Add(attachment.Index);
                    continue;
                }
                // Some native replies use a content-location rather than CID.
                // Do not omit it if it could be a live quote reference.
                if(LocationPotentiallyReferenced(html,attachment.Location))
                    throw new ReplyFailure("reply_attachment_location_ambiguous",attachment.Diagnostic(false));
                omitted.Add(attachment.Index);
                omittedHashes.Add(attachment.OmissionFingerprint());
            }
            if(!references.SetEquals(retainedIds))
                throw new ReplyFailure("reply_attachment_reference_unresolved","cid_ref_1_resolved_0");
            omitted.Sort((a,b)=>b.CompareTo(a));
            omittedHashes.Sort(StringComparer.Ordinal);
            return new NativeAttachmentPlan(inline.ToArray(),omitted.ToArray(),Hash(string.Join(";",omittedHashes)));
        }
        private static bool LocationPotentiallyReferenced(string html,string location)
        {
            if(string.IsNullOrWhiteSpace(location))return false;
            foreach(Match tag in Tags.Matches(html))
            {
                string text=WebUtility.HtmlDecode(tag.Value);
                if(text.IndexOf(location,StringComparison.OrdinalIgnoreCase)>=0)return true;
                try{if(Uri.UnescapeDataString(text).IndexOf(location,StringComparison.OrdinalIgnoreCase)>=0)return true;}
                catch{}
            }
            return false;
        }
        internal static bool IsRasterMime(string mime)
        {
            switch((mime??"").Trim().ToLowerInvariant())
            {
                case "image/png":case "image/jpeg":case "image/gif":case "image/bmp":
                case "image/x-ms-bmp":case "image/tiff":return true;
                default:return false;
            }
        }
        internal static string Hash(string text)
        {
            using(var sha=SHA256.Create())return Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(text)));
        }
        internal static HashSet<string> PotentialCids(string html)
        {
            // Conservatively include CID tokens in tag attributes (even Office
            // conditional comment/VML) and CSS URLs. NativeInlineImage then
            // requires a real raster image element for retention. A literal
            // "cid:..." in a plain text paragraph does not count as a reference.
            if(html.Length>4*1024*1024)throw new ReplyFailure("reply_html_quote_too_large");
            var result=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(Match tag in Tags.Matches(html))
                foreach(Match match in CidPattern.Matches(WebUtility.HtmlDecode(tag.Value)))
                    Add(result,match.Groups["id"].Value);
            foreach(Match block in StyleBlock.Matches(html))
                foreach(Match match in CssCid.Matches(WebUtility.HtmlDecode(block.Groups["css"].Value)))
                    Add(result,match.Groups["id"].Value);
            // Detect actual malformed image markup only. Do not interpret
            // escaped literal HTML or plain technical text as live references.
            foreach(Match start in ImageStart.Matches(html))
            {
                int begin=start.Index+start.Length;
                if(HasTerminator(html,begin))continue;
                int end=html.IndexOf('<',begin);
                if(end<0)end=html.Length;
                end=Math.Min(end,begin+4096);
                foreach(Match match in CidPattern.Matches(WebUtility.HtmlDecode(html.Substring(begin,end-begin))))
                    Add(result,match.Groups["id"].Value);
            }
            return result;
        }
        private static bool HasTerminator(string html,int start)
        {
            char quote='\0';
            for(int i=start;i<html.Length&&i<=start+16384;i++)
            {
                char c=html[i];
                if(quote!='\0'){if(c==quote)quote='\0';}
                else if(c=='\''||c=='"')quote=c;
                else if(c=='>')return true;
                else if(c=='<')return false;
            }
            return false;
        }
        private static void Add(HashSet<string> result,string value)
        {
            string id;
            try{id=NativeInlineImage.NormalizeId(Uri.UnescapeDataString(value));}
            catch{throw new ReplyFailure("reply_attachment_reference_invalid");}
            if(id==null)throw new ReplyFailure("reply_attachment_reference_invalid");
            result.Add(id);
            if(result.Count>MaximumCount)throw new ReplyFailure("reply_attachment_reference_count_invalid");
        }
    }
}
