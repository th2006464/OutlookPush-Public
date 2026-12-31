using System;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using System.Text;

namespace OutlookPush.MailApi
{
    // We never add attachments. Outlook's native HTML quote can contain its
    // own inline images; retain only demonstrably referenced,
    // by-value raster images and revalidate their content fingerprint.
    internal static class NativeInlineImage
    {
        public const int MaxImageBytes=5*1024*1024;
        public const int MaxTotalBytes=20*1024*1024;
        public static string Fingerprint(string html,bool hidden,int flags,bool byValue,string contentId,string mime,string filename,byte[] bytes)
        {
            if(!byValue||bytes==null||bytes.Length==0||bytes.Length>MaxImageBytes||
                string.IsNullOrEmpty(filename)||filename.Length>260||filename.IndexOfAny(new[]{'/', '\\','\0'})>=0)
                return null;
            contentId=NormalizeId(contentId);
            if(contentId==null||!ReferencesImage(html,contentId))return null;
            string ext;
            try{ext=Path.GetExtension(filename).ToLowerInvariant();}catch{return null;}
            mime=(mime??"").Trim().ToLowerInvariant();
            if(!ValidRaster(mime,ext,bytes))return null;
            using(var sha=SHA256.Create())
            {
                string content=Convert.ToBase64String(sha.ComputeHash(bytes));
                return Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(contentId+"\0"+mime+"\0"+filename+"\0"+content)));
            }
        }
        private static bool ValidRaster(string mime,string ext,byte[] data)
        {
            switch(mime)
            {
                case "image/png":return ext==".png"&&Starts(data,new byte[]{137,80,78,71,13,10,26,10});
                case "image/jpeg":return (ext==".jpg"||ext==".jpeg")&&Starts(data,new byte[]{255,216,255});
                case "image/gif":return ext==".gif"&&(Starts(data,Encoding.ASCII.GetBytes("GIF87a"))||Starts(data,Encoding.ASCII.GetBytes("GIF89a")));
                case "image/bmp":case "image/x-ms-bmp":return ext==".bmp"&&Starts(data,new byte[]{66,77});
                case "image/tiff":return (ext==".tif"||ext==".tiff")&&(Starts(data,new byte[]{73,73,42,0})||Starts(data,new byte[]{77,77,0,42}));
                default:return false;
            }
        }
        private static bool Starts(byte[] data,byte[] magic)
        {if(data.Length<magic.Length)return false;for(int i=0;i<magic.Length;i++)if(data[i]!=magic[i])return false;return true;}
        internal static string NormalizeId(string id)
        {
            id=(id??"").Trim();
            if(id.StartsWith("<",StringComparison.Ordinal)&&id.EndsWith(">",StringComparison.Ordinal))id=id.Substring(1,id.Length-2);
            if(id.Length==0||id.Length>512)return null;
            foreach(char c in id)if(char.IsWhiteSpace(c)||char.IsControl(c)||c=='<'||c=='>')return null;
            return id;
        }
        internal static bool ReferencesImage(string html,string cid)
        {return ReferencesImage(html,cid,0);}
        private static bool ReferencesImage(string html,string cid,int depth)
        {
            if(string.IsNullOrEmpty(html))return false;
            int i=0;
            while(i<html.Length)
            {
                i=html.IndexOf('<',i);if(i<0)return false;
                if(i+4<=html.Length&&string.CompareOrdinal(html,i,"<!--",0,4)==0)
                {
                    int comment=html.IndexOf("-->",i+4,StringComparison.Ordinal);
                    if(comment<0)return false;
                    if(depth==0)
                    {
                        string fragment=html.Substring(i,comment+3-i);
                        int contentStart,contentEnd;
                        if(MissingCidImageNormalizer.TryOfficeConditional(fragment,out contentStart,out contentEnd)&&
                            ReferencesImage(fragment.Substring(contentStart,contentEnd-contentStart),cid,depth+1))return true;
                    }
                    i=comment+3;continue;
                }
                int j=i+1;bool close=j<html.Length&&html[j]=='/';if(close)j++;
                int start=j;
                while(j<html.Length&&(char.IsLetterOrDigit(html[j])||html[j]==':'||html[j]=='-'||html[j]=='_'))j++;
                string tag=html.Substring(start,j-start).ToLowerInvariant();
                int end=TagEnd(html,j);if(end<0)return false;
                if(!close&&(tag=="img"||tag=="v:imagedata")&&TagReferences(html,j,end,cid))return true;
                i=end+1;
                if(!close&&(tag=="script"||tag=="style"||tag=="title"||tag=="textarea"||tag=="template"||tag=="noscript"))
                {
                    int rawEnd=html.IndexOf("</"+tag,i,StringComparison.OrdinalIgnoreCase);
                    if(rawEnd<0)return false;i=rawEnd;
                }
            }
            return false;
        }
        private static int TagEnd(string text,int start)
        {
            char quote='\0';
            for(int i=start;i<text.Length;i++)
            {
                char c=text[i];
                if(quote!='\0'){if(c==quote)quote='\0';}
                else if(c=='\''||c=='"')quote=c;
                else if(c=='>')return i;
                else if(c=='<')return -1;
            }
            return -1;
        }
        private static bool TagReferences(string html,int at,int end,string cid)
        {
            bool found=false,hasSrc=false;
            while(at<end)
            {
                while(at<end&&char.IsWhiteSpace(html[at]))at++;
                if(at==end||html[at]=='/')break;
                int start=at;
                while(at<end&&!char.IsWhiteSpace(html[at])&&html[at]!='='&&html[at]!='/'&&html[at]!='\''&&html[at]!='"')at++;
                if(at==start)return false;
                string name=html.Substring(start,at-start);
                while(at<end&&char.IsWhiteSpace(html[at]))at++;
                string value="";
                if(at<end&&html[at]=='=')
                {
                    at++;while(at<end&&char.IsWhiteSpace(html[at]))at++;
                    if(at==end)return false;
                    char quote=html[at];
                    if(quote=='\''||quote=='"')
                    {
                        start=++at;
                        while(at<end&&html[at]!=quote)at++;
                        if(at==end)return false;value=html.Substring(start,at-start);at++;
                    }
                    else
                    {
                        start=at;
                        while(at<end&&!char.IsWhiteSpace(html[at]))at++;
                        value=html.Substring(start,at-start);
                    }
                }
                if(string.Equals(name,"src",StringComparison.OrdinalIgnoreCase))
                {
                    if(hasSrc)return false;hasSrc=true;
                    value=WebUtility.HtmlDecode(value);
                    if(value.StartsWith("cid:",StringComparison.OrdinalIgnoreCase))
                    {
                        try{found=string.Equals(NormalizeId(Uri.UnescapeDataString(value.Substring(4))),cid,StringComparison.OrdinalIgnoreCase);}
                        catch{return false;}
                    }
                }
            }
            return found;
        }
    }
}
