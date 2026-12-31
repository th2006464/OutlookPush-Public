using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookPush.Services
{
    internal enum UpdateStatus { Current, UpdateAvailable, AccessRequired, Unavailable }
    internal sealed class UpdateResult
    {
        public readonly UpdateStatus Status;
        public readonly string Latest;
        // Never take an executable URL or a browser destination from JSON.
        public string ReleasesUrl {get{return ReleaseUpdateCheck.ReleasesUrl;}}
        public UpdateResult(UpdateStatus status,string latest=null)
        {Status=status;Latest=latest;}
    }
    internal static class ReleaseUpdateCheck
    {
        public const string ReleasesUrl="https://github.com/th2006464/OutlookPush-Public/releases/latest";
        private const string MetadataUrl="https://api.github.com/repos/th2006464/OutlookPush-Public/releases/latest";
        private const int MaxResponseBytes=65536;

        [DataContract]
        private sealed class ReleaseMetadata
        {
            [DataMember(Name="tag_name")] public string Tag {get;set;}
            [DataMember(Name="draft")] public bool? Draft {get;set;}
            [DataMember(Name="prerelease")] public bool? Prerelease {get;set;}
        }

        public static UpdateResult Evaluate(string installed,HttpStatusCode status,byte[] json)
        {
            if(status==HttpStatusCode.NotFound||status==HttpStatusCode.Unauthorized)
                return new UpdateResult(UpdateStatus.AccessRequired);
            if(status!=HttpStatusCode.OK||json==null||json.Length==0||json.Length>MaxResponseBytes)
                return new UpdateResult(UpdateStatus.Unavailable);
            try
            {
                ReleaseMetadata metadata;
                using(var input=new MemoryStream(json))
                    metadata=(ReleaseMetadata)new DataContractJsonSerializer(typeof(ReleaseMetadata)).ReadObject(input);
                Version current,latest;
                if(metadata==null||metadata.Draft!=false||metadata.Prerelease!=false||
                    metadata.Tag==null||!Regex.IsMatch(metadata.Tag,@"\Av[0-9]+\.[0-9]+\.[0-9]+\z")||
                    !Version.TryParse(metadata.Tag.Substring(1),out latest)||!Version.TryParse(installed,out current))
                    return new UpdateResult(UpdateStatus.Unavailable);
                current=Normalize(current);latest=Normalize(latest);
                return new UpdateResult(latest>current?UpdateStatus.UpdateAvailable:UpdateStatus.Current,latest.ToString(3));
            }
            catch(Exception){return new UpdateResult(UpdateStatus.Unavailable);}
        }

        private static Version Normalize(Version v)
        {return new Version(v.Major,v.Minor,Math.Max(0,v.Build),Math.Max(0,v.Revision));}

        // Manual only; standard platform HTTPS validation, no credentials,
        // cookies, redirects, browser automation, or automatic executable fetch.
        public static async Task<UpdateResult> CheckAsync(string installed)
        {
            try
            {
                using(var cancellation=new CancellationTokenSource(TimeSpan.FromSeconds(8)))
                using(var handler=new HttpClientHandler{AllowAutoRedirect=false,UseCookies=false,UseDefaultCredentials=false,
                    AutomaticDecompression=DecompressionMethods.GZip|DecompressionMethods.Deflate})
                using(var client=new HttpClient(handler))
                using(var request=new HttpRequestMessage(HttpMethod.Get,MetadataUrl))
                {
                    request.Headers.UserAgent.ParseAdd("OutlookPush-UpdateCheck/1.0");
                    request.Headers.Accept.ParseAdd("application/vnd.github+json");
                    request.Headers.TryAddWithoutValidation("X-GitHub-Api-Version","2022-11-28");
                    request.Headers.CacheControl=new System.Net.Http.Headers.CacheControlHeaderValue{NoCache=true};
                    using(var response=await client.SendAsync(request,HttpCompletionOption.ResponseHeadersRead,cancellation.Token).ConfigureAwait(false))
                    {
                        if(response.StatusCode!=HttpStatusCode.OK)
                            return Evaluate(installed,response.StatusCode,null);
                        if(response.Content.Headers.ContentLength>MaxResponseBytes)
                            return new UpdateResult(UpdateStatus.Unavailable);
                        using(var stream=await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                        using(var buffer=new MemoryStream())
                        {
                            byte[] chunk=new byte[4096];
                            int n;
                            while((n=await stream.ReadAsync(chunk,0,chunk.Length,cancellation.Token).ConfigureAwait(false))>0)
                            {
                                if(buffer.Length+n>MaxResponseBytes)return new UpdateResult(UpdateStatus.Unavailable);
                                buffer.Write(chunk,0,n);
                            }
                            return Evaluate(installed,response.StatusCode,buffer.ToArray());
                        }
                    }
                }
            }
            catch(Exception){return new UpdateResult(UpdateStatus.Unavailable);}
        }
    }
}
