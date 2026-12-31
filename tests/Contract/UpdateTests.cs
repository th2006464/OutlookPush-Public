using System;
using System.Net;
using System.Text;
using OutlookPush.Services;
class UpdateTests
{
 static void Assert(bool v,string m){if(!v)throw new Exception(m);}
 static byte[] Json(string tag,bool draft=false,bool prerelease=false)
 {
  return Encoding.UTF8.GetBytes("{\"tag_name\":\""+tag+"\",\"draft\":"+(draft?"true":"false")+",\"prerelease\":"+(prerelease?"true":"false")+",\"html_url\":\"https://untrusted.invalid/download.exe\"}");
 }
 public static void Run()
 {
  var latest=ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.OK,Json("v1.0.10"));
  Assert(latest.Status==UpdateStatus.UpdateAvailable&&latest.Latest=="1.0.10","numeric comparison, not lexicographic");
  Assert(latest.ReleasesUrl=="https://github.com/th2006464/OutlookPush-Public/releases/latest","no remote-provided URL");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.OK,Json("v1.0.8")).Status==UpdateStatus.Current,"4-component local and 3-component tag");
  Assert(ReleaseUpdateCheck.Evaluate("1.1.0.0",HttpStatusCode.OK,Json("v1.0.10")).Status==UpdateStatus.Current,"local newer");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.NotFound,null).Status==UpdateStatus.AccessRequired,"private repo auth fallback");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.Unauthorized,null).Status==UpdateStatus.AccessRequired,"auth fallback");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.Forbidden,null).Status==UpdateStatus.Unavailable,"rate limit or policy cannot imply latest");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.Redirect,null).Status==UpdateStatus.Unavailable,"redirect not followed");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.OK,Json("v99.0.0",true)).Status==UpdateStatus.Unavailable,"draft not release");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.OK,Json("v99.0.0",false,true)).Status==UpdateStatus.Unavailable,"pre-release not stable");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.OK,Json("v1.0.8-beta")).Status==UpdateStatus.Unavailable,"invalid tag");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.OK,Json("v1.0.8/../../evil")).Status==UpdateStatus.Unavailable,"reject unsafe tag");
  Assert(ReleaseUpdateCheck.Evaluate("unknown",HttpStatusCode.OK,Json("v1.0.8")).Status==UpdateStatus.Unavailable,"unknown installed version");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.OK,Encoding.UTF8.GetBytes("invalid")).Status==UpdateStatus.Unavailable,"invalid JSON");
  Assert(ReleaseUpdateCheck.Evaluate("1.0.8.0",HttpStatusCode.OK,new byte[65537]).Status==UpdateStatus.Unavailable,"bounded response");
  Console.WriteLine("Update check numeric comparison, private repository fallback, URL pinning and errors passed");
 }
}
