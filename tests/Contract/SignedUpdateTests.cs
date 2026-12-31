using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using OutlookPush.Services;
class SignedUpdateTests
{
 static void Assert(bool v,string m){if(!v)throw new Exception(m);}
 static void Reject(Action action,string message)
 {
  try{action();throw new Exception("accepted "+message);}
  catch(InvalidDataException){}
 }
 static byte[] Sign(RSA rsa,string version,string file,long size,string sha)
 {
  string payload="OutlookPush-Update-v1\nversion="+version+"\nfile="+file+"\nsize="+size+"\nsha256="+sha+"\n";
  byte[] sig=rsa.SignData(Encoding.ASCII.GetBytes(payload),HashAlgorithmName.SHA256,RSASignaturePadding.Pkcs1);
  return Encoding.ASCII.GetBytes(payload+"signature="+Convert.ToBase64String(sig)+"\n");
 }
 public static void Run()
 {
  using(var rsa=RSA.Create(2048))
  using(var wrong=RSA.Create(2048))
  {
   var pub=rsa.ExportParameters(false);
   string sha=new string('a',64);
   var valid=Sign(rsa,"1.0.11","OutlookPush-1.0.11.exe",150000,sha);
   var manifest=SignedUpdateManifest.Parse(valid,pub);
   Assert(manifest.Version=="1.0.11"&&manifest.FileName=="OutlookPush-1.0.11.exe"&&manifest.Size==150000&&manifest.Sha256==sha,"valid signed manifest");
   Assert(manifest.IsNewerThan("1.0.10.0")&&!manifest.IsNewerThan("1.0.11.0")&&!manifest.IsNewerThan("1.0.12.0"),"monotonic compare");
   Assert(!manifest.IsNewerThan("invalid"),"invalid installed cannot downgrade");
   var tamper=Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(valid).Replace("150000","150001"));
   Reject(()=>SignedUpdateManifest.Parse(tamper,pub),"size tamper");
   Reject(()=>SignedUpdateManifest.Parse(valid,wrong.ExportParameters(false)),"wrong signer");
   Reject(()=>SignedUpdateManifest.Parse(Sign(rsa,"1.0.11","../OutlookPush.exe",150000,sha),pub),"signed traversal");
   Reject(()=>SignedUpdateManifest.Parse(Sign(rsa,"1.0.11","OutlookPush-1.0.12.exe",150000,sha),pub),"signed wrong file version");
   Reject(()=>SignedUpdateManifest.Parse(Sign(rsa,"01.0.11","OutlookPush-01.0.11.exe",150000,sha),pub),"noncanonical version");
   Reject(()=>SignedUpdateManifest.Parse(Sign(rsa,"1.0.11","OutlookPush-1.0.11.exe",6000000,sha),pub),"size maximum");
   Reject(()=>SignedUpdateManifest.Parse(Sign(rsa,"1.0.11","OutlookPush-1.0.11.exe",150000,"bad"),pub),"invalid hash");
   Reject(()=>SignedUpdateManifest.Parse(Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(valid)+"extra=1\n"),pub),"extra manifest data");
   Reject(()=>SignedUpdateManifest.Parse(new byte[4097],pub),"oversize manifest");
   var dir=Path.Combine(Path.GetTempPath(),"outlook-update-test-"+Guid.NewGuid().ToString("N"));
   Directory.CreateDirectory(dir);
   try
   {
    string path=Path.Combine(dir,manifest.FileName);
    File.WriteAllBytes(path,new byte[150000]);
    Reject(()=>manifest.VerifyExecutable(path),"digest mismatch");
    string hash=SignedUpdateManifest.FileSha256(path);
    var notExe=SignedUpdateManifest.Parse(Sign(rsa,"1.0.11",manifest.FileName,150000,hash),pub);
    Reject(()=>notExe.VerifyExecutable(path),"matching hash is not valid PE");
    string target=Path.Combine(dir,"installed.exe");
    string stage=Path.Combine(dir,"next.tmp");
    string backup=Path.Combine(dir,"previous.exe");
    File.WriteAllText(target,"old release");File.WriteAllText(stage,"new release");
    UpdateFileTransaction.Replace(stage,target,backup);
    Assert(File.ReadAllText(target)=="new release"&&File.ReadAllText(backup)=="old release","atomic replace preserves previous");
    UpdateFileTransaction.Rollback(target,backup,Path.Combine(dir,"failed.exe"));
    Assert(File.ReadAllText(target)=="old release"&&File.ReadAllText(backup)=="old release"&&File.ReadAllText(Path.Combine(dir,"failed.exe"))=="new release","rollback preserves backup and failed binary");
    string missing=Path.Combine(dir,"missing.exe");
    UpdateFileTransaction.RestoreMissingTarget(missing,backup);
    Assert(File.ReadAllText(missing)=="old release"&&File.ReadAllText(backup)=="old release","restore missing target preserves backup");
    bool refused=false;try{UpdateFileTransaction.RestoreMissingTarget(missing,backup);}catch(IOException){refused=true;}
    Assert(refused&&File.ReadAllText(missing)=="old release","never overwrite unexpected target");
   }
   finally{Directory.Delete(dir,true);}
  }
  Console.WriteLine("Signed update authentication, monotonic version, path/size/hash/PE checks and atomic backup/rollback tests passed");
 }
}
