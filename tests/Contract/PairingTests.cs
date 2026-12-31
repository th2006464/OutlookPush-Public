using System;
using System.IO;
using OutlookPush.MailApi;
static class PairingTests
{
    public static void Run()
    {
        var ok=new MailApiPairing {BindAddress="192.168.50.10",ReaderAddress="192.168.50.20",ReaderCertificateSha256=new string('a',64),Port=18765};
        ok.Validate();
        foreach(var invalid in new[]{"0.0.0.0","255.255.255.255","8.8.8.8","192.168.50","::1","224.0.0.1"})
        {
            ok.BindAddress=invalid;Reject(()=>ok.Validate());
        }
        ok.BindAddress="100.64.50.10";ok.Validate();
        ok.ReaderAddress="127.0.0.1";ok.Validate();
        ok.ReaderCertificateSha256=new string('0',64);Reject(()=>ok.Validate());
        ok.ReaderCertificateSha256="not-paired";Reject(()=>ok.Validate());
        ok.ReaderCertificateSha256=new string('A',64);ok.Port=0;Reject(()=>ok.Validate());
        ok.Port=18765;ok.Validate();
        if(ok.ReaderCertificateSha256!=new string('a',64))throw new Exception("Pin not normalized.");
        string path=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString());
        try{
            Reject(()=>MailApiPairing.Load(path));
            File.WriteAllText(path,"{}");Reject(()=>MailApiPairing.Load(path));
            File.WriteAllText(path,"{\"BindAddress\":\"192.168.50.10\",\"ReaderAddress\":\"192.168.50.20\",\"ReaderCertificateSha256\":\""+new string('a',64)+"\",\"Port\":18765}");
            if(MailApiPairing.Load(path).Port!=18765)throw new Exception("Pairing load.");
            byte[] contents=File.ReadAllBytes(path);
            using(var f=new FileStream(path,FileMode.Create)){f.Write(new byte[]{0xef,0xbb,0xbf},0,3);f.Write(contents,0,contents.Length);}
            if(MailApiPairing.Load(path).Port!=18765)throw new Exception("PowerShell UTF-8 BOM pairing load.");
        }finally{if(File.Exists(path))File.Delete(path);}
        Console.WriteLine("Local pairing validation, missing file, private address and exact pin tests passed.");
    }
    static void Reject(Action action){try{action();}catch{return;}throw new Exception("Invalid pairing accepted.");}
}
