"""Run after building the Contract test project. Synthetic loopback only."""
import hashlib,json,ssl,subprocess,tempfile,sys
from pathlib import Path
ROOT=Path(__file__).resolve().parents[2]
def main():
    dotnet=sys.argv[1] if len(sys.argv)>1 else "dotnet"
    dll=ROOT/"tests/Contract/bin/Debug/net8.0/Contract.dll"
    with tempfile.TemporaryDirectory() as tmp:
        p=Path(tmp);config=p/"pairing.json";certdir=p/"reader"
        fixture=subprocess.Popen([dotnet,str(dll),"--pairing-fixture",str(config)],stdin=subprocess.PIPE,stdout=subprocess.PIPE,stderr=subprocess.PIPE,text=True)
        try:
            offer=fixture.stdout.readline()
            obj=json.loads(offer)
            bad=dict(obj);bad["serverPin"]="a"*64
            # The wrong server fingerprint must fail before the pairing code is sent.
            proc=subprocess.run([sys.executable,str(ROOT/"tools/pair_reader.py"),"--cert-dir",str(certdir)],input=json.dumps(bad),text=True,capture_output=True,timeout=15)
            assert proc.returncode!=0 and not config.exists(),"wrong server pin unexpectedly paired"
            result=subprocess.run([sys.executable,str(ROOT/"tools/pair_reader.py"),"--cert-dir",str(certdir)],input="首次设备配对\n"+offer,text=True,capture_output=True,timeout=30)
            assert result.returncode==0,result.stderr
            reply=json.loads(result.stdout)
            assert reply["paired"] and reply["healthVerified"] and reply["outlookConnected"]
            saved=json.loads(config.read_text())
            pin=hashlib.sha256(ssl.PEM_cert_to_DER_cert((certdir/"client.crt").read_text())).hexdigest()
            assert saved["ReaderCertificateSha256"]==pin and saved["ReaderAddress"]=="127.0.0.1"
            assert "code" not in saved and "code" not in reply
            print("Python one-copy pairing -> .NET TLS approval -> persisted exact peer -> health passed")
        finally:
            if fixture.poll() is None:
                fixture.stdin.write("\n");fixture.stdin.flush();fixture.wait(timeout=10)
if __name__=="__main__":main()
