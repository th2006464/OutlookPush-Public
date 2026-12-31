"""First-time OutlookPush-Public pairing. Read the copied offer from stdin only."""
import argparse
import datetime as dt
import ipaddress
import json
import os
import re
import shutil
import ssl
import subprocess
import sys
import tempfile
from pathlib import Path
from urllib.parse import urlencode
from dot_reader import PinnedConnection

ALLOWED_NETWORKS=tuple(ipaddress.ip_network(n) for n in
    ("10.0.0.0/8","172.16.0.0/12","192.168.0.0/16","100.64.0.0/10","127.0.0.0/8"))

def parse_offer(text):
    # The GUI includes human-readable instructions around the one-line JSON.
    matches=[line.strip() for line in text.splitlines() if line.strip().startswith("{") and line.strip().endswith("}")]
    if len(matches)!=1:raise ValueError("Paste exactly one fresh pairing offer from OutlookPush.")
    def unique(pairs):
        d={}
        for k,v in pairs:
            if k in d:raise ValueError("Duplicate pairing field.")
            d[k]=v
        return d
    o=json.loads(matches[0],object_pairs_hook=unique)
    if set(o)!={"version","host","port","serverPin","code","expiresUtc"} or type(o["version"])!=int or o["version"]!=1:
        raise ValueError("Unsupported pairing offer.")
    host=ipaddress.IPv4Address(o["host"])
    if str(host)!=o["host"] or not any(host in n for n in ALLOWED_NETWORKS):raise ValueError("Only exact private IPv4 addresses may be paired.")
    if type(o["port"])!=int or not 1024<=o["port"]<=65535:raise ValueError("Invalid pairing port.")
    if not isinstance(o["serverPin"],str) or not re.fullmatch(r"[a-fA-F0-9]{64}",o["serverPin"]):raise ValueError("Invalid server certificate fingerprint.")
    if not isinstance(o["code"],str) or not re.fullmatch(r"[a-f0-9]{32}",o["code"]):raise ValueError("Invalid pairing code.")
    # .NET 'o' formatting includes seven fractional digits and Z suffix.
    stamp=re.sub(r"(\.\d{6})\d+(?=Z|[+-]|$)",r"\1",o["expiresUtc"]).replace("Z","+00:00")
    expires=dt.datetime.fromisoformat(stamp)
    if expires.tzinfo is None or expires<=dt.datetime.now(dt.timezone.utc):
        raise ValueError("Pairing offer expired; request another.")
    if expires-dt.datetime.now(dt.timezone.utc)>dt.timedelta(minutes=6):
        raise ValueError("Pairing expiry is invalid; synchronize the clocks and regenerate.")
    return o

def ensure_certificate(directory):
    directory=Path(directory)
    directory.mkdir(parents=True,exist_ok=True,mode=0o700)
    if directory.is_symlink():raise ValueError("Certificate directory cannot be a symbolic link.")
    key=directory/"client.key";cert=directory/"client.crt"
    if key.is_symlink() or cert.is_symlink():raise ValueError("Certificate files cannot be symbolic links.")
    if key.exists() and cert.exists():
        # Validate matching key/certificate without replacing anything.
        ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT).load_cert_chain(str(cert),str(key))
        return
    if key.exists() or cert.exists():raise ValueError("Existing certificate pair is incomplete; choose another private certificate directory.")
    openssl=shutil.which("openssl")
    if not openssl and os.name=="nt":
        for base in (os.environ.get("ProgramFiles"),os.environ.get("ProgramFiles(x86)"),os.environ.get("LOCALAPPDATA")):
            if not base:continue
            for relative in ("Git/usr/bin/openssl.exe","Git/mingw64/bin/openssl.exe","Programs/Git/usr/bin/openssl.exe"):
                candidate=Path(base)/relative
                if candidate.is_file():openssl=str(candidate);break
            if openssl:break
    if not openssl:raise ValueError("OpenSSL is required on the AI reading device (Git for Windows can provide it).")
    created=[]
    try:
        with tempfile.TemporaryDirectory(dir=directory) as work:
            work=Path(work)
            config=work/"client.cnf"
            config.write_text("[req]\nprompt = no\ndistinguished_name = subject\nx509_extensions = ext\n[subject]\nCN = OutlookPush Reader\n[ext]\nbasicConstraints = critical,CA:false\nkeyUsage = critical,digitalSignature\nextendedKeyUsage = clientAuth\n",encoding="ascii")
            subprocess.run([openssl,"req","-x509","-newkey","rsa:2048","-nodes","-sha256","-days","365","-config",str(config),"-keyout",str(work/"client.key"),"-out",str(work/"client.crt")],check=True,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
            ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT).load_cert_chain(str(work/"client.crt"),str(work/"client.key"))
            for name in ("client.key","client.crt"):
                dest=directory/name
                fd=os.open(dest,os.O_WRONLY|os.O_CREAT|os.O_EXCL,0o600)
                created.append(dest)
                with os.fdopen(fd,"wb") as f:f.write((work/name).read_bytes())
    except Exception:
        for f in created:f.unlink(missing_ok=True)
        raise

def call(o,cert_dir,path,body=None):
    connection=PinnedConnection(o["host"],o["port"],o["serverPin"],cert_dir,timeout=310 if body else 35)
    try:
        headers={"Content-Type":"application/x-www-form-urlencoded"} if body else {}
        connection.request("POST" if body else "GET",path,body=body,headers=headers)
        response=connection.getresponse();raw=response.read(65537)
        if len(raw)>65536:raise RuntimeError("Pairing response too large.")
        data=json.loads(raw)
        if response.status!=200 or not data.get("ok"):
            error=data.get("error","request_failed")
            if not isinstance(error,str) or not re.fullmatch(r"[a-z0-9_]{1,100}",error):error="request_failed"
            raise RuntimeError(error)
        return data
    finally:connection.close()

def main():
    p=argparse.ArgumentParser(description="Read the freshly copied OutlookPush pairing info from stdin; approve locally on Windows.")
    p.add_argument("--cert-dir",type=Path,help="Private reader certificate directory (default: per-host under ~/.config/outlookpush-public)")
    a=p.parse_args()
    try:
        text=sys.stdin.read(16385)
        if len(text)>16384:raise ValueError("Pairing input too large.")
        o=parse_offer(text)
        directory=a.cert_dir or Path.home()/".config"/"outlookpush-public"/(o["host"]+"-"+str(o["port"]))
        ensure_certificate(directory)
        # Confirm the server certificate BEFORE the one-time code is transmitted.
        print("Pairing requested; approve this reader on the Windows computer.",file=sys.stderr,flush=True)
        try:
            call(o,directory,"/v1/pair",urlencode({"code":o["code"]}).encode("ascii"))
        except OSError:
            # A response can be lost after the Windows approval and atomic save.
            # Never retry the one-time request; only check the same pinned peer.
            try:call(o,directory,"/health")
            except Exception:raise RuntimeError("Pairing connection interrupted; check the Windows dialog and existing pairing state. Do not resend the same code.")
        output={"paired":True,"host":o["host"],"port":o["port"],"serverPin":o["serverPin"],"certDir":str(directory)}
        try:
            health=call(o,directory,"/health")
            output["healthVerified"]=True;output["outlookConnected"]=bool(health.get("connected"))
        except Exception:
            output["healthVerified"]=False
        print(json.dumps(output,ensure_ascii=False))
        return 0 if output["healthVerified"] else 2
    except (ValueError,TypeError,KeyError,RuntimeError,OSError,subprocess.SubprocessError) as e:
        # Error classes are safe; never echo copied offer or credentials.
        print("Pairing unsuccessful: "+(str(e) if isinstance(e,(ValueError,RuntimeError)) and len(str(e))<200 and "code=" not in str(e) else type(e).__name__),file=sys.stderr)
        return 1
if __name__=="__main__":sys.exit(main())
