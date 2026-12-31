#!/usr/bin/env python3
"""Sign a release with the maintainer's local key. No upload, network or device access."""
import argparse,base64,hashlib,os,re,stat,subprocess
from pathlib import Path
ROOT=Path(__file__).resolve().parent.parent
def main():
 p=argparse.ArgumentParser()
 p.add_argument('--key',required=True,type=Path)
 p.add_argument('--version',required=True)
 p.add_argument('--exe',required=True,type=Path)
 p.add_argument('--output',required=True,type=Path)
 a=p.parse_args()
 if a.key.is_symlink() or not a.key.is_file() or stat.S_IMODE(a.key.stat().st_mode)!=0o600 or a.key.stat().st_uid!=os.getuid():
  raise SystemExit('Local signing key must be a private, owned file (mode 0600)')
 if not re.fullmatch(r'(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)',a.version) or any(int(x)>65535 for x in a.version.split('.')):
  raise SystemExit('Invalid version')
 code=(ROOT/'OutlookPush/Services/UpdateSigningPublicKey.cs').read_text()
 mod=re.search(r'Modulus="([^"]+)"',code).group(1)
 exp=re.search(r'Exponent="([^"]+)"',code).group(1)
 actual=subprocess.check_output(['openssl','rsa','-in',str(a.key),'-modulus','-noout'],stderr=subprocess.DEVNULL).decode().strip().split('=',1)[1]
 pub=subprocess.check_output(['openssl','pkey','-in',str(a.key),'-text_pub','-noout'],stderr=subprocess.DEVNULL).decode()
 exponent=int(re.search(r'Exponent:\s*(\d+)',pub,re.I).group(1))
 if base64.b64encode(bytes.fromhex(actual)).decode()!=mod or base64.b64encode(exponent.to_bytes((exponent.bit_length()+7)//8,'big')).decode()!=exp:
  raise SystemExit('Signing key does not match public edition')
 data=a.exe.read_bytes()
 if not 32768<=len(data)<=5*1024*1024: raise SystemExit('Invalid executable size')
 digest=hashlib.sha256(data).hexdigest()
 fields=f'OutlookPush-Update-v1\nversion={a.version}\nfile=OutlookPush-{a.version}.exe\nsize={len(data)}\nsha256={digest}\n'.encode('ascii')
 signature=subprocess.check_output(['openssl','dgst','-sha256','-sign',str(a.key)],input=fields,stderr=subprocess.DEVNULL)
 a.output.write_bytes(fields+b'signature='+base64.b64encode(signature)+b'\n')
 print(f'Created signed manifest for {a.version}; SHA256={digest}')
if __name__=='__main__':main()
