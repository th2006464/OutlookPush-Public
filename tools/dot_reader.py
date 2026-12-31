"""Paired Outlook query client, with separately authorized reply preview/submission."""
import argparse
import hashlib
import hmac
import http.client
import json
import re
import ssl
import sys
from pathlib import Path
from urllib.parse import urlencode
class PinnedConnection(http.client.HTTPSConnection):
    def __init__(self, host, port, fingerprint, cert_dir, timeout=35):
        if not re.fullmatch(r"[0-9a-fA-F]{64}", fingerprint):
            raise ValueError("Expected server SHA-256 certificate fingerprint")
        self.fingerprint = fingerprint.lower()
        context = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
        # Exact certificate pin checked before any HTTP data is sent.
        context.check_hostname = False
        context.verify_mode = ssl.CERT_NONE
        context.minimum_version = ssl.TLSVersion.TLSv1_2
        context.maximum_version = ssl.TLSVersion.TLSv1_2
        context.load_cert_chain(str(cert_dir/"client.crt"), str(cert_dir/"client.key"))
        super().__init__(host, port, timeout=timeout, context=context)
    def connect(self):
        super().connect()
        actual = hashlib.sha256(self.sock.getpeercert(binary_form=True)).hexdigest()
        if not hmac.compare_digest(actual, self.fingerprint):
            self.close()
            raise ssl.SSLError("Server certificate fingerprint mismatch; request not sent")
def main():
    p=argparse.ArgumentParser(description="Paired Outlook interface")
    p.add_argument("--server-pin",required=True)
    p.add_argument("--cert-dir",type=Path,default=Path.home()/".config/outlookpush-public")
    p.add_argument("--host",required=True)
    p.add_argument("--port",type=int,default=18765)
    mode=p.add_mutually_exclusive_group(required=True)
    mode.add_argument("--folder",choices=["inbox","sent"])
    mode.add_argument("--health",action="store_true")
    mode.add_argument("--push-status",action="store_true")
    mode.add_argument("--set-push",choices=["true","false"],help="Only after user asks to set PushPlus delivery explicitly")
    mode.add_argument("--prepare-reply",metavar="INBOX_ENTRY_ID")
    mode.add_argument("--send-reply",metavar="DRAFT_ID")
    mode.add_argument("--prepare-new",action="store_true")
    mode.add_argument("--send-new",metavar="DRAFT_ID")
    p.add_argument("--to",help="Semicolon-separated exact SMTP addresses for new mail")
    p.add_argument("--cc",help="Semicolon-separated exact SMTP addresses for new mail")
    p.add_argument("--subject",help="Subject for new mail")
    p.add_argument("--reply-file",help="UTF-8 new reply text; use - to read stdin")
    p.add_argument("--reply-mode",choices=["all","single"],help="v1.0.9+: native ReplyAll by default, or single original Reply-To")
    p.add_argument("--quote-mode",choices=["signature_only","native"],help="Default signature only; native retains original quote when expressly needed")
    p.add_argument("--confirm-approved",action="store_true",help="Only after the user approves the exact returned draft and recipients")
    p.add_argument("--days",type=int,default=30)
    p.add_argument("--limit",type=int,default=20)
    p.add_argument("--offset",type=int,default=0)
    p.add_argument("--query",default="")
    p.add_argument("--body",action="store_true")
    a=p.parse_args()
    method="GET"; request_body=None; headers={}
    if not a.prepare_new and any(x is not None for x in (a.to,a.cc,a.subject)):
        p.error("Recipient and subject options are only for --prepare-new")
    if a.push_status or a.set_push is not None:
        if a.reply_file is not None or a.confirm_approved or a.reply_mode is not None or a.quote_mode is not None:
            p.error("Mail send options are not allowed for push management")
        path="/v1/push"
        if a.set_push is not None:
            method="POST";request_body=("enabled="+a.set_push).encode("ascii")
    elif a.prepare_new:
        if not a.to or not a.subject or a.reply_file is None or a.confirm_approved or a.reply_mode is not None or a.quote_mode is not None:
            p.error("Use --to, --subject, optional --cc and --reply-file to preview new mail")
        if a.reply_file=="-":body=sys.stdin.read(12001)
        else:
            with open(a.reply_file,encoding="utf-8") as file:body=file.read(12001)
        if len(body)>12000 or not body.strip():p.error("Text must contain 1-12000 characters")
        path="/v1/compose/prepare"; method="POST"
        request_body=urlencode({"to":a.to,"cc":a.cc or "","subject":a.subject,"body":body}).encode("ascii")
    elif a.send_new:
        if not a.confirm_approved or a.reply_file is not None or a.reply_mode is not None or a.quote_mode is not None:
            p.error("Submit only an explicitly approved new-mail preview ID with --confirm-approved")
        path="/v1/compose/send"; method="POST"
        request_body=urlencode({"draftId":a.send_new}).encode("ascii")
    elif a.prepare_reply:
        if a.reply_file is None or a.confirm_approved:p.error("Use --reply-file for a preview only")
        if a.reply_file=="-":
            body=sys.stdin.read(12001)
        else:
            with open(a.reply_file,encoding="utf-8") as file:body=file.read(12001)
        if len(body)>12000 or not body.strip():p.error("Reply text must contain 1-12000 characters")
        path="/v1/reply/prepare"; method="POST"
        fields={"entryId":a.prepare_reply,"body":body}
        if a.reply_mode is not None:fields["replyMode"]=a.reply_mode
        if a.quote_mode is not None:fields["quoteMode"]=a.quote_mode
        request_body=urlencode(fields).encode("ascii")
    elif a.send_reply:
        if not a.confirm_approved or a.reply_file is not None or a.reply_mode is not None or a.quote_mode is not None:p.error("Submit only an explicitly approved preview ID with --confirm-approved")
        path="/v1/reply/send"; method="POST"
        request_body=urlencode({"draftId":a.send_reply}).encode("ascii")
    else:
        if a.reply_file is not None or a.confirm_approved or a.reply_mode is not None or a.quote_mode is not None:p.error("Reply options require a reply mode")
        path="/health" if a.health else "/v1/mail?"+urlencode({"folder":a.folder,"days":a.days,"limit":a.limit,"offset":a.offset,"q":a.query,"body":int(a.body)})
    if method=="POST":headers={"Content-Type":"application/x-www-form-urlencoded"}
    connection=PinnedConnection(a.host,a.port,a.server_pin,a.cert_dir)
    try:
        connection.request(method,path,body=request_body,headers=headers)
        response=connection.getresponse()
        raw=response.read(2*1024*1024+1)
        if len(raw)>2*1024*1024:raise ValueError("Response size exceeded limit")
        result=json.loads(raw)
        if response.status!=200 or not result.get("ok"):
            error=str(result.get("error","HTTP "+str(response.status)))
            diagnostic=result.get("diagnostic")
            if isinstance(diagnostic,str) and re.fullmatch(r"[a-z0-9_]{1,100}",diagnostic):error+=" ("+diagnostic+")"
            raise RuntimeError("Request unavailable: "+error)
        print(json.dumps(result,ensure_ascii=False))
    finally:
        connection.close()
if __name__=="__main__":main()
