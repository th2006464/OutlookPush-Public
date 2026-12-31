"""Read-only AI learning workflow. No mail body, subject, or address is persisted."""
import argparse, hashlib, json, os, re, tempfile
from pathlib import Path
from urllib.parse import urlencode
from dot_reader import PinnedConnection

def request(args, route, params):
    c= PinnedConnection(args.host,args.port,args.server_pin,args.cert_dir)
    try:
        c.request('GET',route+'?'+urlencode(params))
        r=c.getresponse();raw=r.read(2*1024*1024+1)
        if len(raw)>2*1024*1024:raise RuntimeError('response_limit')
        d=json.loads(raw)
        if r.status!=200 or not d.get('ok'):raise RuntimeError(d.get('error','read_failed'))
        return d
    finally:c.close()

def utf16_len(s):return len(s.encode('utf-16-le'))//2
def utf16_prefix(s,n):
    return s.encode('utf-16-le')[:n*2].decode('utf-16-le')

def read_body(fetch,folder,entry,latest_only=False):
    offset=0;expected=None;parts=[];meta=None;total=None;quote=None
    for _ in range(1000):
        p={'folder':folder,'entryId':entry,'limit':12000,'offset':offset}
        if expected:p['sha256']=expected
        d=fetch('/v1/mail-body',p)
        if d.get('bodyOffset')!=offset:raise RuntimeError('body_offset_drift')
        h=d.get('bodySha256','')
        if not re.fullmatch('[0-9a-f]{64}',h):raise RuntimeError('body_hash_invalid')
        if expected is None:expected=h;total=d['bodyLength'];quote=d.get('quoteStart');meta=d.get('items',[])
        if h!=expected or d['bodyLength']!=total or d.get('quoteStart')!=quote:raise RuntimeError('body_changed_restart')
        part=d['bodyChunk'];end=offset+utf16_len(part)
        if end>total:raise RuntimeError('body_length_invalid')
        if latest_only and quote is not None and 0<=quote<=end:
            parts.append(utf16_prefix(part,max(0,quote-offset)))
            return {'items':meta,'body':''.join(parts),'bodySha256':expected,'bodyLength':total,'quoteStart':quote,'fullBody':False,'quoteOmitted':True}
        parts.append(part)
        nxt=d.get('nextBodyOffset')
        if nxt is None:
            body=''.join(parts)
            if end!=total or hashlib.sha256(body.encode('utf-8')).hexdigest()!=expected:raise RuntimeError('body_integrity_failed')
            return {'items':meta,'body':body,'bodySha256':expected,'bodyLength':total,'quoteStart':quote,'fullBody':True,'quoteOmitted':False}
        if nxt!=end or nxt<=offset:raise RuntimeError('body_pagination_invalid')
        offset=nxt
    raise RuntimeError('body_chunk_budget_exceeded')

def index_rows(fetch,folder,days):
    snapshot=None;offset=0;seen=set();summary=None;rows=[]
    while True:
        params={'folder':folder,'days':days,'limit':250,'offset':offset}
        if snapshot:params['snapshot']=snapshot
        d=fetch('/v1/mail-index',params)
        if snapshot is None:
            snapshot=d.get('snapshotId')
            if not snapshot:raise RuntimeError('snapshot_missing')
            summary={k:d.get(k) for k in ('total','oldest','newest','scope','skipped','nonMail','duplicates')}
        if snapshot!=d.get('snapshotId') or d.get('total')!=summary['total']:raise RuntimeError('snapshot_drift')
        for row in d.get('indexItems',[]):
            key=row['entryId'].upper()
            if key in seen:raise RuntimeError('duplicate_index_id')
            seen.add(key);rows.append(row)
        nxt=d.get('nextOffset')
        if nxt is None:
            if len(rows)!=summary['total']:raise RuntimeError('index_count_mismatch')
            return summary,rows
        if nxt!=len(rows) or nxt<=offset:raise RuntimeError('index_pagination_invalid')
        offset=nxt

def ledger_key(host,port,folder,entry):
    return hashlib.sha256(f'{host}:{port}|{folder}|{entry.upper()}'.encode()).hexdigest()

def load_ledger(path):
    if not path.exists():return {}
    value=json.loads(path.read_text(encoding='utf-8'))
    if not isinstance(value,dict):raise RuntimeError('invalid_learning_ledger')
    return value

def unseen_rows(rows,ledger,host,port,folder):
    return [r for r in rows if not r.get('modifiedAt') or ledger.get(ledger_key(host,port,folder,r['entryId']),{}).get('modifiedAt')!=r['modifiedAt']]

def mark_reviewed(path,host,port,folder,entry,modified,body_hash):
    if not re.fullmatch('[0-9a-fA-F]{1,1024}',entry) or not modified or not re.fullmatch('[0-9a-f]{64}',body_hash):
        raise ValueError('require exact indexed entryId, modification time, and body hash')
    value=load_ledger(path);value[ledger_key(host,port,folder,entry)]={'modifiedAt':modified,'bodySha256':body_hash}
    path.parent.mkdir(mode=0o700,parents=True,exist_ok=True)
    fd,tmp=tempfile.mkstemp(prefix='.learning-',dir=path.parent)
    try:
        with os.fdopen(fd,'w',encoding='utf-8') as f:json.dump(value,f,separators=(',',':'));f.flush();os.fsync(f.fileno())
        os.replace(tmp,path)
    finally:
        if os.path.exists(tmp):os.unlink(tmp)

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--host',required=True);p.add_argument('--port',type=int,default=18765)
    p.add_argument('--server-pin',required=True);p.add_argument('--cert-dir',type=Path,default=Path.home()/'.config/outlookpush-public')
    p.add_argument('--folder',choices=['inbox','sent'],required=True);p.add_argument('--days',type=int,default=3650)
    p.add_argument('--ledger',type=Path,default=None);p.add_argument('--output-limit',type=int,default=100)
    p.add_argument('--entry-id');p.add_argument('--modified-at');p.add_argument('--sha256');p.add_argument('--latest-only',action='store_true');p.add_argument('--oldest-first',action='store_true')
    group=p.add_mutually_exclusive_group(required=True)
    for mode in ('stats','index','body','mark-reviewed'):group.add_argument('--'+mode,action='store_true')
    args=p.parse_args();ledger=args.ledger or args.cert_dir/'learning-index.json'
    if not 1<=args.days<=3650 or not 1<=args.output_limit<=250:p.error('days 1–3650; output-limit 1–250')
    fetch=lambda route,params:request(args,route,params)
    if args.stats:result=fetch('/v1/mail-stats',{'folder':args.folder,'days':args.days})
    elif args.index:
        summary,rows=index_rows(fetch,args.folder,args.days)
        pending=unseen_rows(rows,load_ledger(ledger),args.host,args.port,args.folder)
        if args.oldest_first:pending.reverse()
        result={'summary':summary,'pendingCount':len(pending),'shown':len(pending[:args.output_limit]),'pending':pending[:args.output_limit]}
    elif args.body:
        if not args.entry_id:p.error('--entry-id required')
        result=read_body(fetch,args.folder,args.entry_id,args.latest_only)
    else:
        if not all((args.entry_id,args.modified_at,args.sha256)):p.error('--entry-id, --modified-at, --sha256 required; mark only after actual review')
        mark_reviewed(ledger,args.host,args.port,args.folder,args.entry_id,args.modified_at,args.sha256)
        result={'reviewed':True}
    print(json.dumps(result,ensure_ascii=False))
if __name__=='__main__':main()
