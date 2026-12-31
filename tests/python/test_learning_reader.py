import hashlib
import sys
import tempfile
import unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[2]/'tools'))
from learning_reader import read_body,index_rows,unseen_rows,mark_reviewed,load_ledger,utf16_len

class LearningTests(unittest.TestCase):
    def test_complete_body_and_quote_hint(self):
        parts=['最新😀\n','-----Original Message-----\n旧邮件']
        body=''.join(parts)
        digest=hashlib.sha256(body.encode()).hexdigest()
        def fetch(route,p):
            off=p['offset'];i=0 if off==0 else 1
            if i:self.assertEqual(digest,p['sha256'])
            return {'bodyOffset':off,'bodySha256':digest,'bodyLength':utf16_len(body),'quoteStart':utf16_len(parts[0]),'bodyChunk':parts[i],'nextBodyOffset':utf16_len(parts[0]) if i==0 else None}
        result=read_body(fetch,'sent','ABC',False)
        self.assertEqual(result['body'],body)
        self.assertTrue(result['fullBody'])
        latest=read_body(fetch,'sent','ABC',True)
        self.assertEqual(latest['body'],parts[0])
        self.assertFalse(latest['fullBody'])
    def test_index_snapshot_and_ledger(self):
        rows=[{'entryId':'ABC','modifiedAt':'1','subject':'private'}, {'entryId':'DEF','modifiedAt':'2'}]
        def fetch(route,p):
            i=p['offset']
            if i:self.assertEqual(p['snapshot'],'s')
            return {'snapshotId':'s','total':2,'indexItems':[rows[i]],'nextOffset':1 if i==0 else None}
        _,actual=index_rows(fetch,'inbox',365)
        self.assertEqual(actual,rows)
        with tempfile.TemporaryDirectory() as d:
            path=Path(d)/'ledger.json'
            mark_reviewed(path,'host',1,'inbox','ABC','1','a'*64)
            self.assertNotIn('ABC',path.read_text())
            self.assertNotIn('private',path.read_text())
            self.assertEqual(unseen_rows(rows,load_ledger(path),'host',1,'inbox'),rows[1:])
            self.assertEqual(len(unseen_rows([{'entryId':'ABC','modifiedAt':'3'}],load_ledger(path),'host',1,'inbox')),1)
if __name__=='__main__':unittest.main()
