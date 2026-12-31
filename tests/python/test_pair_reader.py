import datetime as dt
import json
import sys
import tempfile
import unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[2]/'tools'))
from pair_reader import parse_offer, ensure_certificate
class PairReaderTest(unittest.TestCase):
    def offer(self):
        return dict(version=1,host='192.168.50.10',port=18765,serverPin='a'*64,code='b'*32,expiresUtc=(dt.datetime.now(dt.timezone.utc)+dt.timedelta(minutes=4)).isoformat())
    def test_pasted_info(self):
        o=self.offer()
        self.assertEqual(parse_offer('说明\n'+json.dumps(o)+'\n接入文档'),o)
    def test_invalid_and_expired(self):
        for key,bad in [('host','8.8.8.8'),('host','0.0.0.0'),('code','b'*31),('serverPin','a'*63),('port',0),('expiresUtc','2000-01-01T00:00:00+00:00')]:
            o=self.offer();o[key]=bad
            with self.assertRaises(ValueError):parse_offer(json.dumps(o))
        o=self.offer();o['unexpected']=True
        with self.assertRaises(ValueError):parse_offer(json.dumps(o))
    def test_generate_reuse_and_no_partial_overwrite(self):
        with tempfile.TemporaryDirectory() as t:
            p=Path(t)/'client';ensure_certificate(p)
            a=(p/'client.key').read_bytes();b=(p/'client.crt').read_bytes()
            ensure_certificate(p)
            self.assertEqual(a,(p/'client.key').read_bytes());self.assertEqual(b,(p/'client.crt').read_bytes())
            (p/'client.crt').unlink()
            with self.assertRaises(ValueError):ensure_certificate(p)
            self.assertEqual(a,(p/'client.key').read_bytes())
if __name__=='__main__':unittest.main()
