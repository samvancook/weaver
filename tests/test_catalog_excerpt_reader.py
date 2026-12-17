from pathlib import Path
import sqlite3
import tempfile
import unittest
from unittest.mock import patch
from urllib.parse import urlparse, parse_qs
from catalog_excerpts import refresh_cache, resolve_entry, cache_manifest, CatalogExcerptUnavailable, reader_key
from excerpt_library import find_library_excerpt_match
from excerpt_library_text import lookup_library_excerpt


def row(i, **extra):
    return {'id':i,'excerpt_text':'Strong words carried through the storm','excerpt_hash':'a'*64,
            'author':'Legacy wrong author','poem_title':'Legacy wrong title','book_title':'Legacy wrong book',
            'is_clean_excerpt':True,'current_poem_key':{'poem_key':'BPP-00002','status':'active','title':'Storm','book_title':'Weather','redirected_from':['BPP-00001']},**extra}

def fixture(rows, additions=None, case=None):
    additions=additions or []
    def fetch(path,key):
        url=urlparse(path);q=parse_qs(url.query)
        if url.path=='/books':
            return {'catalog_revision':'rev-1','books':[{'book_id':1,'title':'Weather','author':'Verified Poet'}],'next_after':None}
        if url.path=='/excerpts/additions' or q.get('fields')==['identity']:
            adds=url.path.endswith('additions');source=additions if adds else rows
            after=q.get('after_id',['CX-000000' if adds else '0'])[0];after=after if adds else int(after);limit=int(q.get('limit',[5000])[0])
            remaining=[r for r in source if r['id']>after];part=remaining[:limit];identity=[]
            for r in part:
                k=r.get('current_poem_key');k=k.get('poem_key') if isinstance(k,dict) else k
                identity.append({**{field:r.get(field) for field in ['id','excerpt_hash','is_clean_excerpt','cleanup_kind','duplicate_of_entry_id']},'current_poem_key':k})
            return {'projection':'identity','catalog_revision':'changed' if case=='changed' and adds else 'rev-1','snapshot_id':'snapshot-1','total':len(source)+(1 if case=='missing' and not adds else 0),'rows':identity,'next_after_id':part[-1]['id'] if len(remaining)>len(part) else None}
        if url.path=='/excerpts/rows':
            after=int(q.get('after_id',[0])[0]);part=[r for r in rows if r['id']>after]
            if case=='repeat':part=rows[:1]
            if case=='text_version':part=[{**r,'excerpt_hash':'b'*64} for r in part]
            return {'excerpts':part,'next_after_id':1 if case=='repeat' else None}
        if url.path.startswith('/excerpts/by-poem-key/'):
            return {'poem':{'poem_key':'BPP-00002','status':'active','title':'Storm','book_title':'Weather'},'catalog_added_excerpts':[{'catalog_excerpt_id':r['id'],'excerpt_text':'A newly added excerpt','excerpt_hash':r['excerpt_hash']} for r in additions]}
        if url.path.startswith('/excerpts/'):
            return next(r for r in rows if r['id']==int(url.path.rsplit('/',1)[1]))
        raise AssertionError(path)
    return fetch

class ReaderTest(unittest.TestCase):
    def test_cache_preserves_stable_identity_and_corrected_credit_not_legacy_labels(self):
        rows=[row(1,is_clean_excerpt=False,duplicate_of_entry_id=2),row(2),row(3,is_clean_excerpt=False)]
        with tempfile.TemporaryDirectory() as td:
            path=Path(td)/'cache.db';receipt=refresh_cache(path,fetch=fixture(rows),key='test-key',now=1000)
            self.assertEqual((receipt['operationalRows'],receipt['cleanRows']),(3,1));self.assertEqual(receipt['catalogRevision'],'rev-1')
            with sqlite3.connect(path) as c:
                c.row_factory=sqlite3.Row;match=find_library_excerpt_match(c,'Strong words carried through the storm')
                self.assertEqual(match['catalogEntryId'],2);self.assertIsNone(match['sourceRow']);self.assertEqual(match['poemKey'],'BPP-00002')
                self.assertEqual((match['author'],match['poemTitle'],match['bookTitle']),('Verified Poet','Storm','Weather'))
                self.assertEqual(match['catalogExcerptHash'],'a'*64);self.assertEqual(match['sourceVersion'],receipt['rowsetSha256'])
            with patch('catalog_excerpts.reader_key',side_effect=AssertionError('fresh cache must not need credentials')):
                self.assertEqual(refresh_cache(path,now=1001),receipt)
            def broken(path,key):raise CatalogExcerptUnavailable('offline')
            with self.assertRaises(CatalogExcerptUnavailable):refresh_cache(path,fetch=broken,key='test-key',now=1400)
            self.assertEqual(cache_manifest(path),receipt)

    def test_partial_changed_or_inconsistent_pages_never_replace_cache(self):
        for case in ['repeat','missing','changed','invalid_hash','text_version']:
            with self.subTest(case=case),tempfile.TemporaryDirectory() as td:
                path=Path(td)/'cache.db';rows=[row(1,excerpt_hash='bad') if case=='invalid_hash' else row(1)]
                with self.assertRaises(CatalogExcerptUnavailable):refresh_cache(path,fetch=fixture(rows,case=case),key='test-key',now=1000)
                self.assertFalse(path.exists())

    def test_duplicate_resolution_follows_survivor_and_holds_cycles_or_nonexcerpts(self):
        rows=[row(1,is_clean_excerpt=False,duplicate_of_entry_id=2),row(2)];fetch=fixture(rows)
        self.assertEqual(resolve_entry(1,fetch=fetch,key='test-key')['id'],2)
        rows[1]['duplicate_of_entry_id']=1
        with self.assertRaisesRegex(CatalogExcerptUnavailable,'cycle'):resolve_entry(1,fetch=fetch,key='test-key')
        rows[1]=row(2,is_clean_excerpt=False)
        with self.assertRaises(CatalogExcerptUnavailable):resolve_entry(2,fetch=fetch,key='test-key')

    def test_catalog_additions_are_version_checked_and_readable_by_stable_cx_id(self):
        additions=[row('CX-000001',excerpt_hash='c'*64)];fetch=fixture([row(1)],additions)
        with tempfile.TemporaryDirectory() as td:
            path=Path(td)/'cache.db';receipt=refresh_cache(path,fetch=fetch,key='test-key',now=1000)
            self.assertEqual(receipt['catalogAddedRows'],1)
            with sqlite3.connect(path) as c:
                c.row_factory=sqlite3.Row;match=find_library_excerpt_match(c,'A newly added excerpt')
                self.assertEqual(match['catalogEntryId'],'CX-000001');self.assertEqual(match['catalogExcerptHash'],'c'*64)
        self.assertEqual(resolve_entry('CX-000001',fetch=fetch,key='test-key')['author'],'Verified Poet')

    def test_unkeyed_credit_is_unverified_and_legacy_names_are_never_published(self):
        result=resolve_entry(1,fetch=fixture([row(1,current_poem_key=None)]),key='test-key')
        self.assertEqual(result['author'],'');self.assertEqual(result['poem_title'],'');self.assertEqual(result['creditStatus'],'unverified')

    def test_runtime_auth_uses_own_id_token_with_catalog_audience(self):
        with patch.dict('os.environ',{'K_SERVICE':'weaver','CATALOG_CROSSWALK_API_KEY':''}),patch('catalog_excerpts._raw',return_value=b'header.payload.signature') as raw:
            self.assertEqual(reader_key(),'header.payload.signature')
            url,headers=raw.call_args.args;self.assertEqual(headers,{'Metadata-Flavor':'Google'});self.assertIn('/identity?',url)
            self.assertIn('audience=',url);self.assertNotIn('secretmanager',url)

    def test_legacy_source_row_is_never_a_catalog_id(self):
        with patch('excerpt_library_text.resolve_entry',side_effect=AssertionError('must not query')):
            self.assertFalse(lookup_library_excerpt(None)['ok']);self.assertFalse(lookup_library_excerpt(True)['ok'])

if __name__=='__main__':unittest.main()
