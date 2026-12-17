import json
from pathlib import Path
import sqlite3
import tempfile
import unittest
from unittest.mock import patch
from catalog_excerpts import refresh_cache, resolve_entry, cache_manifest, CatalogExcerptUnavailable
from excerpt_library import find_library_excerpt_match
from excerpt_library_text import lookup_library_excerpt


def row(i, **extra):
    return {'id': i, 'excerpt_text': 'Strong words carried through the storm', 'excerpt_hash': 'a'*64,
            'author': 'A Poet', 'poem_title': 'Storm', 'book_title': 'Weather',
            'is_clean_excerpt': True, 'current_poem_key': {'poem_key': 'BPP-00002', 'redirected_from': ['BPP-00001']}, **extra}

class ReaderTest(unittest.TestCase):
    def test_cache_retains_stable_receipt_and_excludes_held_or_duplicate_rows(self):
        rows=[row(1, is_clean_excerpt=False, duplicate_of_entry_id=2), row(2), row(3,is_clean_excerpt=False)]
        summary={'excerpts':3,'snapshot':{'snapshot_id':'test-v1'}}
        def fetch(path,key):
            self.assertEqual(key,'test-key')
            return summary if path=='/excerpts' else {'excerpts':rows,'next_after_id':None}
        with tempfile.TemporaryDirectory() as td:
            path=Path(td)/'cache.db';receipt=refresh_cache(path,fetch=fetch,key='test-key',now=1000)
            self.assertEqual((receipt['operationalRows'],receipt['cleanRows']),(3,1))
            with sqlite3.connect(path) as c:
                c.row_factory=sqlite3.Row
                match=find_library_excerpt_match(c,'Strong words carried through the storm')
                self.assertEqual(match['catalogEntryId'],2)
                self.assertIsNone(match['sourceRow'])
                self.assertEqual(match['poemKey'],'BPP-00002')
                self.assertEqual(match['catalogExcerptHash'],'a'*64)
                self.assertEqual(match['sourceVersion'],receipt['rowsetSha256'])
            with patch('catalog_excerpts.reader_key', side_effect=AssertionError('fresh cache must not need credentials')):
                self.assertEqual(refresh_cache(path,now=1001),receipt)
            def broken(path,key):raise CatalogExcerptUnavailable('offline')
            with self.assertRaises(CatalogExcerptUnavailable):refresh_cache(path,fetch=broken,key='test-key',now=1400)
            self.assertEqual(cache_manifest(path),receipt) # retained for diagnostics, not served as fresh

    def test_partial_or_changed_pages_cannot_replace_a_cache(self):
        for case in ['repeat','missing','changed','invalid_hash']:
            with self.subTest(case=case), tempfile.TemporaryDirectory() as td:
                path=Path(td)/'cache.db';calls=[]
                def fetch(url,key):
                    calls.append(url)
                    if url=='/excerpts':return {'excerpts':2 if case=='missing' else 1,'snapshot':len(calls) if case=='changed' else 1}
                    return {'excerpts':[row(1,excerpt_hash='bad') if case=='invalid_hash' else row(1)],'next_after_id':1 if case=='repeat' else None}
                with self.assertRaises(CatalogExcerptUnavailable):refresh_cache(path,fetch=fetch,key='test-key',now=1000)
                self.assertFalse(path.exists())

    def test_duplicate_resolution_follows_survivor_and_holds_cycles_and_nonexcerpts(self):
        rows={1:row(1,is_clean_excerpt=False,duplicate_of_entry_id=2),2:row(2)}
        fetch=lambda p,k:rows[int(p.rsplit('/',1)[1])]
        self.assertEqual(resolve_entry(1,fetch=fetch,key='test-key')['id'],2)
        rows[2]['duplicate_of_entry_id']=1
        with self.assertRaisesRegex(CatalogExcerptUnavailable,'cycle'):resolve_entry(1,fetch=fetch,key='test-key')
        rows[2]=row(2,is_clean_excerpt=False)
        with self.assertRaises(CatalogExcerptUnavailable):resolve_entry(2,fetch=fetch,key='test-key')

    def test_legacy_source_row_is_never_a_catalog_id(self):
        with patch('excerpt_library_text.resolve_entry',side_effect=AssertionError('must not query')):
            self.assertFalse(lookup_library_excerpt(None)['ok'])
            self.assertFalse(lookup_library_excerpt(True)['ok'])

if __name__=='__main__':unittest.main()
