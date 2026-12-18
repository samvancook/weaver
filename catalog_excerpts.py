"""Protected Catalog reads and a disposable, revision-checked matching cache."""
from __future__ import annotations
import fcntl
import hashlib
import json
import os
from pathlib import Path
import re
import sqlite3
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request

CATALOG_URL = os.environ.get('BUTTON_POETRY_CATALOG_URL', 'https://button-poetry-catalog-350789123099.us-central1.run.app').rstrip('/')
CACHE_PATH = Path('/tmp/weaver-catalog-excerpts-v2.db')
CACHE_TTL = 300

class CatalogExcerptUnavailable(RuntimeError):
    pass

class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *args, **kwargs):
        raise CatalogExcerptUnavailable('Catalog reader redirect refused')

def _raw(url, headers):
    try:
        with urllib.request.build_opener(_NoRedirect).open(urllib.request.Request(url, headers=headers), timeout=30) as response:
            return response.read()
    except OSError as error:
        code = getattr(error, 'code', None)
        raise CatalogExcerptUnavailable('Catalog excerpt reader unavailable' + (f' (HTTP {code})' if code else '')) from None

def _json(url, headers):
    try:
        result = json.loads(_raw(url, headers))
        if not isinstance(result, dict): raise ValueError()
        return result
    except ValueError:
        raise CatalogExcerptUnavailable('Catalog returned an invalid object response') from None

def reader_key():
    # An existing bound crosswalk key remains supported. Hosted reads otherwise
    # use the runtime's own Google ID token, as documented by Catalog. No local
    # credentials, secret borrowing, permission grants or fallback identity.
    key = os.environ.get('CATALOG_CROSSWALK_API_KEY', '').strip()
    if key: return key
    if not os.environ.get('K_SERVICE'):
        raise CatalogExcerptUnavailable('Catalog reader credential is not configured')
    query = urllib.parse.urlencode({'audience': CATALOG_URL, 'format': 'full'})
    token = _raw('http://metadata.google.internal/computeMetadata/v1/instance/service-accounts/default/identity?' + query, {'Metadata-Flavor':'Google'}).decode().strip()
    if not token or len(token.split('.')) != 3:
        raise CatalogExcerptUnavailable('Runtime identity token is unavailable')
    return token

def get_json(path, key):
    return _json(CATALOG_URL + path, {'Authorization':'Bearer ' + key, 'Accept':'application/json'})

def current_poem_key(row):
    value = row.get('current_poem_key')
    return value.get('poem_key') if isinstance(value, dict) else value if isinstance(value, str) else None

def _valid_id(value):
    return (type(value) is int and value > 0) or (isinstance(value, str) and re.fullmatch(r'CX-\d{6}', value) is not None)

def _identity_rows(fetch, key, additions=False, expected=None):
    after = 'CX-000000' if additions else 0
    rows, seen, version, total = [], set(), expected, None
    for _ in range(1000):
        base = '/excerpts/additions?' if additions else '/excerpts/rows?fields=identity&'
        page = fetch(base + urllib.parse.urlencode({'after_id':after,'limit':5000}), key)
        page_version = (page.get('catalog_revision'), page.get('snapshot_id'))
        if not all(isinstance(v,str) and v for v in page_version) or page.get('projection') != 'identity':
            raise CatalogExcerptUnavailable('Catalog identity page has no revision/snapshot')
        if version is None: version = page_version
        if version != page_version: raise CatalogExcerptUnavailable('Catalog revision changed during refresh')
        count = page.get('total')
        if type(count) is not int or count < 0 or (total is not None and total != count):
            raise CatalogExcerptUnavailable('Catalog identity total changed')
        total = count; part = page.get('rows')
        if not isinstance(part,list): raise CatalogExcerptUnavailable('Invalid Catalog identity page')
        last = after
        for row in part:
            entry = row.get('id') if isinstance(row,dict) else None
            if not _valid_id(entry) or isinstance(entry,str) != additions or entry <= last or entry in seen:
                raise CatalogExcerptUnavailable('Catalog identity cursor repeated or reordered')
            if not re.fullmatch(r'[a-f0-9]{64}',str(row.get('excerpt_hash',''))):
                raise CatalogExcerptUnavailable('Catalog identity has no valid hash')
            seen.add(entry); last = entry; rows.append(row)
        cursor = page.get('next_after_id')
        if cursor is None: break
        if type(cursor) is not type(after) or cursor != last or cursor <= after:
            raise CatalogExcerptUnavailable('Invalid Catalog identity cursor')
        after = cursor
    else: raise CatalogExcerptUnavailable('Catalog identity pagination did not finish')
    if len(rows) != total: raise CatalogExcerptUnavailable('Incomplete Catalog identity feed')
    return rows, version

def _books(fetch, key):
    authors, after, revision = {}, 0, None
    for _ in range(1000):
        page = fetch('/books?' + urllib.parse.urlencode({'limit':500,'after':after}), key)
        if not isinstance(page.get('catalog_revision'),str) or not page['catalog_revision']:
            raise CatalogExcerptUnavailable('Catalog books have no revision')
        if revision is not None and revision != page['catalog_revision']:
            raise CatalogExcerptUnavailable('Catalog books changed during refresh')
        revision = page['catalog_revision']; rows = page.get('books')
        if not isinstance(rows,list): raise CatalogExcerptUnavailable('Invalid Catalog book metadata')
        last = after
        for row in rows:
            book_id = row.get('book_id')
            if type(book_id) is not int or book_id <= last: raise CatalogExcerptUnavailable('Invalid Catalog book cursor')
            last = book_id
            title = ' '.join(str(row.get('title') or '').casefold().split())
            author = str(row.get('author') or '').strip()
            if title and author: authors.setdefault(title,set()).add(author)
        if 'next_after' not in page: raise CatalogExcerptUnavailable('Missing Catalog book cursor')
        cursor = page['next_after']
        if cursor is None: return authors
        if type(cursor) is not int or cursor != last or cursor <= after: raise CatalogExcerptUnavailable('Invalid Catalog book cursor')
        after = cursor
    raise CatalogExcerptUnavailable('Catalog books did not finish')

def _credit(row, authors):
    current = row.get('current_poem_key')
    if not isinstance(current,dict) or current.get('status') != 'active' or not current.get('title'):
        return {'author':'','book_title':'','poem_title':'','creditStatus':'unverified'}
    book = str(current.get('book_title') or '').strip()
    performer = str(current.get('performer') or '').strip()
    names = authors.get(' '.join(book.casefold().split()),set())
    author = performer or (next(iter(names)) if len(names)==1 else '')
    return {'author':author,'book_title':'' if performer else book,'poem_title':current['title'],
            'creditStatus':'verified_catalog_key' if author else 'unverified'}

def _addition(identity, fetch, key, bundles):
    poem_key = current_poem_key(identity)
    if not poem_key: raise CatalogExcerptUnavailable('Catalog addition has no readable poem identity')
    if poem_key not in bundles:
        bundles[poem_key] = fetch('/excerpts/by-poem-key/' + urllib.parse.quote(poem_key,safe='') + '?page=1&limit=500', key)
    bundle = bundles[poem_key]
    matches = [r for r in bundle.get('catalog_added_excerpts',[]) if r.get('catalog_excerpt_id') == identity['id']]
    if len(matches)!=1 or matches[0].get('excerpt_hash') != identity['excerpt_hash'] or not isinstance(matches[0].get('excerpt_text'),str):
        raise CatalogExcerptUnavailable('Catalog addition text/version could not be verified')
    return {**matches[0],**identity,'current_poem_key':bundle.get('poem')}

def resolve_entry(entry_id, *, fetch=get_json, key=None):
    if isinstance(entry_id,str) and re.fullmatch(r'[1-9]\d*',entry_id): entry_id = int(entry_id)
    if not _valid_id(entry_id): raise ValueError('A stable Catalog entryId is required')
    key = key or reader_key(); seen = set()
    header = fetch('/excerpts/rows?fields=identity&after_id=0&limit=1',key)
    version = (header.get('catalog_revision'),header.get('snapshot_id'))
    if not all(isinstance(v,str) and v for v in version): raise CatalogExcerptUnavailable('Catalog entry has no source revision')
    for _ in range(8):
        if entry_id in seen: raise CatalogExcerptUnavailable('Catalog duplicate redirect cycle')
        seen.add(entry_id)
        if isinstance(entry_id,str):
            identities, _ = _identity_rows(fetch,key,additions=True,expected=version)
            matches = [r for r in identities if r['id']==entry_id]
            if len(matches)!=1: raise CatalogExcerptUnavailable('Catalog addition is unavailable')
            row = _addition(matches[0],fetch,key,{})
        else: row = fetch('/excerpts/' + str(entry_id),key)
        if row.get('id') != entry_id: raise CatalogExcerptUnavailable('Catalog entry identity changed')
        target = row.get('duplicate_of_entry_id')
        if target is not None:
            if not _valid_id(target): raise CatalogExcerptUnavailable('Invalid Catalog duplicate redirect')
            entry_id = target; continue
        if row.get('is_clean_excerpt') is not True: raise CatalogExcerptUnavailable('Catalog entry is held as non-excerpt content')
        if not isinstance(row.get('excerpt_text'),str) or not re.fullmatch(r'[a-f0-9]{64}',str(row.get('excerpt_hash',''))):
            raise CatalogExcerptUnavailable('Catalog entry has no text/version')
        authors = _books(fetch,key) if current_poem_key(row) else {}
        final = fetch('/excerpts/rows?fields=identity&after_id=0&limit=1',key)
        if (final.get('catalog_revision'),final.get('snapshot_id')) != version: raise CatalogExcerptUnavailable('Catalog changed during entry read')
        return {**row,**_credit(row,authors),'catalogRevision':version[0],'snapshotId':version[1]}
    raise CatalogExcerptUnavailable('Catalog duplicate redirect exceeds eight entries')

def cache_manifest(path=CACHE_PATH):
    try:
        with sqlite3.connect(path.resolve().as_uri()+'?mode=ro',uri=True) as c:
            return json.loads(c.execute('SELECT payload FROM catalog_cache_manifest').fetchone()[0])
    except (OSError,sqlite3.Error,TypeError,ValueError): return None

def refresh_cache(path=CACHE_PATH, *, fetch=get_json, key=None, now=None):
    now = time.time() if now is None else now
    with open(str(path)+'.lock','a') as lock:
        fcntl.flock(lock,fcntl.LOCK_EX)
        prior = cache_manifest(path)
        if prior and prior.get('catalogUrl')==CATALOG_URL and 0<=now-prior.get('fetchedAt',0)<CACHE_TTL: return prior
        key = key or reader_key()
        identities, version = _identity_rows(fetch,key)
        additions, _ = _identity_rows(fetch,key,additions=True,expected=version)
        expected = {r['id']:r for r in identities}; rows, after = [], 0
        for _ in range(1000):
            page = fetch('/excerpts/rows?' + urllib.parse.urlencode({'after_id':after,'limit':5000}),key)
            part = page.get('excerpts')
            if not isinstance(part,list): raise CatalogExcerptUnavailable('Invalid Catalog text page')
            last = after
            for row in part:
                entry = row.get('id') if isinstance(row,dict) else None
                identity = expected.get(entry) if type(entry) is int else None
                if type(entry) is not int or entry<=last or identity is None: raise CatalogExcerptUnavailable('Catalog text cursor repeated or changed')
                if not isinstance(row.get('excerpt_text'),str) or row.get('excerpt_hash')!=identity['excerpt_hash'] or current_poem_key(row)!=current_poem_key(identity) or any(row.get(k)!=identity.get(k) for k in ['is_clean_excerpt','cleanup_kind','duplicate_of_entry_id']):
                    raise CatalogExcerptUnavailable('Catalog text and identity versions disagree')
                rows.append(row); last = entry
            cursor = page.get('next_after_id')
            if cursor is None: break
            if type(cursor) is not int or cursor!=last or cursor<=after: raise CatalogExcerptUnavailable('Invalid Catalog text cursor')
            after = cursor
        else: raise CatalogExcerptUnavailable('Catalog text pagination did not finish')
        if len(rows)!=len(identities): raise CatalogExcerptUnavailable('Incomplete Catalog text feed')
        bundles = {}
        rows.extend(_addition(r,fetch,key,bundles) for r in additions)
        authors = _books(fetch,key)
        # Re-read the revision headers after the text/credit reads. Per-entry
        # hashes above also protect against correction/cleanup drift.
        head = fetch('/excerpts/rows?fields=identity&after_id=0&limit=1',key)
        add_head = fetch('/excerpts/additions?after_id=CX-000000&limit=1',key)
        for page,total in [(head,len(identities)),(add_head,len(additions))]:
            if (page.get('catalog_revision'),page.get('snapshot_id'))!=version or page.get('total')!=total:
                raise CatalogExcerptUnavailable('Catalog revision changed before cache commit')
        digest = hashlib.sha256(json.dumps({'rows':rows,'revision':version,'bookCredits':{k:sorted(v) for k,v in authors.items()}},sort_keys=True,separators=(',',':'),ensure_ascii=False).encode()).hexdigest()
        manifest = {'backend':'catalog_cache','catalogUrl':CATALOG_URL,'fetchedAt':now,'catalogRevision':version[0],
                    'snapshotId':version[1],'rowsetSha256':digest,'operationalRows':len(identities),'catalogAddedRows':len(additions),
                    'cleanRows':sum(r.get('is_clean_excerpt') is True and not r.get('duplicate_of_entry_id') for r in rows)}
        from excerpt_library import normalize_lookup_text
        fd,name = tempfile.mkstemp(prefix=path.name+'.',dir=path.parent); os.close(fd)
        try:
            with sqlite3.connect(name) as c:
                c.executescript('CREATE TABLE excerpt_entries (id INTEGER PRIMARY KEY, source_row_number TEXT, external_id TEXT, author TEXT, normalized_author TEXT, book_title TEXT, normalized_book_title TEXT, poem_title TEXT, excerpt_text TEXT, normalized_excerpt TEXT, excerpt_hash TEXT, word_count INTEGER, character_count INTEGER, metadata_json TEXT); CREATE INDEX excerpt_hash_idx ON excerpt_entries(excerpt_hash); CREATE TABLE catalog_cache_manifest(payload TEXT);')
                for ordinal,row in enumerate(rows,1):
                    if row.get('is_clean_excerpt') is not True or row.get('duplicate_of_entry_id'): continue
                    credit = _credit(row,authors); content = row['excerpt_text']; normalized = normalize_lookup_text(content)
                    metadata = json.dumps({'catalogEntryId':row['id'],'catalogExcerptHash':row['excerpt_hash'],'poemKey':current_poem_key(row),
                                           'creditStatus':credit['creditStatus'],'libraryBackend':'catalog_cache','sourceVersion':digest})
                    c.execute('INSERT INTO excerpt_entries VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)',(ordinal,str(row['id']),row.get('external_id') or '',credit['author'],normalize_lookup_text(credit['author']),credit['book_title'],normalize_lookup_text(credit['book_title']),credit['poem_title'],content,normalized,hashlib.sha256(normalized.encode()).hexdigest(),row.get('word_count') or len(content.split()),len(content),metadata))
                c.execute('INSERT INTO catalog_cache_manifest VALUES (?)',(json.dumps(manifest),))
            os.replace(name,path)
        finally:
            if os.path.exists(name): os.unlink(name)
        return manifest

def connect_catalog_cache():
    refresh_cache()
    c=sqlite3.connect(CACHE_PATH.resolve().as_uri()+'?mode=ro',uri=True); c.row_factory=sqlite3.Row
    return c
