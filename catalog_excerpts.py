"""Catalog-owned excerpts: protected reader and disposable hosted matching cache.

No approved-source writes or baked-database fallback. The cache preserves stable
Catalog IDs; legacy spreadsheet row numbers are never reinterpreted as IDs.
"""
from __future__ import annotations
import base64
import fcntl
import hashlib
import json
import os
from pathlib import Path
import sqlite3
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request

CATALOG_URL = os.environ.get('BUTTON_POETRY_CATALOG_URL', 'https://button-poetry-catalog-350789123099.us-central1.run.app').rstrip('/')
CACHE_PATH = Path('/tmp/weaver-catalog-excerpts-v1.db')
CACHE_TTL = 300
SECRET = 'projects/button-poetry-catalog/secrets/catalog-crosswalk-api-key/versions/latest'

class CatalogExcerptUnavailable(RuntimeError):
    pass

def _json(url, headers):
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=headers), timeout=30) as response:
            result = json.load(response)
            if not isinstance(result, dict):
                raise ValueError('Invalid object response')
            return result
    except (OSError, ValueError) as error:
        code = getattr(error, 'code', None)
        raise CatalogExcerptUnavailable('Catalog excerpt reader unavailable' + (f' (HTTP {code})' if code else '')) from None

def reader_key():
    # Optional binding uses the same established Catalog crosswalk secret. Never
    # load another project's local credentials or expose provider response bodies.
    key = os.environ.get('CATALOG_CROSSWALK_API_KEY', '').strip()
    if key:
        return key
    if not os.environ.get('K_SERVICE'):
        raise CatalogExcerptUnavailable('Catalog excerpt reader credential is not configured')
    token = _json('http://metadata.google.internal/computeMetadata/v1/instance/service-accounts/default/token', {'Metadata-Flavor': 'Google'}).get('access_token')
    if not token:
        raise CatalogExcerptUnavailable('Runtime service identity is unavailable')
    secret = _json('https://secretmanager.googleapis.com/v1/' + SECRET + ':access', {'Authorization': 'Bearer ' + token})
    try:
        key = base64.b64decode(secret['payload']['data'], validate=True).decode().strip()
    except (KeyError, ValueError, UnicodeError):
        raise CatalogExcerptUnavailable('Catalog reader secret has an invalid response') from None
    if not key:
        raise CatalogExcerptUnavailable('Catalog reader secret is empty')
    return key

def get_json(path, key):
    return _json(CATALOG_URL + path, {'Authorization': 'Bearer ' + key, 'Accept': 'application/json'})

def resolve_entry(entry_id, *, fetch=get_json, key=None):
    if type(entry_id) is not int or entry_id <= 0:
        raise ValueError('A positive Catalog entryId is required')
    key = key or reader_key()
    seen = set()
    for _ in range(8):
        if entry_id in seen:
            raise CatalogExcerptUnavailable('Catalog duplicate redirect cycle')
        seen.add(entry_id)
        row = fetch('/excerpts/' + str(entry_id), key)
        if type(row.get('id')) is not int or row['id'] != entry_id:
            raise CatalogExcerptUnavailable('Catalog entry identity changed')
        target = row.get('duplicate_of_entry_id')
        if target is not None:
            if type(target) is not int or target <= 0:
                raise CatalogExcerptUnavailable('Invalid Catalog duplicate redirect')
            entry_id = target
            continue
        if row.get('is_clean_excerpt') is not True:
            raise CatalogExcerptUnavailable('Catalog entry is held as non-excerpt content')
        return row
    raise CatalogExcerptUnavailable('Catalog duplicate redirect exceeds eight entries')

def current_poem_key(row):
    current = row.get('current_poem_key')
    return current.get('poem_key') if isinstance(current, dict) else None

def cache_manifest(path=CACHE_PATH):
    try:
        with sqlite3.connect(path.resolve().as_uri() + '?mode=ro', uri=True) as c:
            return json.loads(c.execute('SELECT payload FROM catalog_cache_manifest').fetchone()[0])
    except (OSError, sqlite3.Error, TypeError, ValueError):
        return None

def refresh_cache(path=CACHE_PATH, *, fetch=get_json, key=None, now=None):
    # Serializes concurrent Python workers in the same Cloud Run instance. Atomic
    # replace means no caller can observe half a paginated response.
    now = time.time() if now is None else now
    with open(str(path) + '.lock', 'a') as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        prior = cache_manifest(path)
        if prior and prior.get('catalogUrl') == CATALOG_URL and 0 <= now - prior.get('fetchedAt', 0) < CACHE_TTL:
            return prior
        key = key or reader_key()
        before = fetch('/excerpts', key)
        count = before.get('excerpts')
        if type(count) is not int or count < 1:
            raise CatalogExcerptUnavailable('Catalog summary has no complete excerpt count')
        rows, after, seen = [], 0, set()
        for _ in range(1000):
            page = fetch('/excerpts/rows?' + urllib.parse.urlencode({'after_id': after, 'limit': 5000}), key)
            part = page.get('excerpts')
            if not isinstance(part, list):
                raise CatalogExcerptUnavailable('Catalog returned invalid excerpt rows')
            last = after
            for row in part:
                if not isinstance(row, dict):
                    raise CatalogExcerptUnavailable('Catalog returned an invalid excerpt row')
                entry_id = row.get('id')
                if type(entry_id) is not int or entry_id <= last or entry_id in seen:
                    raise CatalogExcerptUnavailable('Catalog cursor repeated or reordered an entry')
                if not isinstance(row.get('excerpt_text'), str) or not isinstance(row.get('excerpt_hash'), str) or len(row['excerpt_hash']) != 64 or any(ch not in '0123456789abcdef' for ch in row['excerpt_hash']):
                    raise CatalogExcerptUnavailable('Catalog excerpt has no text/hash receipt')
                seen.add(entry_id); last = entry_id; rows.append(row)
            cursor = page.get('next_after_id')
            if cursor is None:
                break
            if type(cursor) is not int or cursor <= after or cursor != last:
                raise CatalogExcerptUnavailable('Catalog returned an invalid excerpt cursor')
            after = cursor
        else:
            raise CatalogExcerptUnavailable('Catalog pagination did not finish')
        if len(rows) != count or fetch('/excerpts', key) != before:
            raise CatalogExcerptUnavailable('Catalog changed during excerpt refresh; retry')
        # Hash versions this observed complete response. Catalog summary does not
        # guarantee an atomic overlay revision across pages; do not claim one.
        digest = hashlib.sha256(json.dumps(rows, sort_keys=True, separators=(',', ':'), ensure_ascii=False).encode()).hexdigest()
        manifest = {'backend': 'catalog_cache', 'catalogUrl': CATALOG_URL, 'fetchedAt': now, 'snapshot': before.get('snapshot'), 'rowsetSha256': digest, 'operationalRows': count, 'cleanRows': sum(r.get('is_clean_excerpt') is True and not r.get('duplicate_of_entry_id') for r in rows)}
        # Import here to keep normalization utilities available to offline tools.
        from excerpt_library import normalize_lookup_text
        fd, name = tempfile.mkstemp(prefix=path.name + '.', dir=path.parent); os.close(fd)
        try:
            with sqlite3.connect(name) as c:
                c.executescript('CREATE TABLE excerpt_entries (id INTEGER PRIMARY KEY, source_row_number INTEGER, external_id TEXT, author TEXT, normalized_author TEXT, book_title TEXT, normalized_book_title TEXT, poem_title TEXT, excerpt_text TEXT, normalized_excerpt TEXT, excerpt_hash TEXT, word_count INTEGER, character_count INTEGER, metadata_json TEXT); CREATE INDEX excerpt_hash_idx ON excerpt_entries(excerpt_hash); CREATE TABLE catalog_cache_manifest(payload TEXT);')
                for row in rows:
                    if row.get('is_clean_excerpt') is not True or row.get('duplicate_of_entry_id'):
                        continue
                    text = row['excerpt_text']; normalized = normalize_lookup_text(text)
                    metadata = json.dumps({'catalogEntryId': row['id'], 'catalogExcerptHash': row['excerpt_hash'], 'poemKey': current_poem_key(row), 'libraryBackend': 'catalog_cache', 'sourceVersion': digest})
                    # Matching normalization is distinct from Catalog's supplied
                    # hash, which is retained unchanged in metadata.
                    local_hash = hashlib.sha256(normalized.encode()).hexdigest()
                    c.execute('INSERT INTO excerpt_entries VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)', (row['id'], row['id'], row.get('external_id') or '', row.get('author') or '', normalize_lookup_text(row.get('author')), row.get('book_title') or '', normalize_lookup_text(row.get('book_title')), row.get('poem_title') or '', text, normalized, local_hash, row.get('word_count') or len(text.split()), len(text), metadata))
                c.execute('INSERT INTO catalog_cache_manifest VALUES (?)', (json.dumps(manifest),))
            os.replace(name, path)
        finally:
            if os.path.exists(name): os.unlink(name)
        return manifest

def connect_catalog_cache():
    refresh_cache()
    c = sqlite3.connect(CACHE_PATH.resolve().as_uri() + '?mode=ro', uri=True)
    c.row_factory = sqlite3.Row
    return c
