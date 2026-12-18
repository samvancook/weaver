#!/usr/bin/env python3
"""Display a live Catalog excerpt by stable operational ID, following duplicates."""
from __future__ import annotations
import json
import sys
from catalog_excerpts import resolve_entry, current_poem_key, CatalogExcerptUnavailable

def lookup_library_excerpt(entry_id):
    if not entry_id or isinstance(entry_id, bool):
        return {'ok': False, 'error': 'This older library link has no Catalog entry ID. Refresh the review and open its current library match.'}
    try:
        row = resolve_entry(entry_id)
    except (CatalogExcerptUnavailable, ValueError) as error:
        return {'ok': False, 'error': str(error)}
    return {'ok': True, 'backend': 'catalog_live', 'catalogEntryId': row['id'],
            'recordId': row.get('external_id') or '', 'excerptHash': row['excerpt_hash'],
            'catalogRevision': row['catalogRevision'], 'snapshotId': row['snapshotId'],
            'poemKey': current_poem_key(row), 'creditStatus': row.get('creditStatus'), 'author': row.get('author') or '',
            'bookTitle': row.get('book_title') or '', 'poemTitle': row.get('poem_title') or '',
            'text': row['excerpt_text'], 'wordCount': row.get('word_count'), 'libraryStatus': None}

def main():
    payload = json.load(sys.stdin)
    json.dump(lookup_library_excerpt(payload.get('entryId')), sys.stdout)
    return 0

if __name__ == '__main__':
    raise SystemExit(main())
