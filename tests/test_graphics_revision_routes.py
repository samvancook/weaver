import copy
import sys
import unittest
from pathlib import Path
from unittest.mock import patch
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from weaver_runtime_db import FIRESTORE_COLLECTION, get_pending_graphics_qc_records
from weaver_runtime_sync import upsert_handoff_requests, fetch_handoff_requests

class Ledger:
    def __init__(self):
        self.docs = {}
        self.created = 0
        self.queries = []
    def create_raw_document_if_absent(self, collection, key, record):
        if key in self.docs:
            return None
        self.docs[key] = copy.deepcopy(record)
        self.created += 1
        return copy.deepcopy(record)
    def list_raw_documents(self, collection):
        return [copy.deepcopy(r) for r in self.docs.values()]
    def get_handoff(self, key):
        return copy.deepcopy(self.docs.get(key))
    def query_raw_documents(self, collection, field, value):
        self.queries.append((collection, field, value))
        return [copy.deepcopy(r) for r in self.docs.values() if r.get(field) == value]

def request(completion="one"):
    return {"graphicsRequestId": f"manual-rework:{completion}", "sourceCompletionId": completion,
            "originalGraphicsRequestId": "original", "sourceSystem": "weaver_manual_rework",
            "contentType": "QI", "requestedChanges": "Adjust line breaks",
            "handoffStatus": "requested", "qcStatus": "needs_revision", "pigStatus": "not_started",
            "sourcePayload": {"quoteText": "Saved canonical text", "poemTitle": "Saved poem"}}

class RevisionRoutes(unittest.TestCase):
    @patch('weaver_runtime_sync.is_firestore_ledger', return_value=True)
    @patch('weaver_runtime_db.is_firestore_ledger', return_value=True)
    def test_retry_reuses_one_record_and_preserves_claim_and_original_note(self, *_):
        db = Ledger()
        first = upsert_handoff_requests(db, {"requests": [request()], "createManualReworkOnly": True})
        self.assertEqual(first['createdCount'], 1)
        db.docs['manual-rework:one'].update(handoffStatus='claimed', claimedBy='producer')
        changed = request(); changed['requestedChanges'] = 'Retry must not overwrite'
        again = upsert_handoff_requests(db, {"requests": [changed], "createManualReworkOnly": True})
        self.assertEqual(again['createdCount'], 0)
        self.assertEqual(db.created, 1)
        self.assertEqual(again['records'][0]['handoffStatus'], 'claimed')
        self.assertEqual(again['records'][0]['requestedChanges'], 'Adjust line breaks')

    @patch('weaver_runtime_sync.is_firestore_ledger', return_value=True)
    def test_invalid_later_target_does_not_create_first_request(self, *_):
        db = Ledger(); bad = request('two'); bad['graphicsRequestId'] = 'unrelated'
        with self.assertRaises(ValueError):
            upsert_handoff_requests(db, {"requests": [request(), bad], "createManualReworkOnly": True})
        self.assertEqual(db.created, 0)

    @patch('weaver_runtime_sync.is_firestore_ledger', return_value=True)
    def test_history_includes_terminal_legacy_requests(self, *_):
        db = Ledger(); old = request(); old.update(graphicsRequestId='manual-rework:one:legacy', handoffStatus='approved')
        db.docs['legacy'] = old
        rows = fetch_handoff_requests(db, {"manualReworkHistory": True})['records']
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]['handoffStatus'], 'approved')
        self.assertEqual(db.queries[0], (FIRESTORE_COLLECTION, 'sourceSystem', 'weaver_manual_rework'))

    @patch('weaver_runtime_db.is_firestore_ledger', return_value=True)
    def test_reviewed_reads_include_all_states_without_changing_pending_read(self, *_):
        db = Ledger()
        db.docs = {'a': {'pigCompletionId':'a','graphicsQcDecision':'APPROVE','isPendingQc':False},
                   'b': {'pigCompletionId':'b','graphicsQcDecision':'REJECT','isPendingQc':False},
                   'c': {'pigCompletionId':'c','graphicsQcDecision':'','isPendingQc':True}}
        pending = get_pending_graphics_qc_records(db)
        self.assertEqual([r['pigCompletionId'] for r in pending], ['c'])
        reviewed = get_pending_graphics_qc_records(db, include_reviewed=True)
        self.assertEqual([r['pigCompletionId'] for r in reviewed], ['a', 'b', 'c'])
        self.assertEqual([r['graphicsQcDecision'] for r in reviewed], ['APPROVE', 'REJECT', ''])


if __name__ == '__main__': unittest.main()
