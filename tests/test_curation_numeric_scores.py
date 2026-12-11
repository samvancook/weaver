import unittest
from tests.test_curation_legacy_scores import FakeFirestoreLedger
from weaver_runtime_sync import upsert_curation_review

class NumericCurationTests(unittest.TestCase):
    def test_numeric_vote_updates_one_identity_and_button_switch_reverts_scoring_source(self):
        db = FakeFirestoreLedger()
        identity = {"prioritySetId": "event", "sourceFileId": "video", "reviewerEmail": "reader@example.org"}
        first = upsert_curation_review(db, {"review": {**identity, "rating": "moved_me", "numericScore": 9, "ratingSource": "numeric"}})["record"]
        self.assertEqual(first["numericScore"], 9)
        self.assertEqual(first["ratingSource"], "numeric")
        second = upsert_curation_review(db, {"review": {**identity, "rating": "like"}})["record"]
        self.assertEqual(first["reviewId"], second["reviewId"])
        self.assertNotIn("numericScore", second)
        self.assertEqual(second["ratingSource"], "current")
        self.assertEqual(len(db.documents), 1)

    def test_legacy_import_cannot_replace_current_numeric_vote(self):
        db = FakeFirestoreLedger()
        identity = {"prioritySetId": "event", "sourceFileId": "video", "reviewerEmail": "reader@example.org"}
        upsert_curation_review(db, {"review": {**identity, "rating": "moved_me", "numericScore": 9, "ratingSource": "numeric"}})
        result = upsert_curation_review(db, {"review": {**identity, "legacyImport": True, "legacyScore": 4}})["record"]
        self.assertEqual(result["numericScore"], 9)
        self.assertEqual(result["ratingSource"], "numeric")
