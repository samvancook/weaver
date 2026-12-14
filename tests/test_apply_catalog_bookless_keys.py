import csv
import tempfile
import unittest
from pathlib import Path

import apply_catalog_bookless_keys as tool


class FakeClient:
    def __init__(self, docs):
        self.docs = docs
        self.patches = []

    def get_raw_document_versioned(self, collection, doc_id):
        doc = self.docs.get(doc_id)
        return (dict(doc) if doc else None), ("t1" if doc else "")

    def get_raw_document(self, collection, doc_id):
        return self.docs.get(doc_id)

    def document_url_for(self, collection, doc_id):
        return f"https://x/{collection}/{doc_id}"

    def request(self, method, url, body):
        doc_id = url.split("?")[0].rsplit("/", 1)[1]
        self.patches.append((doc_id, url))
        self.docs[doc_id].update({k: v["stringValue"] for k, v in body["fields"].items()})


class ApplyBooklessKeysTest(unittest.TestCase):
    def write_input(self, rows):
        handle = tempfile.NamedTemporaryFile("w", suffix=".csv", delete=False, newline="")
        writer = csv.DictWriter(handle, ["documentId", "author", "poemTitle", "poemKey", "poemKeySource"])
        writer.writeheader()
        writer.writerows(rows)
        handle.close()
        return Path(handle.name)

    def rows(self):
        return [
            {"documentId": "weaver:a", "author": "A", "poemTitle": "One", "poemKey": "BPP-00001", "poemKeySource": "s1"},
            {"documentId": "weaver:b", "author": "B", "poemTitle": "Two", "poemKey": "BPP-00002", "poemKeySource": "s1"},
            {"documentId": "weaver:c", "author": "C", "poemTitle": "Three", "poemKey": "BPP-00003", "poemKeySource": "s2"},
            {"documentId": "weaver:d", "author": "D", "poemTitle": "Four", "poemKey": "BPP-00004", "poemKeySource": "s2"},
        ]

    def docs(self):
        return {"weaver:a": {"poemKey": ""}, "weaver:b": {"poemKey": "BPP-00002"}, "weaver:c": {"poemKey": "BPP-09999"}}

    def test_dry_run_writes_nothing(self):
        client = FakeClient(self.docs())
        result = tool.run(self.write_input(self.rows()), apply=False, client=client)
        self.assertEqual(result["counts"], {"already_keyed": 1, "has_other_key": 1, "missing_record": 1, "would_write": 1})
        self.assertEqual(client.patches, [])

    def test_apply_fills_only_blank_keys_conditionally(self):
        client = FakeClient(self.docs())
        result = tool.run(self.write_input(self.rows()), apply=True, client=client)
        self.assertEqual(result["counts"]["written_verified"], 1)
        self.assertEqual([p[0] for p in client.patches], ["weaver:a"])
        self.assertIn("currentDocument.updateTime=t1", client.patches[0][1])
        self.assertEqual(client.docs["weaver:c"]["poemKey"], "BPP-09999")
        self.assertEqual(client.docs["weaver:a"]["poemKeySource"], "s1")

    def test_duplicate_document_rejected(self):
        rows = self.rows()
        rows.append(dict(rows[0]))
        with self.assertRaises(ValueError):
            tool.load_approved(self.write_input(rows))

    def test_shipped_input_is_the_approved_675(self):
        rows = tool.load_approved(tool.DEFAULT_INPUT)
        self.assertEqual(len(rows), 675)
        self.assertNotIn("BPP-08763", {row["poemKey"] for row in rows})


if __name__ == "__main__":
    unittest.main()
