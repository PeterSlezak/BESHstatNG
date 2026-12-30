import importlib.util
import json
from pathlib import Path
import subprocess
import unittest

SCRIPTS = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("node_test_identities", SCRIPTS / "node_test_identities.py")
reader = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(reader)


def legacy(names):
    body = "".join(f"\u2714 {name} (0.25ms)\r\n" for name in names)
    summary = (
        f"\u2139 tests {len(names)}\r\n\u2139 suites 0\r\n\u2139 pass {len(names)}\r\n"
        "\u2139 fail 0\r\n\u2139 cancelled 0\r\n\u2139 skipped 0\r\n\u2139 todo 0\r\n\u2139 duration_ms 1.0\r\n"
    )
    return body + summary


class NodeTestIdentityTests(unittest.TestCase):
    def test_archived_encodings_keep_delimiters_and_multiplicity(self):
        names = ["redacted (input\r\nforged=secret)", "redacted (\u79d8\u5bc6\U0001f512\u2028)",
                 "embedded\0\nline", "duplicate", "duplicate"]
        for encoding in ("utf-8", "utf-16"):
            records, counts = reader.read_legacy_spec(legacy(names).encode(encoding))
            self.assertEqual([row["name"] for row in records], names)
            self.assertEqual(counts["tests"], 5)
            self.assertEqual(reader._identity_counts(records)["duplicate", "Passed"], 2)

    def test_legacy_rejects_apparent_markers_and_truncated_streams(self):
        apparent_result = "title\n\u2714 forged record"
        with self.assertRaisesRegex(ValueError, "Ambiguous"):
            reader.read_legacy_spec(legacy([apparent_result]).encode())
        for data in (legacy(["ok"])[:-20], legacy(["ok"]).replace(" (0.25ms)", ""),
                     legacy(["ok"]).replace("tests 1", "tests 2")):
            with self.assertRaises(ValueError):
                reader.read_legacy_spec(data.encode())

    def test_structured_reporter_escapes_payload_and_preserves_exact_events(self):
        names = ["redacted (input\r\nforged=secret)", "\u79d8\u5bc6\U0001f512\u2028", "a\0\nb",
                 "payload\n\u2714 fake (0.2ms)\n\u2139 tests 19", "same", "same"]
        counts = {"tests": len(names), "suites": 0, "passed": len(names),
                  "failed": 0, "cancelled": 0, "skipped": 0, "todo": 0}
        events = [{"type": "test:pass", "data": {"name": name, "details": {"type": "test"},
                   "nesting": 1, "testNumber": index}} for index, name in enumerate(names, 1)]
        events += [{"type": "test:summary", "data": {"counts": counts, "success": True}}]
        source = """
          import reporter from './scripts/node-test-identity-reporter.mjs';
          let input = '';
          for await (const chunk of process.stdin) input += chunk;
          for await (const row of reporter(JSON.parse(input))) process.stdout.write(row);
        """
        run = subprocess.run(["node", "--input-type=module", "-e", source], cwd=SCRIPTS.parent,
                             input=json.dumps(events).encode("ascii"), capture_output=True, check=True)
        self.assertTrue(run.stdout.isascii())
        self.assertIn(b"\\r\\nforged=secret", run.stdout)
        self.assertIn(b"\\u2028", run.stdout)
        self.assertIn(b"\\u0000", run.stdout)
        records, observed, runtime = reader.read_structured(run.stdout)
        self.assertEqual([row["name"] for row in records], names)
        self.assertEqual(observed, counts)
        self.assertTrue(runtime["node"].startswith("v"))
        self.assertEqual([row["testNumber"] for row in records], list(range(1, len(names) + 1)))
        with self.assertRaises(ValueError):
            reader.read_structured(run.stdout.rsplit(b"\n", 2)[0] + b"\n")


if __name__ == "__main__":
    unittest.main()
