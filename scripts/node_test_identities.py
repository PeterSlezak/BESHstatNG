"""Read Node test identities from structured events or authenticated legacy spec output."""

import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
import re


OUTCOMES = {
    "Passed": "passed",
    "Failed": "failed",
    "Cancelled": "cancelled",
    "Skipped": "skipped",
    "Todo": "todo",
}
LEGACY_END = re.compile(
    r"^ℹ tests (?P<tests>\d+)\r?\nℹ suites (?P<suites>\d+)\r?\n"
    r"ℹ pass (?P<passed>\d+)\r?\nℹ fail (?P<failed>\d+)\r?\n"
    r"ℹ cancelled (?P<cancelled>\d+)\r?\nℹ skipped (?P<skipped>\d+)\r?\n"
    r"ℹ todo (?P<todo>\d+)\r?\nℹ duration_ms [\d.]+\r?\n\Z",
    re.MULTILINE,
)
LEGACY_START = re.compile(r"[ \t]*([✔✖﹣]) ")
LEGACY_DURATION = re.compile(r" \([\d.]+ms\)(?: # (SKIP|TODO)(?: [^\r\n]*)?)?\r?\n")
LEGACY_MARKER = re.compile(r"\n[ \t]*(?:[✔✖﹣]|ℹ|▶) ")


def _identity_counts(records):
    return Counter((row["name"], row["outcome"]) for row in records if row["category"] == "test")


def _counts(records, reported):
    counts = _identity_counts(records)
    by_outcome = Counter()
    for (_, outcome), copies in counts.items():
        by_outcome[OUTCOMES[outcome]] += copies
    actual = {"tests": counts.total(), "suites": sum(row["category"] == "suite" for row in records)}
    actual.update({key: by_outcome[key] for key in OUTCOMES.values()})
    if any(type(reported.get(key)) is not int or reported[key] != value for key, value in actual.items()):
        raise ValueError(f"Node result counts differ from summary: {actual} versus {reported}")
    return actual


def read_structured(raw):
    """Read the repository reporter JSONL without accepting partial streams."""
    if not raw.endswith(b"\n"):
        raise ValueError("Missing complete Node identity stream")
    lines = raw.decode("ascii").split("\n")[:-1]
    if len(lines) < 2:
        raise ValueError("Missing Node identity header or summary")
    header, *records, summary = [json.loads(line) for line in lines]
    if (header.get("kind"), header.get("version")) != ("header", 1) or not header.get("node") or not header.get("v8"):
        raise ValueError("Unknown Node identity stream schema or runtime")
    if summary.get("kind") != "summary" or not isinstance(summary.get("counts"), dict):
        raise ValueError("Missing final Node identity summary")
    for row in records:
        if (row.get("kind") != "result" or not isinstance(row.get("name"), str)
                or row.get("category") not in {"test", "suite"} or row.get("outcome") not in OUTCOMES):
            raise ValueError("Invalid Node test result record")
    return records, _counts(records, summary["counts"]), {"node": header["node"], "v8": header["v8"]}


def read_legacy_spec(raw):
    """Read the flat, duration-terminated records from the archived Node spec format.

    This format cannot distinguish a result-looking continuation from a result.
    Reject that ambiguity and use the structured reporter for such titles.
    """
    text = raw.decode("utf-16" if raw.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig")
    footer = LEGACY_END.search(text)
    if footer is None:
        raise ValueError("Missing or incomplete legacy Node summary")
    reported = {key: int(value) for key, value in footer.groupdict().items()}
    if reported["suites"] or reported["failed"] or reported["cancelled"]:
        raise ValueError("Legacy spec summary requires flat output without diagnostic dumps")
    body = text[:footer.start()]
    # npm may precede the spec stream with its package and command lines.
    start = re.search(r"^[ \t]*[✔✖﹣] ", body, re.MULTILINE)
    if start is None:
        raise ValueError("Missing legacy Node result stream")
    for line in body[:start.start()].split("\n"):
        if line.strip() and not line.startswith("> "):
            raise ValueError("Unexpected content before the legacy Node records")
    cursor = start.start()
    records = []
    while cursor < len(body):
        marker = LEGACY_START.match(body, cursor)
        if marker is None:
            raise ValueError(f"Unexpected legacy Node record at code point {cursor}")
        end = LEGACY_DURATION.search(body, marker.end())
        if end is None:
            raise ValueError(f"Unterminated legacy Node record at code point {cursor}")
        name = body[marker.end():end.start()]
        if LEGACY_MARKER.search(name):
            raise ValueError(f"Ambiguous result marker in legacy Node title at code point {cursor}")
        outcome = {"✔": "Passed", "✖": "Failed", "﹣": "Skipped"}[marker[1]]
        outcome = {"SKIP": "Skipped", "TODO": "Todo"}.get(end[1], outcome)
        records.append({"name": name, "outcome": outcome, "category": "test"})
        cursor = end.end()
    return records, _counts(records, reported)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("--suite", required=True)
    parser.add_argument("--legacy-runtime", help="Runtime recorded separately for an archived spec stream")
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    raw = args.source.read_bytes()
    if args.legacy_runtime:
        records, counts = read_legacy_spec(raw)
        runtime = {"node": args.legacy_runtime}
    else:
        records, counts, runtime = read_structured(raw)
    identities = [{"name": name, "outcome": outcome, "multiplicity": copies}
                  for (name, outcome), copies in sorted(_identity_counts(records).items())]
    args.output.write_text(json.dumps({
        "version": 1, "suite": args.suite, "runtime": runtime,
        "sourceSha256": hashlib.sha256(raw).hexdigest(),
        "counts": counts, "identities": identities, "records": records,
    }, ensure_ascii=True, indent=2) + "\n", encoding="ascii", newline="\n")


if __name__ == "__main__":
    main()
