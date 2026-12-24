"""Guard authored and rendered Help against internal planning and review prose."""

from pathlib import Path
import re
import unittest

from check_built_help import DOCS, Page, editorial_findings, internal_link, page_findings, search_findings


def authored_findings(text):
    yield from editorial_findings(text)
    # Check inline targets and reference definitions even if a definition is
    # currently unused and therefore absent from generated HTML.
    targets = re.findall(r"\]\(([^)\s]+)|^\s*\[[^]]+\]:\s*(\S+)", text, re.MULTILINE)
    for inline,reference in targets:
        target = (inline or reference).strip("<>")
        if internal_link(target):
            yield f"internal planning link {target}"


class PublishedEditorialScopeTests(unittest.TestCase):
    def test_examples(self):
        for passage in (
            "Native Excel selection/placement remains an owner check.",
            "Visibility requires the owner matching-XLL retest.",
            "The owner-authorized correction includes all rows.",
            "No native pixel acceptance.",
            "The Windows extension remains under software-owner review in 07.10.",
            "[Planning]: ../../planning/BESHStatNG_CrossPlatform_MasterPlan.md",
            "[Planning index]: ../../planning/README.md",
            "The cross-platform plan records 179 of 240 batches accepted.",
            "The chart is tracked in 10.04.",
        ):
            with self.subTest(passage=passage):
                self.assertTrue(list(authored_findings(passage)))

        for passage in (
            "Ask the workbook owner before overwriting their sheet.",
            "Phase I and Phase II control charts",
            "A candidate coefficient of 0.05 was accepted by the optimizer.",
            "See version 1.3.0.0 (2026-12-24).",
            "Batch effects can cause Kaplan–Meier curves to differ.",
            "A 95% confidence interval and a p-value of 0.0303764445",
            "https://doi.org/10.1214/aos/1176350951",
            "[Sample-size planning](sample-size-log-rank.md)",
        ):
            with self.subTest(passage=passage):
                self.assertFalse(list(authored_findings(passage)))

    def test_rendered_transitions_and_search_decoding(self):
        page = Page(
            '<title>Native pixel&nbsp;acceptance</title>'
            '<nav><a href="methods/example/">software‑owner <span>review</span></a></nav>'
            '<article>Selection remains an own<strong>er</strong>\n<em>check</em>.'
            '<a href="../../planning/%52EADME.md">Overview</a>'
            '<img src="diagram.svg" alt="owner-authorized correction"></article>'
        )
        matches = "\n".join(page_findings(page))
        for phrase in ("native pixel acceptance", "software-owner review", "owner check",
                       "internal planning link", "owner-authorized correction"):
            self.assertIn(phrase, matches.lower())
        for field in ("title", "text"):
            entry = {field: "Native pixel&nbsp;<strong>acceptance</strong>"}
            self.assertTrue(list(search_findings(entry)))
        allowed = Page('<article>Ask the workbook <strong>owner</strong> before writing.</article>')
        self.assertFalse(list(page_findings(allowed)))

    def test_published_prose_and_links(self):
        paths = sorted(path for path in DOCS.rglob("*")
                       if path.suffix in {".md", ".html", ".yml", ".svg", ".py", ".R"}
                       and path.is_file())
        paths.append(DOCS.parents[1] / "README.md")
        matches = [
            f"{path.relative_to(DOCS.parents[1])}: {finding}"
            for path in paths
            for finding in authored_findings(path.read_text(encoding="utf-8-sig"))
        ]
        self.assertEqual([], matches)
