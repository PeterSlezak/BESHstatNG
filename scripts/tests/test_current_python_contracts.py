"""Verify maintained contracts that supersede same-behavior source snapshots."""

import importlib.util
import json
from pathlib import Path, PureWindowsPath
import re
import unittest
import xml.etree.ElementTree as ET


ROOT = Path(__file__).resolve().parents[2]
SPC_CLASSES = (
    "SpcShewhartChartTests",
    "SpcTimeWeightedChartTests",
    "SpcMultivariateTests",
    "SpcRuleEvaluatorTests",
    "SpcResultTablesAndDispatchTests",
)


class SharedSpcSourceTests(unittest.TestCase):
    def test_both_runtimes_compile_the_single_canonical_spc_source(self):
        core = ROOT / "BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj"
        windows = ROOT / "BESHStatNG.Test/BESHStatNG.Tests.vbproj"
        core_project = ET.parse(core).getroot()
        self.assertEqual("Microsoft.NET.Sdk", core_project.get("Sdk"))
        for flag in ("EnableDefaultItems", "EnableDefaultCompileItems"):
            self.assertTrue(all(node.text.strip().casefold() == "true"
                                for node in core_project.iter(flag)))
        self.assertFalse(any("StatisticalProcessControl" in node.get("Remove", "")
                             for node in core_project.iter("Compile")))
        compile_nodes = list(ET.parse(windows).getroot().findall(".//{*}Compile"))
        for name in SPC_CLASSES:
            with self.subTest(source=name):
                relative = PureWindowsPath("src", "StatisticalProcessControl", f"{name}.vb")
                canonical = core.parent.joinpath(*relative.parts)
                self.assertRegex(canonical.read_text(encoding="utf-8-sig"),
                                 rf"(?im)^\s*Public\s+Class\s+{name}\b")
                matching = [node for node in compile_nodes
                            if PureWindowsPath(node.get("Include", "")).name.casefold() == relative.name.casefold()
                            or PureWindowsPath(node.findtext("{*}Link") or "").name.casefold() == relative.name.casefold()]
                self.assertEqual(1, len(matching))
                included = PureWindowsPath(matching[0].get("Include"))
                self.assertEqual(canonical.resolve(), windows.parent.joinpath(*included.parts).resolve())
                self.assertEqual(relative, PureWindowsPath(matching[0].findtext("{*}Link")))


class PublicationAliasTests(unittest.TestCase):
    def test_synthetic_projection_preserves_values_and_refuses_alias_collision(self):
        path = ROOT / "scripts/verify-04a11-publication.py"
        spec = importlib.util.spec_from_file_location("publication11_current", path)
        publication = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(publication)
        names = [f"tests/TestResults/SYNTHETIC_HOST_2026-11-03_{i:02d}/capture.trx" for i in range(70)]
        pins = {name: str(i) for i, name in enumerate(names)}
        raw = publication.encoded({"source_pins": pins})
        public, aliases, _ = publication.project(raw)
        self.assertEqual((public, aliases), publication.project(raw)[:2])
        self.assertEqual(70, len(aliases))
        self.assertEqual(set(names), set(aliases))
        self.assertEqual(70, len(set(aliases.values())))
        self.assertTrue(all(re.fullmatch(r"tests/TestResults/REDACTED_OWNER_HOST_2026-11-03_\d\d/capture\.trx",
                                        alias) for alias in aliases.values()))
        self.assertEqual({aliases[name]: value for name, value in pins.items()},
                         json.loads(public)["source_pins"])
        pins[aliases[names[0]]] = "collision"
        with self.assertRaisesRegex(AssertionError, "collision"):
            publication.project(publication.encoded({"source_pins": pins}))
