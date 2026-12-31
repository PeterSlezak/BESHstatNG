#!/usr/bin/env python3
"""Active catalog check with additions recorded since Stage 3.04.

The Stage 3.04 verifier and its historical manifests remain independently runnable.
"""
import collections
import hashlib
import json
import re
import sys
import xml.etree.ElementTree as ET

from verify_stage304_inventory import PROJECT, check, compare_manifest, csv_rows, keyed, ribbon_source, udfs_source

RIBBON_FIELDS = ("MenuLabel", "Id", "OnAction")
ADDITIONS = (
    {"Id": "btm3_6Ancova", "MenuLabel": "Analysis of Covariance (ANCOVA)", "OnAction": "OnbtmAncovaPressed"},
    {"Id": "btn8_9Manova", "MenuLabel": "MANOVA (one-way and two-way)", "OnAction": "OnbtmManovaPressed"},
    {"Id": "btm6_4AalenJohansen", "MenuLabel": "Aalen\u2013Johansen", "OnAction": "OnbtmAalenJohansenPressed"},
    {"Id": "btm6_5FineGray", "MenuLabel": "Fine\u2013Gray Regression", "OnAction": "OnbtmFineGrayPressed"},
)

def verify():
    ribbon = ribbon_source()
    frozen = csv_rows("ribbon-inventory-stage304.csv")
    compare_manifest("Ribbon identities", ribbon, [*frozen, *ADDITIONS], RIBBON_FIELDS)
    check("Ribbon ID uniqueness", len(ribbon) == len({row["Id"] for row in ribbon}) == 88)
    callbacks = collections.Counter(row["OnAction"] for row in ribbon)
    check("Repeated callbacks", {k: v for k, v in callbacks.items() if v > 1} ==
          {"OnbtmKMPressed": 2, "OnbtmCAPressed": 2, "OnbtmCoxPressed": 2})
    check("Distinct Ribbon callbacks", len(callbacks) == 85)

    addin = (PROJECT / "BESHstatNG/BESHStatAddIn.vb").read_text(encoding="utf-8-sig")
    for action in callbacks:
        signature = r"^\s*Public Sub " + re.escape(action) + r"\(\s*\w+\s+As\s+IRibbonControl\s*\)"
        check("Ribbon callback", len(re.findall(signature, addin, re.MULTILINE | re.IGNORECASE)) == 1, action)

    workflow = csv_rows("ribbon-workflow-map-stage304.csv")
    check("Historical workflow map count", len(workflow) == 84)
    compare_manifest("Historical workflow mapping", frozen,
                     [dict(Id=row["RibbonId"], MenuLabel=row["MenuLabel"], OnAction=row["OnAction"])
                      for row in workflow], RIBBON_FIELDS)
    proposed = {"Onbtm1WayANOVAPressed": "anova.oneway", "OnbtmKruskalWallisPressed": "nonparametric.kruskal-wallis"}
    for row in workflow:
        check("Historical workflow key", row["WorkflowKey"] == row["OnAction"], row["RibbonId"])
        check("Historical analysis ID", row["ProposedAnalysisId"] == proposed.get(row["OnAction"], ""), row["RibbonId"])

    fields = ("File", "Method", "ExcelFunctionName", "Category")
    recorded = csv_rows("udf-inventory-stage304.csv")
    current = udfs_source()
    observed = keyed(current, fields)
    check("Historical UDF identities", not (keyed(recorded, fields) - observed))
    check("Historical classifications", all(row["MigrationDifficulty"] and row["Notes"] for row in recorded))
    check("Current distinct UDF names", len(current) == len({row["ExcelFunctionName"] for row in current}) == 274)
    check("Current distinct UDF methods", len({row["Method"] for row in current}) == 274)
    # Captured from the authenticated owner base. Includes six established exports
    # added since Stage 3.04 and predating the competing-risk Ribbon additions.
    encoded = json.dumps(sorted(observed.elements()), ensure_ascii=True, separators=(",", ":")).encode("ascii")
    check("Current UDF declaration identities", hashlib.sha256(encoded).hexdigest() ==
          "719bded3c670410f6e79a089b5513e53830fbf5511dd17f4eab9db49fae73ffd")
    print("Verified 84 historical and 4 additional Ribbon identities, 85 callback declarations, and 274 UDF source identities.")

if __name__ == "__main__":
    try:
        verify()
    except (AssertionError, KeyError, OSError, ValueError, ET.ParseError) as error:
        print(f"Catalog verification failed: {error}", file=sys.stderr)
        sys.exit(1)
