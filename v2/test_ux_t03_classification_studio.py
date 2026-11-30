"""T03 (#59) tests: All 7 deterministic classification methods, REV24 multi-keyword rules,
Vessel Name search list (multi-value semicolon without row duplication), completeness, and dynamic output."""
import tempfile
import unittest
from pathlib import Path

from v2.classification_studio import (
    default_studio_config,
    enrich_documents,
    evaluate_field,
    import_search_list_text,
    load_studio,
    save_studio,
    validate_studio,
)


SAMPLE_DOCS = [
    {
        "Global_Document_Key": "DOC-1",
        "Document No.": "2701-PR-001",
        "Document Title": "24 inch Pipeline Installation by DLB-1000 and Sep-450",
        "Source Family": "METHODS",
        "Event Date": "2026-04-12",
        "Source File": "METHODS/2701.xlsx",
    },
    {
        "Global_Document_Key": "DOC-2",
        "Document No.": "2701-DR-002",
        "Document Title": "Cancelled Riser Spool Sketch (Superseded)",
        "Source Family": "METHODS",
        "Event Date": "2025-11-03",
        "Source File": "METHODS/2701.xlsx",
    },
    {
        "Global_Document_Key": "DOC-3",
        "Document No.": "2702-CA-003",
        "Document Title": "Geotechnical Soil Report",
        "Source Family": "TECH",
        "Event Date": "2026-01-20",
        "Source File": "TECH/2702.xlsx",
    },
]


class UxT03ClassificationStudioTests(unittest.TestCase):
    def test_all_seven_methods_vessel_list_multi_keyword_rules_and_collisions(self):
        # 1. Search list import + collision rejection.
        vessels = import_search_list_text(
            "Canonical,Aliases\nDLB-1000,DLB1000;Derrick Lay Barge 1000\nSEP-450,Sep-450;Jackup 450\n",
            "list-vessels",
            "Vessel Names",
        )
        with self.assertRaisesRegex(ValueError, "collision"):
            import_search_list_text("A,SharedAlias\nB,SharedAlias\n", "bad", "Bad")

        studio = default_studio_config()
        studio["search_lists"].append(vessels)
        studio["fields"] = [
            # Method 1: Search list (multi-value joined with '; ', no row duplication).
            {
                "id": "f-vessel", "name": "Vessel Name", "heading": "Vessel Name",
                "method": "search_list", "search_list_id": "list-vessels",
                "search_fields": ["Document Title"], "requirement": "optional", "position": 1,
            },
            # Method 2: REV24 multi-keyword conditional rules with exclusions.
            {
                "id": "f-scope", "name": "Work Scope", "heading": "Work Scope",
                "method": "conditional_rules", "requirement": "required", "position": 2,
                "rules": [{
                    "enabled": True, "assigned_value": "Pipeline", "priority": 10, "logic": "AND",
                    "conditions": [
                        {"field": "Document Title", "operator": "CONTAINS_ANY", "terms": "pipeline, flowline; riser\nspool"},
                        {"field": "Source Family", "operator": "EQUALS_ANY", "terms": ["METHODS"]},
                    ],
                    "exclusions": [
                        {"field": "Document Title", "operator": "CONTAINS_ANY", "terms": ["cancelled", "superseded"]},
                    ],
                }],
            },
            # Method 3: Pattern extraction (diameter).
            {
                "id": "f-dia", "name": "Pipe Diameter", "heading": "Pipe Diameter",
                "method": "pattern", "pattern_name": "diameter",
                "search_fields": ["Document Title"], "requirement": "optional", "position": 3,
            },
            # Method 4: Direct extracted field.
            {
                "id": "f-direct", "name": "Origin Group", "heading": "Origin Group",
                "method": "direct", "source_field": "Source Family", "requirement": "optional", "position": 4,
            },
            # Method 5: Derived value (year).
            {
                "id": "f-year", "name": "Document Year", "heading": "Document Year",
                "method": "derived", "source_field": "Event Date", "derived_op": "year", "requirement": "optional", "position": 5,
            },
            # Method 6: Manual verified value.
            {
                "id": "f-manual", "name": "Owner Tag", "heading": "Owner Tag",
                "method": "manual", "requirement": "optional", "position": 6,
            },
            # Method 7: Combined (search list restricted by condition: TECH only).
            {
                "id": "f-combined", "name": "Tech Vessel", "heading": "Tech Vessel",
                "method": "combined", "search_list_id": "list-vessels", "search_fields": ["Document Title"],
                "rules": [{"enabled": True, "logic": "AND", "conditions": [{"field": "Source Family", "operator": "EQUALS_ANY", "terms": ["TECH"]}]}],
                "requirement": "optional", "position": 7,
            },
        ]
        validate_studio(studio)

        docs = [dict(r) for r in SAMPLE_DOCS]
        enriched, summaries = enrich_documents(docs, studio)
        # Never duplicates rows for multi-value vessel match!
        self.assertEqual(len(enriched), 3)
        self.assertEqual(enriched[0]["Vessel Name"], "DLB-1000; SEP-450")
        self.assertEqual(enriched[0]["Work Scope"], "Pipeline")
        # Excluded due to 'Cancelled'/'Superseded' exclusion rule.
        self.assertEqual(enriched[1]["Work Scope"], "")
        self.assertEqual(enriched[0]["Pipe Diameter"], "24 inch")
        self.assertEqual(enriched[0]["Origin Group"], "METHODS")
        self.assertEqual(enriched[0]["Document Year"], "2026")
        self.assertEqual(enriched[0]["Tech Vessel"], "")

    def test_xlsx_search_list_import_and_dependency_order(self):
        import base64,io,xlsxwriter
        from v2.classification_studio import import_search_list_xlsx,evaluate_with_dependencies
        data=io.BytesIO()
        with xlsxwriter.Workbook(data,{"in_memory":True}) as book:
            sheet=book.add_worksheet("Vessels")
            sheet.write_row(0,0,["Canonical","Aliases"])
            sheet.write_row(1,0,["DLB-1000","DLB1000;Derrick Lay Barge 1000"])
            book.add_worksheet("Other")
        encoded=base64.b64encode(data.getvalue()).decode()
        self.assertEqual(import_search_list_xlsx(encoded,"v","Vessels")["worksheets"],["Vessels","Other"])
        lst=import_search_list_xlsx(encoded,"v","Vessels","Vessels")
        self.assertEqual(lst["items"][0]["canonical"],"DLB-1000")
        studio=default_studio_config()
        first={"id":"upstream","name":"First","method":"direct","source_field":"Source Family","position":20}
        second={"id":"downstream","name":"Second","method":"direct","source_field":"First","position":10}
        studio["fields"]=[second,first]
        validate_studio(studio)
        self.assertEqual(evaluate_with_dependencies(SAMPLE_DOCS,second,studio)["rows"][0]["value"],"METHODS")
        self.assertEqual(enrich_documents([dict(r) for r in SAMPLE_DOCS],studio)[0][0]["Second"],"METHODS")
        first["source_field"]="Second"
        with self.assertRaisesRegex(ValueError,"Circular dependency"):
            validate_studio(studio)
        studio["fields"]=[{"id":"reserved","name":"Source Family","method":"manual"}]
        with self.assertRaisesRegex(ValueError,"protected"):
            validate_studio(studio)

    def test_completeness_conflicts_valid_blanks_stale_decisions_and_persistence(self):
        studio = default_studio_config()
        field = {
            "id": "f-disc", "name": "Work Type", "heading": "Work Type",
            "method": "conditional_rules", "requirement": "required", "conflict_mode": "flag", "blank_display": "N/A",
            "rules": [
                {"enabled": True, "assigned_value": "Pipeline", "priority": 10, "logic": "AND",
                 "conditions": [{"field": "Document Title", "operator": "CONTAINS_ANY", "terms": ["pipeline"]}]},
                {"enabled": True, "assigned_value": "Installation", "priority": 20, "logic": "AND",
                 "conditions": [{"field": "Document Title", "operator": "CONTAINS_ANY", "terms": ["installation"]}]},
            ],
        }
        studio["fields"].append(field)

        ev1 = evaluate_field(SAMPLE_DOCS, field, studio)
        # DOC-1 matches both rules -> CONFLICT; DOC-2 & DOC-3 -> MISSING_REQUIRED.
        self.assertEqual(ev1["conflicts"], 1)
        self.assertEqual(ev1["missing_required"], 2)
        self.assertEqual(ev1["blocking_count"], 3)
        self.assertEqual(ev1["completion_pct"], 0.0)
        self.assertEqual([r["count"] for r in ev1["rule_matches"]],[1,1])
        field["rules"][1]["enabled"]=False
        disabled=evaluate_field(SAMPLE_DOCS,field,studio)
        self.assertEqual([r["count"] for r in disabled["rule_matches"]],[1,0])
        self.assertEqual(disabled["conflicts"],0)
        field["rules"][1]["enabled"]=True

        # Resolve via manual assignment & valid blank acceptance with exact fingerprints.
        by_doc = {r["doc_key"]: r for r in ev1["rows"]}
        studio["decisions"]["f-disc"] = {
            "DOC-1": {"action": "assign", "value": "Pipeline", "reason": "Primary scope", "fingerprint": by_doc["DOC-1"]["fingerprint"]},
            "DOC-2": {"action": "accept_blank", "reason": "Cancelled doc", "fingerprint": by_doc["DOC-2"]["fingerprint"]},
            "DOC-3": {"action": "accept_blank", "reason": "Geotech N/A", "fingerprint": by_doc["DOC-3"]["fingerprint"]},
        }
        ev2 = evaluate_field(SAMPLE_DOCS, field, studio)
        # A required applicable field cannot be bypassed by accepting a blank.
        self.assertEqual(ev2["blocking_count"], 2)
        self.assertEqual(ev2["valid_blanks"], 0)
        # Explicitly changing the field to optional requires fresh review decisions.
        field["requirement"] = "optional"
        fresh = evaluate_field(SAMPLE_DOCS, field, studio)
        for row in fresh["rows"]:
            studio["decisions"]["f-disc"][row["doc_key"]]["fingerprint"] = row["fingerprint"]
        ev2 = evaluate_field(SAMPLE_DOCS, field, studio)
        self.assertEqual(ev2["blocking_count"], 0)
        self.assertEqual(ev2["valid_blanks"], 2)
        self.assertEqual(ev2["completion_pct"], 100.0)
        self.assertEqual({r["doc_key"]: r["value"] for r in ev2["rows"]}["DOC-2"], "N/A")

        # Changing source title triggers STALE_DECISION instead of silently applying old manual decision!
        changed_docs = [dict(r) for r in SAMPLE_DOCS]
        changed_docs[0]["Document Title"] = "Updated Structural Jacket Lifting"
        ev3 = evaluate_field(changed_docs, field, studio)
        self.assertEqual(ev3["stale_decisions"], 1)
        self.assertEqual(ev3["blocking_count"], 1)

        # Persistence round-trip + cycle detection.
        with tempfile.TemporaryDirectory() as td:
            save_studio(Path(td), studio)
            loaded = load_studio(Path(td))
            self.assertEqual(loaded["fields"][0]["heading"], "Work Type")

        cyclic = default_studio_config()
        cyclic["fields"] = [
            {"id": "a", "name": "A", "heading": "ColA", "method": "manual", "depends_on": ["b"]},
            {"id": "b", "name": "B", "heading": "ColB", "method": "manual", "depends_on": ["a"]},
        ]
        with self.assertRaisesRegex(ValueError, "Circular dependency"):
            validate_studio(cyclic)


if __name__ == "__main__":
    unittest.main()
