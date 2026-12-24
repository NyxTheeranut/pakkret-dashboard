"""Tests for the parts of update_territory_sheet.py that decide what reaches (or leaves) the Sheet.
Run: python3 -m unittest discover -s sync -p "test_*.py"
Uses only made-up rows and a tiny temporary xlsx, never the real source files."""
import sys
import tempfile
import unittest
from datetime import date
from unittest import mock
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
import update_territory_sheet as u  # noqa: E402


def rtr_month(sheet_name, day):
    return {"sheetName": sheet_name, "label": sheet_name, "rowCount": 0, "stores": [],
            "cmRollup": {}, "daily": {day: {"ga": 1}}}


def tables_for(key):
    return {f"{key}-meta": {"headers": ["field", "value"], "rows": []}}


class MonthYear(unittest.TestCase):
    def test_sheet_without_year_takes_the_year_of_its_data(self):
        d = u.parse_sheet_date("Oct")
        self.assertEqual(u.month_year({"daily": {"20261031": {}}}, d, 2027), 2026)

    def test_year_in_sheet_name_wins(self):
        d = u.parse_sheet_date("Sep.26")
        self.assertEqual(u.month_year({"daily": {}}, d, 2027), 2026)


class BuildPayloadRetention(unittest.TestCase):
    def test_a_q4_sheet_run_in_january_keeps_real_months(self):
        existing_keys = [f"rtr-2026-{m:02d}" for m in range(6, 12)]  # Jun..Nov 2026
        existing_tables = {}
        for k in existing_keys:
            existing_tables.update(tables_for(k))
        january = mock.Mock(wraps=date)
        january.today.return_value = date(2027, 1, 5)
        with mock.patch.object(u, "date", january):
            payload = u.build_payload(
                [rtr_month("Dec", "20261231")], [], [],
                existing_tables=existing_tables,
                existing_meta={"rtr_months": existing_keys, "sev_months": []},
            )
        self.assertEqual(payload["meta"]["rtr_months"],
                         [f"rtr-2026-{m:02d}" for m in range(7, 13)])
        self.assertEqual(payload["deleteTabs"], ["rtr-2026-06-meta"])
        self.assertFalse(any(t.startswith("rtr-2027") for t in payload["tables"]))


class KpiSetupTargets(unittest.TestCase):
    def test_reads_every_month_block_in_one_header_row(self):
        rows = [
            [None, "Target GA (Oct)", None, None, "Target GA (Nov)", None, None],
            ["COM_Name", "Mass + Migrant", "Tourist", "Total GA", "Mass + Migrant", "Tourist", "Total GA"],
            ["Com A", 10, 5, 15, 20, 0, 20],
            ["Com B", 4, 0, 4, 6, 1, 7],
        ]
        got = u.parse_kpi_setup_targets(rows, name_col="com_name")
        self.assertEqual(got["oct"]["Com A"]["total"], 15)
        self.assertEqual(got["nov"]["Com A"]["total"], 20)
        self.assertEqual(got["nov"]["Com B"]["tourist"], 1)


class TiersWithoutTourist(unittest.TestCase):
    def test_tourist_rows_count_in_tiers_but_not_in_tiers_mm(self):
        header = ["PARTNER_CODE", "PARTNER_NAME", "GA", "GROUP_SIM", "D_CLUSTER", "TM_KEY_DAY", "AP1D_300UP"]
        rows = [header,
                ["S1", "Shop", 5, "MASS", "Pak Kret", "20261101", 2],
                ["S1", "Shop", 9, "TOURIST", "Pak Kret", "20261101", 7]]
        got = u.aggregate_rtr_sheet(rows, {}, {"S1": "Cm A"}, {})
        s = got["stores"][0]
        self.assertEqual(s["tiers"][7], 9)
        self.assertEqual(s["tiersMM"][7], 2)
        table = u.build_rtr_month_tables({"sheetName": "Nov", "label": "Nov 2026", "rowCount": 2,
                                          "stores": got["stores"], "cmRollup": {}})
        hdr = table["stores"]["headers"]
        self.assertEqual(table["stores"]["rows"][0][hdr.index("tierMM_300+")], 2)
        self.assertEqual(len(hdr), len(table["stores"]["rows"][0]))


class SevCmSummaryByMonth(unittest.TestCase):
    def test_each_file_fills_its_own_month_only(self):
        by_month = {"202610": {"Cm A": {"ga": 1003, "m1": 162657}},
                    "202611": {"Cm A": {"ga": 1092, "m1": 166100}}}
        targets = {"202610": {"Cm A": {"ga": 1003, "m1": 0}}}  # Oct GA from LE, no M1
        u.merge_cm_ga_summaries(targets, by_month, "202611")
        self.assertEqual(targets["202610"]["Cm A"], {"ga": 1003, "m1": 162657})
        self.assertEqual(targets["202611"]["Cm A"], {"ga": 1092, "m1": 166100})

    def test_file_without_month_counts_as_newest(self):
        targets = {}
        u.merge_cm_ga_summaries(targets, {None: {"Cm A": {"ga": 5, "m1": 9}}}, "202611")
        self.assertEqual(targets, {"202611": {"Cm A": {"ga": 5, "m1": 9}}})


class RoutingNewStores(unittest.TestCase):
    def test_a_store_only_the_routing_sheet_lists_is_added_with_both_codes(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "routing.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "RTR_Route"
            ws.append(["Dtac code", "True code", "Retailer Name", "Cluster", "COM", "CM", "อำเภอ"])
            ws.append(["D1", "T1", "Old Shop", "Pak Kret", "Com A", "Cm A", "ปากเกร็ด"])
            ws.append(["D2", "T2", "New Shop", "Pak Kret", "Com B", "Cm B", "ปากเกร็ด"])
            ws.append(["D3", "T3", "Other Area", "Bang Bua Thong", "Com C", "Cm C", ""])
            wb.save(path)

            code_to_canonical = {"D1": "D1", "T1": "D1"}
            new_stores = {}
            _, to_com, to_cm = u.extract_routing_overrides(path, code_to_canonical, new_stores)

        self.assertEqual(list(new_stores), ["D2"])
        self.assertEqual(new_stores["D2"]["name"], "New Shop")
        self.assertEqual(code_to_canonical["T2"], "D2")
        self.assertEqual(to_com["D2"], "Com B")
        self.assertEqual(to_cm["D2"], "Cm B")
        self.assertNotIn("D3", code_to_canonical)


class ClosedStores(unittest.TestCase):
    def test_routing_group_is_read_and_close_hides_only_without_sales(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "routing.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "RTR_Route"
            ws.append(["Dtac code", "True code", "Retailer Name", "Cluster", "COM", "CM", "Group \nTiers By BW"])
            ws.append(["D1", "T1", "Shop", "Pak Kret", "Com A", "Cm A", "Defend"])
            ws.append(["D2", "T2", "Gone", "Pak Kret", "Com A", "Cm A", " Close "])
            ws.append(["D3", "T3", "Moved", "Mueang Nonthaburi", "Com X", "Cm X", "Activate"])
            ws.append(["D4", "T4", "No tier", "Pak Kret", "Com A", "Cm A", None])
            wb.save(path)
            groups = {}
            u.extract_routing_overrides(path, {"D1": "D1", "D2": "D2", "D3": "D3", "D4": "D4"}, {}, groups)
        # a store in another cluster or without a tier still gets a key; only a store the sheet
        # no longer lists at all (D5) is missing, which the publish step reads as Close
        self.assertEqual(groups, {"D1": "Defend", "D2": "Close", "D3": "", "D4": ""})
        self.assertTrue(u.is_hidden_closed(groups["D2"], 0))
        self.assertFalse(u.is_hidden_closed(groups["D2"], 3))
        self.assertFalse(u.is_hidden_closed(groups["D1"], 0))

    def test_closed_7_11_store_leaves_only_months_without_sales_or_target(self):
        def store(code, ga, target=0):
            bm = dict(u.ZERO_SEV_MONTH, ga=ga, simTypes={})
            return {"code": code, "name": code, "cm": "Cm A", "ae": "", "khet": "", "fyai": "", "gm": "",
                    "district": "", "closed": True, "daily": {}, "byMonth": {"202612": bm},
                    "targetByMonth": {"202612": target}}
        rows = u.build_sev_month_tables("202612", [store("sold", 4), store("idle", 0), store("owed", 0, 5)])
        self.assertEqual([r[0] for r in rows["stores"]["rows"]], ["sold", "owed"])

    def test_sev_close_status_is_collected_from_a_header_below_row_one(self):
        rows = [[None], [None, None], ["PARTNER_CODE", "Status"], ["71", "Open"], ["72", "Close"], ["73", "Renovate"]]
        closed = set()
        u.collect_closed_codes(rows, closed)
        self.assertEqual(closed, {"72"})


class RoutingComByPeriod(unittest.TestCase):
    def test_newest_com_column_is_read_and_its_cm_follows_it(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "routing.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "RTR_Route"
            ws.append(["Dtac code", "True code", "Retailer Name", "Cluster", "CM", "COM (Oct-Nov)", "COM (Dec.26)", "CM", "Com. Flash Sales"])
            ws.append(["D1", "T1", "Shop", "Pak Kret", "Old Cm", "Com Old", "Com New", "Cm New", 500])
            wb.save(path)
            _, to_com, to_cm = u.extract_routing_overrides(path, {"D1": "D1"}, {})
        self.assertEqual(to_com, {"D1": "Com New"})
        self.assertEqual(to_cm, {"D1": "Cm New"})


class TvsNow(unittest.TestCase):
    def test_login_yes_counted_per_store_and_month_with_com_targets(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "routing.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "TVS_as of12Dec"
            ws.append(["FUNNEL_GROUP", "TM_KEY_DATE", "TM_KEY_MONTH", "PARTNER_CODE"])
            ws.append(["Login-Yes", date(2026, 12, 3), "2026/12", "T1"])
            ws.append(["Login-Yes", date(2026, 12, 9), "2026/12", "D1"])
            ws.append(["Login-No", date(2026, 12, 12), "2026/12", "D1"])
            ws.append(["Login-Yes", date(2026, 12, 5), "2026/12", "OTHER"])
            tg = wb.create_sheet("TG Final")
            tg.append([None, "Name", "TVS now Ent.\n(RTR)\nTarget"])
            tg.append([None, "Com A", 41.5])
            wb.save(path)
            counts, last, targets = u.extract_tvs(path, {"D1": "D1", "T1": "D1"})
        self.assertEqual(counts, {"202612": {"D1": 2}})
        self.assertEqual(last, {"202612": 12})
        self.assertEqual(targets, {"Com A": 41.5})


class RoutingPicksNewestPeriod(unittest.TestCase):
    def test_next_quarter_wins_although_its_name_sorts_first(self):
        with tempfile.TemporaryDirectory() as tmp:
            for name in ("RTR_Commit Routing Q42026.xlsx", "RTR_Commit Routing Q12027.xlsx"):
                wb = openpyxl.Workbook()
                wb.active.title = "RTR_Route"
                wb.save(Path(tmp) / name)
            self.assertEqual(u._find_routing_workbook(Path(tmp)).name, "RTR_Commit Routing Q12027.xlsx")


class FetchSkipsClosedMonths(unittest.TestCase):
    def test_only_months_before_last_month_count_as_closed(self):
        import fetch_links as f
        dec = date(2026, 12, 2)
        self.assertTrue(f.is_settled("AE Monitoring_Oct'26.xlsx", dec))
        self.assertTrue(f.is_settled("Commit Target GA Mass_Migrant _Q226 (1).xlsx", dec))
        self.assertFalse(f.is_settled("AE Monitoring_Nov'26.xlsx", dec))
        self.assertFalse(f.is_settled("RTR_Commit Routing Q42026.xlsx", dec))
        self.assertFalse(f.is_settled("7-Eleven Store Database.xlsx", dec))
        self.assertTrue(f.is_settled("AE Monitoring_Nov'26.xlsx", date(2027, 1, 5)))
        # a name without a month takes its folder's month
        self.assertTrue(f.is_settled("7-Eleven Store Database.xlsx", dec, "Sep 26"))
        self.assertFalse(f.is_settled("7-Eleven Store Database.xlsx", dec, "Nov 26"))
        self.assertFalse(f.is_settled("7-Eleven Store Database.xlsx", dec, "7-11"))


class MappingStoreMergeTest(unittest.TestCase):
    """Dtac/True code merge across mapping sheets (parse_mapping_sheets)."""
    HEADER = ["Dtac", "True", "Retailer Name", "Cluster", "CM"]

    def sheet(self, *rows):
        cl = "x " + u.TARGET_CLUSTER_KEYWORD
        return [self.HEADER] + [[d, t, "shop", cl, "CM A"] for d, t in rows]

    def test_stores_one_sheet_lists_apart_stay_apart(self):
        # newest sheet: two stores; an older sheet pairs D1 with D2's True code T2
        res = u.parse_mapping_sheets([self.sheet(("D1", "T1"), ("D2", "T2")), self.sheet(("D1", "T2"))])
        code_to_canonical, canonical_to_cm = res[0], res[1]
        self.assertEqual(code_to_canonical["D2"], "D2")
        self.assertEqual(code_to_canonical["T2"], "D2")
        self.assertIn("D1", canonical_to_cm)
        self.assertIn("D2", canonical_to_cm)

    def test_changed_dtac_code_still_merges(self):
        # one store whose Dtac code changed between sheets (never listed together): one store
        res = u.parse_mapping_sheets([self.sheet(("D1", "T1")), self.sheet(("D2", "T1"))])
        code_to_canonical, canonical_to_cm = res[0], res[1]
        self.assertEqual(code_to_canonical["D1"], "D2")
        self.assertNotIn("D1", canonical_to_cm)


if __name__ == "__main__":
    unittest.main()
