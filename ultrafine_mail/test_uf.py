"""python -m unittest discover ultrafine_mail   (needs no database, mail or HR access)"""
import json
import tempfile
import unittest
import unittest.mock
from pathlib import Path

import uf_people as people
import uf_report as report
import uf_settings as cfg


def plant(code, area="Mumbai", cons=10, onhand=20, days=15, ratio=5):
    return dict(code=code, name=code, area=area, cons=cons, onhand=onhand, days=days, ratio=ratio, volume=100)


def person(name, role, code="", city=""):
    return dict(name=name, role=role, plant_code=code, city=city)


class Status(unittest.TestCase):
    def check(self, status, **kw):
        p = plant("X", **kw)
        report.classify(p)
        self.assertEqual(p["status"], status)
        return p

    def test_statuses(self):
        p = self.check(["LOW STOCK", "ZERO CONSUMPTION"], cons=0, onhand=0, days=1000, ratio=0)
        self.assertEqual((p["days"], p["group"]), ("No use", 0))
        self.check(["ZERO CONSUMPTION"], cons=0, onhand=6, days=1000, ratio=0)
        self.check(["LOW STOCK"], onhand=12, days=6)
        self.check([], onhand=6, days=7)
        self.assertEqual(self.check(["LOW STOCK"], onhand=0, days=1000)["days"], 0)
        self.check([], days=30)
        self.check([], days=400)   # high stock is not flagged
        self.check(["LOW USE"], ratio=0.9, days=400)


class Names(unittest.TestCase):
    @unittest.mock.patch.object(cfg, "AREA_PEOPLE", {})   # the general rules, without the confirmed exceptions
    def test_matching_never_guesses(self):
        plants = [plant("MU1"), plant("MU2"), plant("PU1", "Pune"), plant("BU3", "Odisha")]
        staff = [person("Pm1", "PM", "MU1"), person("A", "PM", "MU2"), person("B", "PM", "MU2"), person("Wrong City", "PM", "MU1", "Orrisa"),
                 person("Atm1", "ATM", "MU1"), person("Atm2", "ATM", city="Mumbai"),
                 person("Atm3", "ATM", city="Orrisa"), person("Bm", "BM", city="mumbai"), person("By Hand", "PM")]
        unmatched = people.assign(plants, staff, {("PU1", "PM"): "by hand", ("BU3", "PM"): "Left Company"})
        self.assertEqual([p["PM"] for p in plants], ["Pm1", "A / B", "By Hand", "Not assigned"])
        self.assertEqual([p["ATM"] for p in plants], ["Not assigned"] * 3 + ["Atm3"])
        self.assertEqual([p["BM"] for p in plants], ["Bm", "Bm", "Not assigned", "Not assigned"])
        self.assertEqual(plants[0]["area_atms"], ["Atm1", "Atm2"])
        self.assertEqual(len(unmatched), 8)
        self.assertIn("another city", next(u[5] for u in unmatched if u[0] == "MU1" and u[3] == "PM"))
        self.assertIn("Left Company", next(u[5] for u in unmatched if u[0] == "BU3" and u[3] == "PM"))

    def test_confirmed_exceptions(self):
        plants = [plant("HY1", "Hyderabad"), plant("KK1", "Kerala"), plant("AD1", "Gujarat"), plant("BG1", "Bangalore")]
        staff = [person("Someone", "BM", city="Hyderabad"), person("Mohd. Haseeb Khan", "ATM", city="Mumbai"),
                 person("Sagar Anil Mane", "BM", city="Bangalore"), person("Raghu", "BM", city="Bangalore")]
        people.assign(plants, staff, {})
        self.assertEqual([p["BM"] for p in plants], ["", "", "Sagar Anil Mane", "Raghu"])
        self.assertEqual(plants[2]["ATM"], "Mohd. Haseeb Khan")
        odisha = [plant("BU3", "Odisha")]
        people.assign(odisha, [], {})
        self.assertEqual((odisha[0]["BM"], odisha[0]["ATM"]), ("Deepak Kumar Patra", "Not assigned"))

    def test_given_pm_is_used_until_hr_lists_one(self):
        given = {("RA1", "PM"): "Subhadip Mukherjee"}
        for staff, expected in (([], "Subhadip Mukherjee"), ([person("New Pm", "PM", "RA1")], "New Pm")):
            plants = [plant("RA1", "Chhattisgarh")]
            people.assign(plants, staff, given)
            self.assertEqual(plants[0]["PM"], expected)
        plants = [plant("G11", "NCR"), plant("GU9", "NCR")]
        people.assign(plants, [person("Aditya Sharma", "PM", "GU9", "NCR")], {})
        self.assertEqual([p["PM"] for p in plants], ["Aditya Sharma", "Not assigned"])

    def test_dehradun_pm_replaces_the_one_in_hr(self):
        given = {("DD1", "PM"): "Shersingh"}
        for hr_pm, expected in (("Anchal Kushwaha", "Shersingh"), ("New Pm", "New Pm")):
            plants = [plant("DD1", "Uttarakhand")]
            people.assign(plants, [person(hr_pm, "PM", "DD1", "Uttarakhand")], given)
            self.assertEqual(plants[0]["PM"], expected)

    def test_api_failure_uses_saved_names(self):
        def fail():
            raise RuntimeError("down")
        with tempfile.TemporaryDirectory() as d:
            cache = Path(d) / "people.json"
            self.assertEqual(people.get_people(cache, fail)[0], [])
            staff = [person("X", "PM", "MU1")]
            people.get_people(cache, lambda: staff)
            self.assertEqual(people.get_people(cache, fail)[0], staff)

    def test_hr_call_with_and_without_docker(self):
        body = json.dumps({"employees": [
            {"employee_name": "X", "role": "PM", "plant_code": "MU1", "location": "MUM-Uran", "is_active": True},
            {"employee_name": "Gone", "role": "PM", "plant_code": "MU2", "location": "MUM-Uran", "is_active": False}]}).encode()
        full, staff = "http://hr/x?role=PM&role=BM&role=ATM", [person("X", "PM", "MU1", "Mumbai")]
        env = unittest.mock.patch.dict("os.environ", {"ZING_API_URL": "http://hr/x", "ZING_API_KEY": "SECRET"})
        with env, unittest.mock.patch("shutil.which", return_value=None), unittest.mock.patch("urllib.request.urlopen") as call:
            call.return_value.__enter__.return_value.read.return_value = body
            self.assertEqual(people.fetch_zing(), staff)
            self.assertEqual(call.call_args[0][0].full_url, full)
        with env, unittest.mock.patch("shutil.which", return_value="docker"), unittest.mock.patch("subprocess.run") as run:
            run.return_value = unittest.mock.Mock(returncode=0, stdout=body)
            self.assertEqual(people.fetch_zing(), staff)
            self.assertNotIn("SECRET", " ".join(run.call_args[0][0]))   # the key is not in the command line
            self.assertEqual(run.call_args[1]["env"]["ZING_CALL"], full)
            run.return_value = unittest.mock.Mock(returncode=1, stderr=b"HTTP 401")
            self.assertRaisesRegex(RuntimeError, "HTTP 401", people.fetch_zing)

    def test_hr_location_gives_the_area(self):
        for location, area in (("MUM-Uran", "Mumbai"), ("BG - Area Office", "Bangalore"), ("KOL -Kalyani Bypass", "Kolkata"),
                               ("MH- Chh. Sambhaji Nagar", "Aurangabad"), ("MH-Nagpur 1", "Nagpur"), ("KAR-Mangalore", "Mangalore"),
                               ("KAR-Belgaon Dalmia", "Bangalore"), ("TN-Coimbatore 1", "Coimbatore"), ("MH-Nashik", ""),
                               ("Head Office-Ultrafine", ""), ("ROBO - Mumbai", ""), ("RO-Bangalore", ""), ("", "")):
            self.assertEqual(people.location_area(location), area)
        known = {a for a in report.load_areas().values()}
        self.assertLessEqual({*cfg.LOCATION_AREAS.values(), *cfg.LOCATION_PLACES.values()}, known)

    def test_red_cell_shows_first_action(self):
        z, l = report.ZERO, report.LOW
        self.assertEqual(report.action_cell({"status": [l, z], "onhand": 0}), "onhand")
        self.assertEqual(report.action_cell({"status": [l, z], "onhand": 0.2}), "onhand")
        self.assertEqual(report.action_cell({"status": [z], "onhand": 15}), "ratio")
        self.assertEqual(report.action_cell({"status": [l], "onhand": 3}), "onhand")
        self.assertIsNone(report.action_cell({"status": [], "onhand": 30}))

    def test_remarks(self):
        z, l, u = report.ZERO, report.LOW, report.LOW_USE
        for status, cons, before, expected in (([l], 4, True, "Make PO now"), ([l, z], 0, True, "Make PO now"), ([l, z], 0, False, "To explore"),
                                               ([z], 0, True, "Change BOM"), ([z], 0, False, "Change BOM"), ([u], 1, False, "Change BOM"),
                                               ([], 9, False, "")):
            self.assertEqual(report.remark({"status": status, "cons": cons}, before), expected)

    def test_middle_names_are_dropped(self):
        for name, expected in (("Rakesh Kumar Dikshit", "Rakesh Dikshit"), ("Yogish K A", "Yogish K A"), ("M Kamaraju Reddy", "M Kamaraju Reddy"),
                               ("Md Alfaz Layek", "Md Alfaz Layek"), ("Jeevan Vitthal Walekar / Sumit Singh", "Jeevan Walekar / Sumit Singh"),
                               ("Not assigned", "Not assigned"), ("", "")):
            self.assertEqual(report.short_name(name), expected)

    def test_plants_run_from_lowest_kg_m3(self):
        rows = [("A", 2, 34.9, 42), ("B", 2, 16.5, 35), ("C", 1, 0, 38), ("D", 0, 7, 2), ("E", 0, 0, 1), ("F", 0, 0, 0)]
        plants = [{"area": "X", "name": n, "group": g, "ratio": r, "onhand": o, "cons": 1} for n, g, r, o in rows]
        self.assertEqual([p["name"] for p in report.by_area([{**p, "ATM": "Amy", "area_atms": ["Amy"]} for p in plants])["X"]], list("FEDCBA"))


class Storage(unittest.TestCase):
    def test_silo_godown_and_unknown(self):
        for given, shown in ((100, 100.0), ("Godown 30 MT", "Godown 30"), ("Silo - 10 MT\nGodown - 50 MT", "Silo 10\nGodown 50"),
                             ("Godown 20 MT and Silo 16 MT", "Silo 16\nGodown 20"), ("No UF silo", report.NO_SILO),
                             ("Missing", report.TO_VERIFY), (None, report.TO_VERIFY)):
            self.assertEqual(report.storage(given), shown)
        self.assertRaises(ValueError, report.storage, "ask plant")


class AreaOrder(unittest.TestCase):
    def test_areas_of_one_atm_are_together_and_unassigned_last(self):
        def plant(area, atm):
            return {"area": area, "ATM": atm, "area_atms": [] if atm == cfg.NOT_ASSIGNED else [atm],
                    "group": 2, "ratio": 1, "onhand": 1, "name": area}
        ps = [plant("A", cfg.NOT_ASSIGNED), plant("B", "Zed"), plant("C", "Amy"), plant("D", "Zed"), plant("E", "Amy")]
        self.assertEqual(list(report.by_area(ps)), ["C", "E", "B", "D", "A"])
        with unittest.mock.patch.object(cfg, "ATM_ORDER", ("Zed",)):
            self.assertEqual(list(report.by_area(ps)), ["B", "D", "C", "E", "A"])
        with unittest.mock.patch.object(cfg, "AREAS_BELOW", {"C": ("A", "Missing"), "Missing": ("B",)}):
            self.assertEqual(list(report.by_area(ps)), ["C", "A", "E", "B", "D"])


if __name__ == "__main__":
    unittest.main()
