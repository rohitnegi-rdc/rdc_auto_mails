"""Ultrafine report: all cut-offs, colours, names and file names in one place."""
from pathlib import Path

DATA = Path(__file__).resolve().parent / "data"

# ---- Cut-offs ----
LOW_STOCK_MT = 6        # onhand below this = LOW STOCK
LOW_STOCK_DAYS = 7      # onhand days below this = LOW STOCK (only where there is consumption)
# No high-stock flag: stock is meant to be high (Ruchit Jain, 28-Dec-2026).
LOW_USE_KG_M3 = 1       # below this = LOW USE
GOOD_USE_KG_M3 = 3      # this or more = green; between LOW_USE and this = yellow

MAX_HTML_BYTES = 90_000   # Gmail cuts off emails at about 102 KB

# ---- Files ----
AREA_FILE = DATA / "plant_areas.csv"        # plant_code, area (editable)
PEOPLE_FILE = DATA / "people_mapping.csv"   # plant_code, role, name (editable, wins over Zing HR)
SILO_FILE = DATA / "Ultrafine Silo Capacity - Plant wise.xlsx"   # storage capacity by plant; edit the yellow column there
STORAGE_TO_VERIFY_AREAS = {"Uttar Pradesh"}   # shown as "To verify" until the yellow column is filled
STORAGE_CONFIRMED = {"DL3": "Godown 30 MT"}   # told by the user, 30-Dec-2026; the yellow column wins if it is filled
# Areas are grouped by ATM, in this order. ATMs not listed come next (A to Z); areas without an ATM come last.
ATM_ORDER = ("Abhishek NS", "Jilu Elias", "Anantha Vamshider Reddy", "Gaurav Rajesh Tiwari", "Mohd. Haseeb Khan", "Mehul Rathore",
             "Nalamati Srinivasa Rao", "Naveen Chandar V", "Syed Mohammad Faiz Akhtar", "Nirdosh Jain")
# These areas are placed right below the named area instead.
AREAS_BELOW = {"Hyderabad and Andhra Pradesh": ("Odisha", "Jharkhand")}
HISTORY_MONTHS = 3      # low stock, and no consumption now or in this many earlier months = "To explore"

# ---- Remarks ----
MAKE_PO, CHANGE_BOM, EXPLORE = "Make PO now", "Change BOM", "To explore"

# Zing HR city spelling -> name shown in the report
AREA_NAMES = {"Chattisgarh": "Chhattisgarh", "Orrisa": "Odisha", "UP": "Uttar Pradesh"}

# The HR API sends "location" ("MUM-Uran"), not a city. The part before the dash gives the area.
# A location that is not covered here is not guessed: the person is listed in the run output.
LOCATION_AREAS = {
    "AP": "Andhra Pradesh", "ASM": "Assam", "BG": "Bangalore", "BHR": "Bihar", "CHA": "Chhattisgarh", "CHE": "Chennai",
    "GOA": "Goa", "GUJ": "Gujarat", "HYD": "Hyderabad", "JHA": "Jharkhand", "JK": "Jammu", "KER": "Kerala",
    "KOL": "Kolkata", "MP": "Madhya Pradesh", "MUM": "Mumbai", "NCR": "NCR", "ODI": "Odisha", "PB": "Punjab",
    "PUN": "Pune", "RAJ": "Rajasthan", "UP": "Uttar Pradesh", "UTR": "Uttarakhand",
}
# These codes cover several areas, so the place after the dash decides (first words of it).
LOCATION_PLACES = {
    ("KAR", "Mangalore"): "Mangalore", ("KAR", "Belgaon"): "Bangalore",
    ("MH", "Nagpur"): "Nagpur", ("MH", "Chh. Sambhaji Nagar"): "Aurangabad",
    ("TN", "Coimbatore"): "Coimbatore", ("TN", "Trichy"): "Trichy",
}

# The HR API answers only inside this Docker network, so the names are fetched in a short-lived container.
HR_DOCKER_NETWORK = "rdc-hr-platform_hr"
HR_DOCKER_IMAGE = "python:3.12-slim"

# Areas shown together in the report. BM and ATM are still matched on the separate areas.
AREA_GROUPS = {
    "Bangalore": "Bengaluru and Mangalore", "Mangalore": "Bengaluru and Mangalore",
    "Hyderabad": "Hyderabad and Andhra Pradesh", "Andhra Pradesh": "Hyderabad and Andhra Pradesh",
    "Pune": "Pune & Sambhaji Nagar", "Aurangabad": "Pune & Sambhaji Nagar",
}

NOT_ASSIGNED = "Not assigned"

# ---- Exceptions to the HR master, confirmed by Ruchit Jain on 28-Dec-2026 ----
# These areas have no BM: the email shows only PM and ATM, and the BM column in the Excel stays blank.
NO_BM_AREAS = {"Hyderabad", "Andhra Pradesh", "Kerala", "Assam", "Aurangabad"}   # Aurangabad = Sambhaji Nagar
PERSON_AREA = {"Sagar Anil Mane": "Gujarat"}                # HR has the wrong city (Bangalore)
PERSON_PLANT = {"Aditya Sharma": "G11"}                     # HR has the wrong plant code (GU9); works at Manesar
# HR (copy of 08-Dec-2026) lists these PMs at the plant; the PM in people_mapping.csv is shown instead (Ruchit Jain, 31-Dec-2026).
HR_PM_REPLACED = {("DD1", "Anchal Kushwaha"), ("GJ2", "Johnson Gautam"), ("CH1", "Vigneshwaran C")}
# Not in the HR copy of 08-Dec-2026. Remove a name once HR lists the person, or when they leave.
NOT_IN_HR_BUT_SHOWN = {
    "Deepak Kumar Patra",
    # Plant Managers given by Ruchit Jain on 29-Dec-2026; their plants are in people_mapping.csv
    "Rajan Mishra", "Rahul Gupta", "Md Alfaz Layek", "Abhilash M Nair", "Shagun Pathak", "Shashikant Jadhav",
    "Rakesh Sharma", "Shersingh", "Rajender Laxminarayana Siripuram", "Silambarasan T", "Vegi Naresh Kumar",
    "Awanit Kumar", "Subhadip Mukherjee", "Nikhil Chaturvedi",
    "Abhijit Sanjay Pawar", "Pugazhenthi S",   # given on 31-Dec-2026
}
AREA_PEOPLE = {                                             # the one person for the whole area
    ("Coimbatore", "BM"): "Premkumar G",
    ("Trichy", "BM"): "Premkumar G",
    ("Jammu", "BM"): "Aditya Singhal",
    ("Nagpur", "BM"): "Kuntal Kumar Haldar",
    ("Odisha", "BM"): "Deepak Kumar Patra",
    ("Rajasthan", "BM"): "Amit Gurtoo",
    ("Mumbai", "ATM"): "Gaurav Rajesh Tiwari",
    ("Gujarat", "ATM"): "Mohd. Haseeb Khan",
    ("Nagpur", "ATM"): "Mohd. Haseeb Khan",
    ("Madhya Pradesh", "ATM"): "Mohd. Haseeb Khan",
    ("Chhattisgarh", "ATM"): "Mohd. Haseeb Khan",
    ("Goa", "ATM"): "Mohd. Haseeb Khan",
    ("NCR", "ATM"): "Syed Mohammad Faiz Akhtar",
    ("Jammu", "ATM"): "Syed Mohammad Faiz Akhtar",
    ("Rajasthan", "ATM"): "Syed Mohammad Faiz Akhtar",
    ("Uttar Pradesh", "ATM"): "Syed Mohammad Faiz Akhtar",
    ("Uttarakhand", "ATM"): "Syed Mohammad Faiz Akhtar",
    ("Andhra Pradesh", "ATM"): "Anantha Vamshider Reddy",
    ("Assam", "ATM"): "Nalamati Srinivasa Rao",
    ("Bihar", "ATM"): "Nalamati Srinivasa Rao",
    ("Trichy", "ATM"): "Naveen Chandar V",
    ("Coimbatore", "ATM"): "Naveen Chandar V",
    ("Aurangabad", "ATM"): "Mehul Rathore",
    ("Mangalore", "ATM"): "Abhishek NS",
    # Odisha and Jharkhand have no ATM.
}
PRODUCTS = ["ULTPOZ100", "ULTFNE", "MSILICA"]

# label -> (text colour, background)
STATUS_COLOURS = {
    "LOW STOCK": ("#FFFFFF", "#C00000"),
    "ZERO CONSUMPTION": ("#FFFFFF", "#5B3F9E"),
    "LOW USE": ("#1F3864", "#CFE0F5"),
}
ROW_TINT = {"LOW STOCK": "#F9CFCF", "ZERO CONSUMPTION": "#DDD3F3"}
# One red cell shows what to act on first: Onhand = send stock (low stock), kg/m3 = start using the stock (zero consumption).
ACTION_CELL = "#E57373"
# Short names in the Excel for people known by another part of their name (as Ruchit Jain writes them).
# Everyone else: first and last name.
SHORT_NAMES = {
    "Syed Mohammad Faiz Akhtar": "Faiz Akhtar",
    "Mohd. Haseeb Khan": "Haseeb Khan",
    "Anantha Vamshider Reddy": "Vamshider Anantha",
    "Nalamati Srinivasa Rao": "Srinivasa Nalamati",
}
