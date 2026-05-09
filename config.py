
EMPLOYEES = [
    "Serman", "Vignesh", "Anand", "Sandeep", "Dinesh",
    "Shreya", "Nithish", "Ganesh", "Anil", "Daya",
    "Deepak", "Rahul"
]

SHIFT_INFO = {
    "M":   {"time": "06:00 - 15:00", "color": "F4B6E5"},  # Pink
    "E":   {"time": "11:30 - 20:30", "color": "8EF0F7"},  # Cyan
    "A":   {"time": "13:30 - 22:30", "color": "F7E96B"},  # Yellow
    "N":   {"time": "21:30 - 06:30", "color": "4F81BD"},  # Blue
    "OFF": {"time": "Weekly off",    "color": "6DDB5A"},  # Green
}

DAYS = 7

# Per-day coverage for working shifts (OFF is distributed freely to hit 2 per employee)
COVERAGE = {
    "M": 1,
    "E": 1,
    "A": 6,
    "N": 2,
}

# Employees not allowed on night shift
NO_NIGHT = {"Anil"}

# Fixed weekly offs (day indices 0=Mon ... 6=Sun)
FIXED_OFFS = {
    "Serman": [5, 6],  # Sat, Sun
}

# State file to track current week start
STATE_FILE = "rota_state.json"
OUTPUT_FILE = "rota.xlsx"

SHIFTS = list(SHIFT_INFO.keys())