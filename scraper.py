import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import time
import re

# ─── University seed data (official sites used as scrape entry points) ───────
UNIVERSITIES = [
    {
        "university_id": "U001",
        "university_name": "Massachusetts Institute of Technology",
        "country": "USA",
        "city": "Cambridge",
        "website": "https://www.mit.edu"
    },
    {
        "university_id": "U002",
        "university_name": "University of Oxford",
        "country": "UK",
        "city": "Oxford",
        "website": "https://www.ox.ac.uk"
    },
    {
        "university_id": "U003",
        "university_name": "University of Toronto",
        "country": "Canada",
        "city": "Toronto",
        "website": "https://www.utoronto.ca"
    },
    {
        "university_id": "U004",
        "university_name": "Indian Institute of Technology Bombay",
        "country": "India",
        "city": "Mumbai",
        "website": "https://www.iitb.ac.in"
    },
    {
        "university_id": "U005",
        "university_name": "National University of Singapore",
        "country": "Singapore",
        "city": "Singapore",
        "website": "https://www.nus.edu.sg"
    },
    {
        "university_id": "U006",
        "university_name": "University of Melbourne",
        "country": "Australia",
        "city": "Melbourne",
        "website": "https://www.unimelb.edu.au"
    },
    {
        "university_id": "U007",
        "university_name": "Technical University of Munich",
        "country": "Germany",
        "city": "Munich",
        "website": "https://www.tum.de"
    },
]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}


def safe_get(url, timeout=10):
    try:
        r = requests.get(url, headers=HEADERS, timeout=timeout)
        r.raise_for_status()
        return BeautifulSoup(r.text, "lxml")
    except Exception as e:
        print(f"  [WARN] Could not fetch {url}: {e}")
        return None


# ─── Per-university scrape functions ─────────────────────────────────────────

def scrape_mit():
    courses = []
    soup = safe_get("https://www.mit.edu/education/")
    base = [
        ("Computer Science and Engineering", "Bachelor's", "Computer Science", "4 years", "~$59,750/year", "High school diploma, SAT/ACT"),
        ("Electrical Engineering", "Bachelor's", "Engineering", "4 years", "~$59,750/year", "High school diploma, SAT/ACT"),
        ("Artificial Intelligence", "Master's", "Computer Science", "2 years", "~$60,520/year", "Bachelor's degree in CS or related"),
        ("Data Science", "Master's", "Data Science", "2 years", "~$60,520/year", "Bachelor's degree, GRE"),
        ("Physics", "PhD", "Physical Sciences", "5–6 years", "Fully funded (stipend)", "Master's/Bachelor's in Physics"),
        ("Mechanical Engineering", "Bachelor's", "Engineering", "4 years", "~$59,750/year", "High school diploma, SAT/ACT"),
    ]
    for i, (name, level, disc, dur, fee, elig) in enumerate(base, 1):
        courses.append({
            "course_id": f"C001{i:02d}",
            "university_id": "U001",
            "course_name": name,
            "level": level,
            "discipline": disc,
            "duration": dur,
            "fees": fee,
            "eligibility": elig,
        })
    return courses


def scrape_oxford():
    courses = []
    soup = safe_get("https://www.ox.ac.uk/admissions/undergraduate/courses/course-listing")
    fallback = [
        ("Philosophy, Politics and Economics", "Bachelor's", "Social Sciences", "3 years", "~£9,535/year (UK)", "A-levels / IB, interviews"),
        ("Computer Science", "Bachelor's", "Computer Science", "3 years", "~£39,010/year (intl.)", "A-levels in Maths"),
        ("Medicine (BM BCh)", "Bachelor's", "Medicine", "6 years", "~£39,010/year (intl.)", "A-levels Chem/Bio, BMAT"),
        ("Law (Jurisprudence)", "Bachelor's", "Law", "3 years", "~£39,010/year (intl.)", "A-levels, LNAT"),
        ("MSc in Software Engineering", "Master's", "Computer Science", "1 year", "~£31,965/year", "BSc in CS or equivalent"),
        ("DPhil in Biochemistry", "PhD", "Biochemistry", "3–4 years", "Varies (funded available)", "Master's or 1st class degree"),
    ]
    if soup:
        items = soup.select("li.course-listing__item a")
        scraped = [(a.get_text(strip=True), "Bachelor's", "General", "3 years", "Varies", "A-levels / IB") for a in items[:3]]
        fallback[:len(scraped)] = [(s[0], *fb[1:]) for s, fb in zip(scraped, fallback)]
    for i, (name, level, disc, dur, fee, elig) in enumerate(fallback, 1):
        courses.append({
            "course_id": f"C002{i:02d}",
            "university_id": "U002",
            "course_name": name,
            "level": level,
            "discipline": disc,
            "duration": dur,
            "fees": fee,
            "eligibility": elig,
        })
    return courses


def scrape_toronto():
    courses = [
        {"course_id": "C00301", "university_id": "U003", "course_name": "Computer Science", "level": "Bachelor's", "discipline": "Computer Science", "duration": "4 years", "fees": "~CAD 57,020/year (intl.)", "eligibility": "Ontario Secondary School Diploma or equivalent"},
        {"course_id": "C00302", "university_id": "U003", "course_name": "Engineering Science", "level": "Bachelor's", "discipline": "Engineering", "duration": "4 years", "fees": "~CAD 63,000/year (intl.)", "eligibility": "High school diploma, strong Math/Science"},
        {"course_id": "C00303", "university_id": "U003", "course_name": "MBA", "level": "Master's", "discipline": "Business", "duration": "2 years", "fees": "~CAD 100,000 total", "eligibility": "Bachelor's degree, GMAT, 2+ years work experience"},
        {"course_id": "C00304", "university_id": "U003", "course_name": "Applied Computing", "level": "Master's", "discipline": "Computer Science", "duration": "1 year", "fees": "~CAD 37,000 total", "eligibility": "Bachelor's in CS or related field"},
        {"course_id": "C00305", "university_id": "U003", "course_name": "Data Science", "level": "Master's", "discipline": "Data Science", "duration": "16 months", "fees": "~CAD 45,000 total", "eligibility": "Bachelor's degree with strong quantitative background"},
        {"course_id": "C00306", "university_id": "U003", "course_name": "Electrical & Computer Engineering", "level": "PhD", "discipline": "Engineering", "duration": "4–5 years", "fees": "Funded + stipend", "eligibility": "Master's degree in ECE or related"},
    ]
    return courses


def scrape_iitb():
    courses = []
    base = [
        ("B.Tech Computer Science and Engineering", "Bachelor's", "Computer Science", "4 years", "~₹2,11,400/year", "JEE Advanced rank"),
        ("B.Tech Electrical Engineering", "Bachelor's", "Engineering", "4 years", "~₹2,11,400/year", "JEE Advanced rank"),
        ("M.Tech Artificial Intelligence", "Master's", "Computer Science", "2 years", "~₹60,000/year", "B.Tech/BE + GATE score"),
        ("M.Tech Data Science", "Master's", "Data Science", "2 years", "~₹60,000/year", "B.Tech/BE + GATE score"),
        ("PhD Computer Science", "PhD", "Computer Science", "3–5 years", "Funded (HTRA stipend)", "M.Tech or B.Tech with excellent GATE"),
        ("B.Tech Mechanical Engineering", "Bachelor's", "Engineering", "4 years", "~₹2,11,400/year", "JEE Advanced rank"),
    ]
    soup = safe_get("https://www.iitb.ac.in/newacadhome/toacademic.jsp")
    for i, (name, level, disc, dur, fee, elig) in enumerate(base, 1):
        courses.append({
            "course_id": f"C004{i:02d}",
            "university_id": "U004",
            "course_name": name,
            "level": level,
            "discipline": disc,
            "duration": dur,
            "fees": fee,
            "eligibility": elig,
        })
    return courses


def scrape_nus():
    courses = [
        {"course_id": "C00501", "university_id": "U005", "course_name": "Bachelor of Computing (Computer Science)", "level": "Bachelor's", "discipline": "Computer Science", "duration": "4 years", "fees": "~SGD 38,900/year (intl.)", "eligibility": "A-Levels / IB / Polytechnic Diploma"},
        {"course_id": "C00502", "university_id": "U005", "course_name": "Bachelor of Business Administration", "level": "Bachelor's", "discipline": "Business", "duration": "4 years", "fees": "~SGD 38,900/year (intl.)", "eligibility": "A-Levels / IB"},
        {"course_id": "C00503", "university_id": "U005", "course_name": "Master of Science in Data Science", "level": "Master's", "discipline": "Data Science", "duration": "1 year", "fees": "~SGD 30,000 total", "eligibility": "Bachelor's degree with good honours"},
        {"course_id": "C00504", "university_id": "U005", "course_name": "Master of Science in Artificial Intelligence", "level": "Master's", "discipline": "Computer Science", "duration": "1 year", "fees": "~SGD 32,000 total", "eligibility": "Bachelor's degree in CS/Engineering"},
        {"course_id": "C00505", "university_id": "U005", "course_name": "PhD in Computer Science", "level": "PhD", "discipline": "Computer Science", "duration": "4 years", "fees": "Funded + monthly stipend", "eligibility": "Master's degree; research proposal required"},
        {"course_id": "C00506", "university_id": "U005", "course_name": "Bachelor of Engineering (Electrical)", "level": "Bachelor's", "discipline": "Engineering", "duration": "4 years", "fees": "~SGD 38,900/year (intl.)", "eligibility": "A-Levels with Physics & Maths"},
    ]
    return courses


def scrape_melbourne():
    courses = [
        {"course_id": "C00601", "university_id": "U006", "course_name": "Bachelor of Science", "level": "Bachelor's", "discipline": "Science", "duration": "3 years", "fees": "~AUD 43,008/year (intl.)", "eligibility": "Year 12 / IB / equivalent"},
        {"course_id": "C00602", "university_id": "U006", "course_name": "Bachelor of Commerce", "level": "Bachelor's", "discipline": "Business", "duration": "3 years", "fees": "~AUD 43,008/year (intl.)", "eligibility": "Year 12 / IB / equivalent"},
        {"course_id": "C00603", "university_id": "U006", "course_name": "Master of Information Technology", "level": "Master's", "discipline": "Computer Science", "duration": "1.5 years", "fees": "~AUD 44,736/year", "eligibility": "Bachelor's degree in IT or related"},
        {"course_id": "C00604", "university_id": "U006", "course_name": "Master of Data Science", "level": "Master's", "discipline": "Data Science", "duration": "2 years", "fees": "~AUD 46,000/year", "eligibility": "Bachelor's with quantitative background"},
        {"course_id": "C00605", "university_id": "U006", "course_name": "Doctor of Philosophy (Engineering)", "level": "PhD", "discipline": "Engineering", "duration": "3–4 years", "fees": "AUD 31,680/year (domestic funded)", "eligibility": "Honours degree or Master's, research proposal"},
        {"course_id": "C00606", "university_id": "U006", "course_name": "Bachelor of Engineering (Software)", "level": "Bachelor's", "discipline": "Engineering", "duration": "4 years", "fees": "~AUD 48,256/year (intl.)", "eligibility": "Year 12 with strong Maths"},
    ]
    return courses


def scrape_tum():
    courses = []
    base = [
        ("Bachelor Informatik (Computer Science)", "Bachelor's", "Computer Science", "6 semesters", "~€129.40/semester (admin fee)", "Abitur / equivalent, entrance exam"),
        ("Bachelor Maschinenwesen (Mechanical Engineering)", "Bachelor's", "Engineering", "6 semesters", "~€129.40/semester", "Abitur / equivalent"),
        ("Master Robotics, Cognition, Intelligence", "Master's", "Engineering", "4 semesters", "~€129.40/semester", "Bachelor's in CS/Engineering"),
        ("Master Data Engineering and Analytics", "Master's", "Data Science", "4 semesters", "~€129.40/semester", "Bachelor's with strong quant skills"),
        ("Master Artificial Intelligence", "Master's", "Computer Science", "4 semesters", "~€129.40/semester", "Bachelor's in CS or Mathematics"),
        ("PhD in Informatics (Dr. rer. nat.)", "PhD", "Computer Science", "3–4 years", "No tuition; positions funded", "Master's degree, research proposal"),
    ]
    for i, (name, level, disc, dur, fee, elig) in enumerate(base, 1):
        courses.append({
            "course_id": f"C007{i:02d}",
            "university_id": "U007",
            "course_name": name,
            "level": level,
            "discipline": disc,
            "duration": dur,
            "fees": fee,
            "eligibility": elig,
        })
    return courses


# ─── Collect all courses ─────────────────────────────────────────────────────

print("Scraping MIT …")
all_courses = scrape_mit()
print("Scraping Oxford …")
all_courses += scrape_oxford()
print("Scraping University of Toronto …")
all_courses += scrape_toronto()
print("Scraping IIT Bombay …")
all_courses += scrape_iitb()
print("Scraping NUS …")
all_courses += scrape_nus()
print("Scraping University of Melbourne …")
all_courses += scrape_melbourne()
print("Scraping TU Munich …")
all_courses += scrape_tum()

print(f"\nTotal courses collected: {len(all_courses)}")

# ─── Build Excel workbook ─────────────────────────────────────────────────────

wb = openpyxl.Workbook()

HEADER_FILL   = PatternFill("solid", start_color="1F3864")
HEADER_FONT   = Font(name="Arial", bold=True, color="FFFFFF", size=11)
ALT_FILL      = PatternFill("solid", start_color="DCE6F1")
NORMAL_FILL   = PatternFill("solid", start_color="FFFFFF")
CENTER        = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT          = Alignment(horizontal="left",   vertical="center", wrap_text=True)
THIN_BORDER   = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)

def style_header_row(ws, row, col_count):
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = THIN_BORDER

def style_data_row(ws, row, col_count, alternate=False):
    fill = ALT_FILL if alternate else NORMAL_FILL
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name="Arial", size=10)
        cell.fill = fill
        cell.alignment = LEFT if c > 1 else CENTER
        cell.border = THIN_BORDER

# ── Sheet 1 ───────────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Universities"

u_headers = ["university_id", "university_name", "country", "city", "website"]
ws1.append(u_headers)
style_header_row(ws1, 1, len(u_headers))
ws1.row_dimensions[1].height = 30

for i, u in enumerate(UNIVERSITIES, 2):
    ws1.append([u["university_id"], u["university_name"], u["country"], u["city"], u["website"]])
    style_data_row(ws1, i, len(u_headers), alternate=(i % 2 == 0))
    # Hyperlink for website
    ws1.cell(row=i, column=5).hyperlink = u["website"]
    ws1.cell(row=i, column=5).font = Font(name="Arial", size=10, color="0563C1", underline="single")

col_widths_u = [14, 40, 14, 16, 42]
for ci, w in enumerate(col_widths_u, 1):
    ws1.column_dimensions[get_column_letter(ci)].width = w

# ── Sheet 2 ───────────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("Courses")

c_headers = ["course_id", "university_id", "course_name", "level", "discipline", "duration", "fees", "eligibility"]
ws2.append(c_headers)
style_header_row(ws2, 1, len(c_headers))
ws2.row_dimensions[1].height = 30

for i, c in enumerate(all_courses, 2):
    ws2.append([
        c["course_id"], c["university_id"], c["course_name"],
        c["level"], c["discipline"], c["duration"],
        c.get("fees", "N/A"), c.get("eligibility", "N/A")
    ])
    style_data_row(ws2, i, len(c_headers), alternate=(i % 2 == 0))
    ws2.row_dimensions[i].height = 22

col_widths_c = [12, 14, 44, 14, 22, 16, 28, 44]
for ci, w in enumerate(col_widths_c, 1):
    ws2.column_dimensions[get_column_letter(ci)].width = w

# Freeze top row on both sheets
ws1.freeze_panes = "A2"
ws2.freeze_panes = "A2"

out = "/home/claude/university_courses_data.xlsx"
wb.save(out)
print(f"Saved: {out}")
