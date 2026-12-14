
import re
import time
import logging
import requests
import sys
from pathlib import Path
from math import ceil
from urllib.parse import urlparse
from datetime import datetime

from bs4 import BeautifulSoup
from dateutil import parser as dateparser

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# ============================================================
# 1. CONFIGURATION
# ============================================================

# BASE_DIR = Path(__file__).resolve().parent

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent

API_URL = "https://api.fbi.gov/wanted/v1/list"

OUTPUT_FILE = BASE_DIR / "FBI_Wanted.xlsx"

LOG_FOLDER = BASE_DIR / "logs"
LOG_FOLDER.mkdir(exist_ok=True)

LOG_FILE = LOG_FOLDER / "FBI_Wanted.log"

REQUEST_TIMEOUT = 30
REQUEST_DELAY = 0.5


# ============================================================
# 2. FBI NAVIGATION CATEGORIES
# ============================================================

CATEGORIES = [
    {
        "name": "Ten Most Wanted Fugitives",
        "paths": ["/wanted/topten/"]
    },
    {
        "name": "Fugitives",
        "paths": ["/wanted/fugitives/"]
    },
    {
        "name": "Terrorism",
        "paths": ["/wanted/terrorism/"]
    },
    {
        "name": "Most Wanted Fraudsters",
        "paths": ["/wanted/most-wanted-fraudsters/"]
    },
    {
        "name": "Kidnappings/Missing Persons",
        "paths": [
            "/wanted/kidnap/",
            "/wanted/kidnappings/"
        ]
    },
    {
        "name": "Seeking Info",
        "paths": [
            "/wanted/seeking-info/",
            "/wanted/seeking-information/"
        ]
    },
    {
        "name": "ECAP",
        "paths": ["/wanted/ecap/"]
    },
    {
        "name": "Parental Kidnappings",
        "paths": ["/wanted/parental-kidnappings/"]
    },
    {
        "name": "Indian Country",
        "paths": ["/wanted/indian-country/"]
    },
    {
        "name": "ViCAP",
        "paths": ["/wanted/vicap/"]
    }
]


# ============================================================
# 3. LOGGING
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger("FBI_AUTOMATION")


# ============================================================
# 4. CREATE REQUEST SESSION
# ============================================================

def create_session():

    session = requests.Session()

    retry = Retry(
        total=4,
        connect=4,
        read=4,
        backoff_factor=1,
        status_forcelist=[
            429, 500, 502, 503, 504
        ],
        allowed_methods=["GET"],
        respect_retry_after_header=True
    )

    adapter = HTTPAdapter(max_retries=retry)

    session.mount("https://", adapter)

    session.headers.update({
        "Accept": "application/json",
        "User-Agent": "FBI-Wanted-Data-Collector/1.0"
    })

    return session


# ============================================================
# 5. CLEAN TEXT
# ============================================================

def clean_text(value):

    if value is None:
        return ""

    if isinstance(value, list):

        values = [
            clean_text(item)
            for item in value
        ]

        return "; ".join(
            item for item in values if item
        )

    if isinstance(value, dict):

        return clean_text(
            value.get("name")
            or value.get("title")
            or value.get("description")
            or ""
        )

    value = str(value)

    soup = BeautifulSoup(
        value,
        "html.parser"
    )

    value = soup.get_text(" ", strip=True)

    value = re.sub(r"\s+", " ", value)

    return value.strip()


# ============================================================
# 6. DATE FORMATTING
# ============================================================

def format_date(value):

    if not value:
        return ""

    value = clean_text(value)

    # Preserve year-only values
    if re.fullmatch(r"\d{4}", value):
        return value

    try:

        parsed = dateparser.parse(value)

        return parsed.strftime("%d/%m/%Y")

    except (ValueError, TypeError, OverflowError):

        return value


# ============================================================
# 7. SPLIT DOB
# ============================================================

def split_dob(raw_dob):

    if not raw_dob:
        return "", []

    if not isinstance(raw_dob, list):
        raw_dob = [raw_dob]

    formatted_dates = []

    for dob in raw_dob:

        dob = format_date(dob)

        if dob and dob not in formatted_dates:
            formatted_dates.append(dob)

    first_dob = (
        formatted_dates[0]
        if formatted_dates else ""
    )

    remaining_dobs = formatted_dates[1:]

    return first_dob, remaining_dobs


# ============================================================
# 8. CLEAN ALIASES
# ============================================================

def clean_alias(alias):

    alias = clean_text(alias)

    alias = re.sub(r'[\\"]', "", alias)

    alias = re.sub(r"\s+", " ", alias)

    return alias.strip(' "“”')


def get_aliases(raw_aliases):

    if not raw_aliases:
        return ""

    if isinstance(raw_aliases, str):
        raw_aliases = [raw_aliases]

    aliases = []

    for alias in raw_aliases:

        alias = clean_alias(alias)

        if alias and alias.isascii():

            if alias not in aliases:
                aliases.append(alias)

    return "; ".join(aliases)


# ============================================================
# 9. IDENTIFY CATEGORY
# ============================================================

def identify_category(person):

    profile_path = clean_text(
        person.get("path")
    )

    if not profile_path:

        profile_url = clean_text(
            person.get("url")
        )

        profile_path = urlparse(
            profile_url
        ).path

    profile_path = profile_path.lower()

    if not profile_path.endswith("/"):
        profile_path += "/"

    # Match the most specific prefix first
    sorted_categories = sorted(
        CATEGORIES,
        key=lambda category: max(
            len(path) for path in category["paths"]
        ),
        reverse=True
    )

    for category in sorted_categories:

        for prefix in category["paths"]:

            if profile_path.startswith(prefix):

                return category["name"]

    return None


# ============================================================
# 10. FETCH ONE API PAGE
# ============================================================

def fetch_api_page(session, page):

    logger.info("Fetching page %s", page)

    response = session.get(
        API_URL,
        params={"page": page},
        timeout=REQUEST_TIMEOUT
    )

    response.raise_for_status()

    data = response.json()

    if not isinstance(data, dict):

        raise ValueError(
            "Invalid FBI API response."
        )

    if not isinstance(data.get("items"), list):

        raise ValueError(
            "API response does not contain an items list."
        )

    return data


# ============================================================
# 11. FETCH ALL API RECORDS
# ============================================================

def fetch_all_records(session):

    logger.info("Connecting to FBI Wanted API...")

    first_page = fetch_api_page(
        session,
        1
    )

    first_items = first_page.get("items", [])

    total = first_page.get("total", 0)

    if not first_items:

        logger.warning("No records found.")

        return []

    page_size = len(first_items)

    if not isinstance(total, int) or total <= 0:

        raise ValueError(
            "API did not return a valid total record count."
        )

    total_pages = ceil(total / page_size)

    logger.info("Total records: %s", total)

    logger.info("Records per page: %s", page_size)

    logger.info("Total pages: %s", total_pages)

    all_records = []

    seen_ids = set()

    def add_records(items):

        added = 0

        for person in items:

            if not isinstance(person, dict):
                continue

            uid = (
                person.get("uid")
                or person.get("url")
                or person.get("path")
            )

            if uid and uid in seen_ids:
                continue

            if uid:
                seen_ids.add(uid)

            all_records.append(person)

            added += 1

        return added

    add_records(first_items)

    for page in range(2, total_pages + 1):

        data = fetch_api_page(
            session,
            page
        )

        items = data.get("items", [])

        if not items:

            logger.warning(
                "No records returned on page %s",
                page
            )

            break

        added = add_records(items)

        logger.info(
            "Page %s: %s records received, %s new records",
            page,
            len(items),
            added
        )

        time.sleep(REQUEST_DELAY)

    logger.info(
        "Total unique records collected: %s",
        len(all_records)
    )

    return all_records


# ============================================================
# 12. EXTRACT ADDITIONAL DETAILS
# ============================================================

def extract_other_details(person, remaining_dobs):

    details = []

    fields = [
        ("Race", "race"),
        ("Race Raw", "race_raw"),
        ("Hair", "hair"),
        ("Eyes", "eyes"),
        ("Height Minimum", "height_min"),
        ("Height Maximum", "height_max"),
        ("Weight", "weight"),
        ("Weight Minimum", "weight_min"),
        ("Weight Maximum", "weight_max"),
        ("Place of Birth", "place_of_birth"),
        ("Scars and Marks", "scars_and_marks"),
        ("Occupations", "occupations"),
        ("Age Range", "age_range"),
        ("Possible States", "possible_states"),
        ("Locations", "locations"),
        ("Languages", "languages"),
        ("Complexion", "complexion"),
        ("Build", "build"),
        ("Field Offices", "field_offices"),
        ("Subjects", "subjects")
    ]

    for label, key in fields:

        value = clean_text(
            person.get(key)
        )

        if value:

            details.append(
                f"{label} - {value}"
            )

    if remaining_dobs:

        details.append(
            f"Other DOB(s) - {'; '.join(remaining_dobs)}"
        )

    return "; ".join(details)


# ============================================================
# 13. EXTRACT PERSON DETAILS
# ============================================================

def extract_person_details(person):

    category_name = identify_category(person)

    if not category_name:

        return None

    full_name = clean_text(
        person.get("title")
    )

    aliases = get_aliases(
        person.get("aliases")
    )

    gender = clean_text(
        person.get("sex")
    )

    nationality = clean_text(
        person.get("nationality")
    )

    first_dob, remaining_dobs = split_dob(
        person.get("dates_of_birth_used")
    )

    ncic = clean_text(
        person.get("ncic")
    )

    publication = format_date(
        person.get("publication")
    )

    details = extract_other_details(
        person,
        remaining_dobs
    )

    # Preserve the full API description
    api_details = clean_text(
        person.get("details")
    )

    if api_details:

        details = (
            details + "; " if details else ""
        ) + api_details

    main_activity = clean_text(
        person.get("description")
    )

    remarks = clean_text(
        person.get("remarks")
    )

    caution = clean_text(
        person.get("caution")
    )

    submit_tip = clean_text(
        person.get("submit_tip")
    )

    reward = clean_text(
        person.get("reward_text")
    )

    profile_url = clean_text(
        person.get("url")
    )

    status = clean_text(
        person.get("status")
    )

    return {

        "full_name": full_name,

        "source_category": category_name,

        "gender": gender,

        "dob": first_dob,

        "nationality": nationality,

        "ncic": ncic,

        "identity_type": "NCIC" if ncic else "",

        "publication": publication,

        "details": details,

        "main": main_activity,

        "alias": aliases,

        "remarks": remarks,

        "remark1": submit_tip,

        "remark2": caution,

        "remark3": reward,

        "url": profile_url,

        "status": status,

        "uid": clean_text(person.get("uid"))
    }


# ============================================================
# 14. ORIGINAL 28 EXCEL COLUMNS
# ============================================================

COLUMNS = [
    "FULL_NAME",
    "CATEGORY",
    "F_NAME",
    "M_NAME",
    "L_NAME",
    "GENDER",
    "DOB",
    "ADD_CITY",
    "ADD_COUNTRY",
    "State",
    "Nationalities",
    "ADDRESS",
    "Identity Number",
    "Identity Type",
    "REF_DATE",
    "DETAILS",
    "WEB_LINK",
    "VIOLATION_ID",
    "SOURCE",
    "Alias",
    "Associates",
    "Main Activity",
    "Citizenship information",
    "STATUS",
    "Rem1",
    "Rem2",
    "Rem3",
    "Remarks"
]


# ============================================================
# 15. CREATE NORMAL EXCEL FILE
# ============================================================

def create_excel(all_people):

    logger.info("Creating Excel workbook...")

    wb = Workbook()

    ws = wb.active

    ws.title = "FBI_Wanted"

    # Write headers
    ws.append(COLUMNS)

    # Write records
    for person in all_people:

        row_values = {

            "FULL_NAME": person.get("full_name", ""),

            "CATEGORY": "P",

            "F_NAME": "",

            "M_NAME": "",

            "L_NAME": "",

            "GENDER": person.get("gender", ""),

            "DOB": person.get("dob", ""),

            "ADD_CITY": "",

            "ADD_COUNTRY": "",

            "State": "",

            "Nationalities": person.get("nationality", ""),

            "ADDRESS": "",

            "Identity Number": person.get("ncic", ""),

            "Identity Type": person.get("identity_type", ""),

            "REF_DATE": person.get("publication", ""),

            "DETAILS": person.get("details", ""),

            "WEB_LINK": person.get("url", ""),

            "VIOLATION_ID": person.get("uid", ""),

            "SOURCE": "FBI",

            "Alias": person.get("alias", ""),

            "Associates": "",

            "Main Activity": person.get("main", ""),

            "Citizenship information": "",

            "STATUS": person.get("status", ""),

            "Rem1": person.get("remark1", ""),

            "Rem2": person.get("remark2", ""),

            "Rem3": person.get("remark3", ""),

            "Remarks": person.get("remarks", "")
        }

        row = [
            row_values.get(column, "")
            for column in COLUMNS
        ]

        # Remove unsupported Excel control characters
        row = [
            re.sub(
                r"[\x00-\x08\x0B\x0C\x0E-\x1F]",
                "",
                str(value)
            )
            for value in row
        ]

        ws.append(row)

    # Normal column widths
    widths = {
        "FULL_NAME": 26,
        "CATEGORY": 12,
        "F_NAME": 12,
        "M_NAME": 12,
        "L_NAME": 12,
        "GENDER": 12,
        "DOB": 15,
        "ADD_CITY": 15,
        "ADD_COUNTRY": 15,
        "State": 15,
        "Nationalities": 18,
        "ADDRESS": 20,
        "Identity Number": 18,
        "Identity Type": 15,
        "REF_DATE": 15,
        "DETAILS": 40,
        "WEB_LINK": 40,
        "VIOLATION_ID": 20,
        "SOURCE": 12,
        "Alias": 30,
        "Associates": 20,
        "Main Activity": 40,
        "Citizenship information": 25,
        "STATUS": 15,
        "Rem1": 35,
        "Rem2": 40,
        "Rem3": 30,
        "Remarks": 35
    }

    for col_idx, column in enumerate(COLUMNS, start=1):

        letter = get_column_letter(col_idx)

        ws.column_dimensions[letter].width = widths.get(
            column, 15
        )

    # Save without decorative formatting
    wb.save(OUTPUT_FILE)

    logger.info(
        "Excel saved successfully: %s",
        OUTPUT_FILE
    )


# ============================================================
# 16. MAIN AUTOMATION
# ============================================================

def main():

    start_time = time.time()

    logger.info("=" * 60)

    logger.info("FBI WANTED AUTOMATION STARTED")

    logger.info("=" * 60)

    session = create_session()

    try:

        # STEP 1: Fetch API records
        records = fetch_all_records(session)

        if not records:

            logger.warning("No records collected.")

            return

        # STEP 2: Extract records
        all_people = []

        category_counts = {
            category["name"]: 0
            for category in CATEGORIES
        }

        seen_profiles = set()

        unclassified = 0

        for index, person in enumerate(records, start=1):

            extracted = extract_person_details(person)

            if extracted is None:

                unclassified += 1

                continue

            uid = (
                extracted["uid"]
                or extracted["url"]
            )

            if uid and uid in seen_profiles:

                continue

            if uid:
                seen_profiles.add(uid)

            all_people.append(extracted)

            category = extracted["source_category"]

            category_counts[category] += 1

            logger.info(
                "Processed %s/%s: %s",
                index,
                len(records),
                extracted["full_name"]
            )

        # STEP 3: Category summary
        print("\n" + "=" * 60)

        print("FBI CATEGORY SUMMARY")

        print("=" * 60)

        for category, count in category_counts.items():

            print(f"{category}: {count}")

        print("\nTotal API records:", len(records))

        print("Classified records:", len(all_people))

        print("Unclassified records:", unclassified)

        # STEP 4: Generate Excel
        if all_people:

            create_excel(all_people)

        else:

            logger.warning(
                "No records matched the configured category paths. "
                "Excel was not generated."
            )

        # STEP 5: Execution summary
        execution_time = time.time() - start_time

        logger.info("=" * 60)

        logger.info("AUTOMATION COMPLETED")

        logger.info("Total API records: %s", len(records))

        logger.info("Exported records: %s", len(all_people))

        logger.info(
            "Unclassified records: %s",
            unclassified
        )

        logger.info(
            "Execution time: %.2f seconds",
            execution_time
        )

        logger.info("Excel file: %s", OUTPUT_FILE)

        logger.info("=" * 60)

    except requests.exceptions.HTTPError as e:

        logger.exception("HTTP error: %s", e)

    except requests.exceptions.RequestException as e:

        logger.exception("Connection error: %s", e)

    except Exception as e:

        logger.exception("Unexpected error: %s", e)

    finally:

        session.close()


# ============================================================
# 17. ENTRY POINT
# ============================================================

if __name__ == "__main__":

    main()
