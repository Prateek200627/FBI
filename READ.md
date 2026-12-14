
# FBI Wanted Automation

## 1. Project Overview

FBI Wanted Automation is a Python-based web automation project that collects wanted-person information from the official FBI Wanted API.

The project uses Requests to communicate with the FBI API, processes the returned JSON data, extracts relevant information, and exports the collected records into an Excel workbook.

The FBI website homepage may return HTTP 403 due to Cloudflare protection. Therefore, this project uses the official FBI API instead of directly scraping the homepage.

**API URL:**
https://api.fbi.gov/wanted/v1/list

## 2. Features

- Retrieves FBI Wanted records through the official API.
- Supports API pagination to collect multiple pages.
- Extracts wanted-person information.
- Collects names, aliases, gender, date of birth, nationality and NCIC.
- Extracts publication dates, descriptions, caution and reward information.
- Identifies categories using configured profile URL paths.
- Removes duplicate records using unique IDs.
- Exports collected information into Excel.
- Maintains execution logs.
- Supports standalone Windows EXE generation.
- Saves Excel and log files in the same folder as the executable.

## 3. Technologies Used

| Technology | Purpose |
|---|---|
| Python | Main programming language |
| Requests | API communication |
| BeautifulSoup | HTML parsing |
| Python Dateutil | Date formatting |
| OpenPyXL | Excel generation |
| Logging | Execution logs |
| PyInstaller | EXE generation |

## 4. Project Structure

Before generating the EXE:

    FBI/
    |
    |-- venv/
    |
    |-- fbi.py
    |
    |-- requirements.txt
    |
    |-- README.md
    |
    |-- logs/

After generating and running the EXE:

    FBI/
    |
    |-- FBI_Wanted.exe
    |
    |-- FBI_Wanted.xlsx
    |
    |-- logs/
        |
        |-- FBI_Wanted.log

## 5. Virtual Environment Setup

A virtual environment is used to manage project dependencies separately from the system Python installation.

### Step 1: Open the project directory

Open Command Prompt inside the FBI project folder.

### Step 2: Create virtual environment

    python -m venv venv

### Step 3: Activate virtual environment

For Windows:

    venv\Scripts\activate

After activation, the terminal should display:

    (venv)

### Step 4: Upgrade pip

    python -m pip install --upgrade pip

## 6. Requirements Installation

Create a file named `requirements.txt`.

Add the following packages:

    requests
    beautifulsoup4
    python-dateutil
    openpyxl

Install the required packages:

    pip install -r requirements.txt

These packages are used for API communication, HTML parsing, date processing and Excel generation.

## 7. Running the Python Program

After activating the virtual environment, execute:

    python fbi.py

The program performs the following operations:

1. Connects to the FBI Wanted API.
2. Retrieves the total number of available records.
3. Fetches records page by page.
4. Removes duplicate records.
5. Extracts the required information.
6. Classifies records using configured profile URL paths.
7. Generates an Excel workbook.
8. Saves execution logs.

### Expected Output

    FBI WANTED AUTOMATION STARTED

    Connecting to FBI Wanted API...

    Fetching page 1...
    Fetching page 2...
    Fetching page 3...

    FBI CATEGORY SUMMARY

    Total API records: ...
    Classified records: ...
    Unclassified records: ...

    AUTOMATION COMPLETED

## 8. Excel Output

The collected information is exported into:

    FBI_Wanted.xlsx

The Excel workbook contains the following 28 columns:

1. FULL_NAME
2. CATEGORY
3. F_NAME
4. M_NAME
5. L_NAME
6. GENDER
7. DOB
8. ADD_CITY
9. ADD_COUNTRY
10. State
11. Nationalities
12. ADDRESS
13. Identity Number
14. Identity Type
15. REF_DATE
16. DETAILS
17. WEB_LINK
18. VIOLATION_ID
19. SOURCE
20. Alias
21. Associates
22. Main Activity
23. Citizenship information
24. STATUS
25. Rem1
26. Rem2
27. Rem3
28. Remarks

The Excel workbook uses a simple and normal spreadsheet format without decorative formatting.

Fields that are unavailable in the API response may remain blank.

## 9. Logging

The project uses Python's logging module to maintain execution logs.

The log directory is:

    logs/

Log file:

    FBI_Wanted.log

The log file records:

- Automation start and completion.
- API connection status.
- Page fetching information.
- Number of records collected.
- Processing information.
- Excel generation status.
- Errors and exceptions.

## 10. Generating a Standalone EXE

PyInstaller is used to convert the Python program into a standalone Windows executable.

The generated EXE can run on another compatible Windows computer without requiring Python or manual package installation.

### Step 1: Install PyInstaller

Activate the virtual environment:

    venv\Scripts\activate

Install PyInstaller:

    pip install pyinstaller

### Step 2: Configure Output Paths

Add the following import in `fbi.py`:

    import sys

Use the following code to identify the application directory:

    if getattr(sys, "frozen", False):
        BASE_DIR = Path(sys.executable).resolve().parent
    else:
        BASE_DIR = Path(__file__).resolve().parent

Configure the output paths:

    OUTPUT_FILE = BASE_DIR / "FBI_Wanted.xlsx"

    LOG_FOLDER = BASE_DIR / "logs"
    LOG_FOLDER.mkdir(exist_ok=True)

    LOG_FILE = LOG_FOLDER / "FBI_Wanted.log"

This ensures that the Excel workbook and logs are created in the same folder as the executable.

### Step 3: Generate EXE

Run the following command from the project directory:

    python -m PyInstaller --onefile --clean --noconfirm --console --name FBI_Wanted --collect-all certifi fbi.py

### Explanation of PyInstaller Options

| Option | Description |
|---|---|
| --onefile | Creates a single executable |
| --clean | Cleans previous build files |
| --noconfirm | Overwrites previous build output |
| --console | Displays terminal output |
| --name | Specifies executable name |
| --collect-all certifi | Includes Certifi package data |

### Step 4: Locate the EXE

After successful compilation, the executable will be available inside:

    dist\FBI_Wanted.exe

## 11. Running the EXE on Another Computer

1. Copy `FBI_Wanted.exe` to the required Windows computer.
2. Ensure that the computer has an active internet connection.
3. Double-click `FBI_Wanted.exe`.
4. The application connects to the FBI API.
5. Records are retrieved and processed.
6. The Excel workbook is generated.
7. Execution logs are saved automatically.

### Final Folder Structure

    FBI Automation/
    |
    |-- FBI_Wanted.exe
    |
    |-- FBI_Wanted.xlsx
    |
    |-- logs/
        |
        |-- FBI_Wanted.log

The target computer does not require Python or the project's Python packages to be installed.

## 12. Troubleshooting

### HTTP 403 Error

The FBI website may return HTTP 403 because of Cloudflare protection.

BeautifulSoup cannot bypass Cloudflare because it is an HTML parser.

The project uses the FBI Wanted API instead of directly requesting the blocked homepage.

### API Connection Error

Check the following:

- Internet connection.
- API availability.
- API response status.
- Network restrictions.

### Excel File Not Generated

Check:

- Whether records matched the configured category paths.
- Whether the API returned valid records.
- The terminal error messages.
- The execution log file.

### EXE Not Working

- Build the EXE again using PyInstaller.
- Keep the `--console` option to view errors.
- Check Windows security or antivirus restrictions.
- Verify internet connectivity.

## 13. Important Notes and Limitations

- The project uses the FBI Wanted API for record collection.
- It does not directly scrape every FBI website page.
- API fields may be unavailable for certain records.
- Category classification uses configured profile URL paths and requires validation.
- Unclassified records are not included in the category-filtered Excel output.
- The current implementation recreates the Excel workbook on each run.
- Internet connectivity is required.
- The executable is intended for compatible Windows systems.

## 14. Quick Installation Commands

All commands for setting up and running the project:

    python -m venv venv

    venv\Scripts\activate

    python -m pip install --upgrade pip

    pip install -r requirements.txt

    python fbi.py

    pip install pyinstaller

    python -m PyInstaller --onefile --clean --noconfirm --console --name FBI_Wanted --collect-all certifi fbi.py

## 15. Conclusion

FBI Wanted Automation simplifies the collection and processing of publicly available FBI Wanted information.

The project uses Python Requests and the official FBI API for data retrieval, BeautifulSoup for HTML parsing, and OpenPyXL for Excel generation.

PyInstaller allows the application to be packaged into a standalone Windows executable, making it easier to distribute and run on other compatible Windows computers.
