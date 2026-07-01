# Vignan ERP Student Data Scraper

Automation tool that reads registration numbers from an Excel file, logs into the [Vignan student portal](https://erp.vignan.ac.in/student/), and collects these fields for each student:

- Name
- College Name
- College Location
- Year Of Passing
- School Name
- School Location

## How it works

1. Reads registration numbers from Excel.
2. Opens `https://erp.vignan.ac.in/student/`.
3. Logs in with:
   - **User type:** Parent
   - **Registration number:** from Excel
   - **Password:** same as registration number
4. If login fails (`wrong password`, `reg not exists`, etc.), it skips to the next registration.
5. After login, it checks profile-related pages and saves results to a new Excel file.

## Setup

```bash
cd vignan-erp-automation
pip install -r requirements.txt
playwright install chromium
```

## Input Excel format

Create a file named `input_regs.xlsx` with one column of registration numbers. Supported column names:

- `Reg`
- `Registration No`
- `Reg No`
- `Roll No`

Example:

| Reg       |
|-----------|
| N220001   |
| N220002   |
| N220003   |

You can generate a sample file with:

```bash
python create_sample_input.py
```

Replace the sample registration numbers with your real list.

## Run

```bash
python run.py
```

Custom input/output:

```bash
python run.py --input my_students.xlsx --output results.xlsx
```

Show the browser while running:

```bash
python run.py --visible
```

## Output

The output Excel file contains:

| Registration No | Name | Status | Message | College Name | College Location | Year Of Passing | School Name | School Location |
|-----------------|--------|---------|--------------|------------------|-----------------|-------------|-----------------|

Status values:

- `success` - all fields collected
- `partial` - login worked, but some fields were missing
- `skipped` - login failed
- `error` - unexpected error

## Notes

- Use this only for data you are authorized to access.
- Add a small delay between students if the portal is slow: `python run.py --delay 2`
- If fields are empty for successful logins, run with `--visible` and confirm where those fields appear on the portal.
