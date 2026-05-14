---
name: test-case-generator
description: >
  Generates professional QA test cases in Excel (.xlsx) from user stories written in the format
  "As a... I want... So that...". Use this skill whenever the user provides a user story,
  business requirement, or acceptance criteria and wants test cases, test documentation,
  a test plan, QA cases, or an Excel test file generated from it. Also trigger when the user
  says things like "write tests for this story", "generate test cases", "create QA cases",
  "testy do user story", "napisz przypadki testowe", or pastes a user story and asks for tests.
  Always use this skill — even if the request seems simple — when a user story is present
  and test documentation is the goal.
---

# Test Case Generator

Generates a professional Excel (.xlsx) file with QA test cases based on a user story
in "As a... I want... So that..." format.

## Input

A user story in the format:
```
As a [role]
I want [feature/action]
So that [benefit/goal]
```

The user may also provide additional context, acceptance criteria, or a Figma link.

## Output

An Excel file (`test_cases.xlsx`) with one sheet named **"Test Cases"** containing
the following 9 columns in this exact order:

| Column | Name | Description |
|--------|------|-------------|
| A | TC-ID | Unique ID: TC-001, TC-002, ... |
| B | Test Title | Short, clear test title |
| C | Preconditions | What must be true before executing the test |
| D | Test Steps | Numbered steps: "1. ... \n2. ... \n3. ..." |
| E | Test Data | Specific test data values (e.g. email, password, inputs) |
| F | Expected Result | What should happen after executing the steps |
| G | Status | Leave empty — tester fills in: Pass / Fail / Blocked / Not Run |
| H | Priority | High / Medium / Low |
| I | Test Type | Positive / Negative / Edge Case |

## Test Case Coverage Rules

For every user story, generate:
- **Minimum 3 Positive tests** — happy path, valid inputs, expected successful flows
- **Minimum 3 Negative tests** — invalid inputs, missing data, unauthorized access, error states
- **Minimum 2 Edge Case tests** — boundary values, empty fields, special characters, max length

Total: at least 8 test cases per user story. Generate more if the story is complex.

## Execution Steps

1. **Parse the user story** — identify: role, action, goal, implicit preconditions
2. **Identify test scenarios** — think through what can go right, wrong, and edge cases
3. **Write test cases** — fill all columns for each test case
4. **Generate the Excel file** using openpyxl with formatting (see below)
5. **Save** to `/mnt/user-data/outputs/test_cases.xlsx`
6. **Present** the file to the user

## Excel Formatting Requirements

```python
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()
ws = wb.active
ws.title = "Test Cases"

# Headers
headers = ["TC-ID", "Tytuł testu", "Preconditions", "Kroki testowe",
           "Dane testowe", "Oczekiwany rezultat", "Status", "Priorytet", "Typ testu"]

# Header style: dark blue background, white bold text
header_fill = PatternFill("solid", start_color="1F3864", end_color="1F3864")
header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left_wrap = Alignment(horizontal="left", vertical="top", wrap_text=True)

for col, h in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center

# Column widths
col_widths = [8, 30, 30, 45, 25, 35, 12, 12, 14]
for i, w in enumerate(col_widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws.row_dimensions[1].height = 30

# Alternating row colors
fill_light = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
fill_alt   = PatternFill("solid", start_color="EEF2F7", end_color="EEF2F7")

# Priority color mapping (column H = index 8)
priority_colors = {
    "High":   "FF4C4C",  # red
    "Medium": "FFA500",  # orange
    "Low":    "70AD47",  # green
}

# Type color mapping (column I = index 9)
type_colors = {
    "Positive":   "70AD47",  # green
    "Negative":   "FF4C4C",  # red
    "Edge Case":  "FFA500",  # orange
}

thin = Side(style="thin", color="CCCCCC")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

# Write rows (row_data is a list of lists)
for r_idx, row in enumerate(row_data, 2):
    fill = fill_alt if r_idx % 2 == 0 else fill_light
    for c_idx, value in enumerate(row, 1):
        cell = ws.cell(row=r_idx, column=c_idx, value=value)
        cell.fill = fill
        cell.border = border
        cell.font = Font(name="Arial", size=10)
        # Steps and expected result: left-aligned, wrapped
        if c_idx in (4, 6):
            cell.alignment = left_wrap
        else:
            cell.alignment = center
        # Priority color
        if c_idx == 8 and value in priority_colors:
            cell.font = Font(name="Arial", size=10, bold=True,
                             color=priority_colors[value])
        # Type color
        if c_idx == 9 and value in type_colors:
            cell.font = Font(name="Arial", size=10, bold=True,
                             color=type_colors[value])
    ws.row_dimensions[r_idx].height = 50

# Freeze header row
ws.freeze_panes = "A2"

wb.save("/mnt/user-data/outputs/test_cases.xlsx")
```

## Language Rules

- All test case content (titles, preconditions, steps, test data, expected results) must be written in **English**
- Column headers stay as defined (Polish names as above)
- This applies regardless of the language the user story is written in

## Quality Rules

- Each TC-ID must be unique: TC-001, TC-002, TC-003...
- Test titles must be specific, not generic ("Logowanie z pustym hasłem" not "Test logowania")
- Kroki testowe must be numbered and actionable ("1. Otwórz stronę logowania")
- Dane testowe must contain actual values, not placeholders ("test@example.com", not "[email]")
- Oczekiwany rezultat must be specific and verifiable ("Wyświetla komunikat: 'Hasło jest wymagane'")
- Status column is always left empty
- Priorytet: critical flows = High, standard features = Medium, edge cases = Low

## Example

**User story:**
```
As a registered user
I want to log in with my email and password
So that I can access my account dashboard
```

**Generated test cases (sample):**

| TC-ID | Tytuł testu | Preconditions | Kroki testowe | Dane testowe | Oczekiwany rezultat | Status | Priorytet | Typ testu |
|-------|-------------|---------------|---------------|--------------|---------------------|--------|-----------|-----------|
| TC-001 | Logowanie z poprawnymi danymi | Użytkownik ma aktywne konto | 1. Otwórz stronę logowania\n2. Wpisz email\n3. Wpisz hasło\n4. Kliknij "Zaloguj" | email: user@test.com\nhasło: Test123! | Użytkownik zostaje przekierowany na dashboard | | High | Positive |
| TC-004 | Logowanie z błędnym hasłem | Użytkownik ma aktywne konto | 1. Otwórz stronę logowania\n2. Wpisz poprawny email\n3. Wpisz błędne hasło\n4. Kliknij "Zaloguj" | email: user@test.com\nhasło: ZleHaslo1 | Wyświetla komunikat: "Nieprawidłowy email lub hasło" | | High | Negative |
