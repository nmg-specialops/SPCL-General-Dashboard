"""
Parses the SPCL dashboard workbooks into structures used by Streamlit.
"""


def clean(value):
    if value is None:
        return ""
    return str(value).strip()


def number(value):
    """Convert workbook values to numbers, treating blanks/dashes as zero."""
    if value is None:
        return 0
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        value = value.strip()
        if value in ["", "-", "–", "—"]:
            return 0
        try:
            return float(value.replace(",", ""))
        except ValueError:
            return 0
    return 0


# ==================================================================
# AGRICULTURE
# ==================================================================

def agriculture_structure(sheet):
    structure = {
        "projects": {
            "Serendipalm": {
                "column": None,
                "years": [],
                "locations": {}
            },
            "SPCL Smallholders": {},
            "Tanoobia Smallholders": {},
            "All Projects": {}
        }
    }

    col = 2

    while col <= sheet.max_column:
        header = clean(sheet.cell(row=6, column=col).value)

        if header == "":
            col += 1
            continue

        years = [
            sheet.cell(row=7, column=col).value,
            sheet.cell(row=7, column=col + 1).value,
            sheet.cell(row=7, column=col + 2).value,
        ]

        if header in [
            "Tweapease",
            "Abaam",
            "SWARF",
            "Old Cassava (other name?)",
            "Fante-Onomabo",
        ]:
            structure["projects"]["Serendipalm"]["locations"][header] = {
                "column": col,
                "years": years,
            }
        elif header == "SPCL Smallholders":
            structure["projects"]["SPCL Smallholders"] = {
                "column": col,
                "years": years,
            }
        elif header == "Tanoobia Smallholders":
            structure["projects"]["Tanoobia Smallholders"] = {
                "column": col,
                "years": years,
            }
        elif header == "TOTAL Smallholders":
            structure["projects"]["Smallholders Total"] = {
                "column": col,
                "years": years,
            }
        elif header == "TOTAL Serendipalm":
            structure["projects"]["Serendipalm"]["column"] = col
            structure["projects"]["Serendipalm"]["years"] = years
        elif header == "TOTAL All Locations":
            structure["projects"]["All Projects"] = {
                "column": col,
                "years": years,
            }
            break

        col += 3

    return structure


def get_metric(sheet, metric_name, column):
    for row in range(1, sheet.max_row + 1):
        value = clean(sheet.cell(row=row, column=1).value)
        if value == metric_name:
            return sheet.cell(row=row, column=column).value
    return None


def get_column(base_column, year):
    year_map = {
        2026: 0,
        2025: 1,
        2024: 2,
    }
    if year not in year_map:
        return None
    return base_column + year_map[year]


def list_metrics(sheet):
    metrics = []
    for row in range(1, sheet.max_row + 1):
        value = clean(sheet.cell(row=row, column=1).value)
        if value != "":
            metrics.append(value)
    return metrics


# ==================================================================
# SOCIAL — separate SPCL_SocialData_Input.xlsx workbook
# ==================================================================

def social_employee_data(sheet):
    """
    Read the row-based Employees worksheet.

    Columns beginning at row 7:
        A = Year
        B = Role Type
        C = Employee Type (Male/Female)
        D = Number of Employees
    """
    role_types = [
        "Managerial",
        "Non-Managerial",
        "Temporary",
        "Piece Rate",
    ]

    grouped = {}

    for row in range(7, sheet.max_row + 1):
        year_value = sheet.cell(row=row, column=1).value
        role = clean(sheet.cell(row=row, column=2).value)
        gender = clean(sheet.cell(row=row, column=3).value)
        count = number(sheet.cell(row=row, column=4).value)

        if not isinstance(year_value, (int, float)):
            continue
        if role not in role_types or gender not in ["Male", "Female"]:
            continue

        year = int(year_value)
        grouped.setdefault(
            year,
            {item: {"Male": 0, "Female": 0} for item in role_types}
        )
        grouped[year][role][gender] += count

    data = {}

    for year, roles in grouped.items():
        data[year] = []
        total_male = 0
        total_female = 0

        for role in role_types:
            male = roles[role]["Male"]
            female = roles[role]["Female"]
            total_male += male
            total_female += female
            data[year].append({
                "Type": role,
                "Male": male,
                "Female": female,
            })

        data[year].append({
            "Type": "Total",
            "Male": total_male,
            "Female": total_female,
        })

    return data


def social_fair_trade_data(sheet):
    """
    Read the row-based FTP worksheet.

    Columns beginning at row 7:
        A = Year
        B = Project Type
        C = Total Amount
    """
    categories = [
        "Farmer Support",
        "Health",
        "Education",
        "Water & Sanitation",
        "Infrastructure",
        "Other",
    ]

    grouped = {}

    for row in range(7, sheet.max_row + 1):
        year_value = sheet.cell(row=row, column=1).value
        category = clean(sheet.cell(row=row, column=2).value)
        amount = number(sheet.cell(row=row, column=3).value)

        if not isinstance(year_value, (int, float)):
            continue
        if category not in categories:
            continue

        year = int(year_value)
        grouped.setdefault(year, {item: 0 for item in categories})
        grouped[year][category] += amount

    data = {}

    for year, spending in grouped.items():
        data[year] = [
            {"Category": category, "Amount": spending[category]}
            for category in categories
        ]
        data[year].append({
            "Category": "Total",
            "Amount": sum(spending.values()),
        })

    return data


def social_program_sheet_data(sheet):
    """Read a narrative summary and row-based records from a Social program sheet."""
    title = clean(sheet.cell(row=1, column=1).value) or sheet.title
    summary = clean(sheet.cell(row=2, column=1).value)
    responsible = clean(sheet.cell(row=5, column=2).value)

    header_columns = []

    for column in range(1, sheet.max_column + 1):
        header = clean(sheet.cell(row=6, column=column).value)
        if header:
            header_columns.append((column, header))

    records = []

    for row in range(7, sheet.max_row + 1):
        record = {
            header: sheet.cell(row=row, column=column).value
            for column, header in header_columns
        }

        if any(value not in [None, ""] for value in record.values()):
            records.append(record)

    return {
        "title": title,
        "summary": summary,
        "responsible": responsible,
        "records": records,
    }


# ==================================================================
# FINANCIAL — separate SPCL_FinancialData.xlsx workbook
# ==================================================================

def financial_dashboard_data(sheet):
    """Parse annual financials, customer shipments, and grants."""
    financials = {}
    exchange_rates = {}
    year_blocks = []

    for column in range(2, sheet.max_column + 1):
        year_value = sheet.cell(row=5, column=column).value
        currency = clean(sheet.cell(row=6, column=column).value)

        if not isinstance(year_value, (int, float)):
            continue
        if currency not in ["GHS", "USD"]:
            continue

        year = int(year_value)
        financials.setdefault(year, {})
        financials[year].setdefault(currency, {})

        for row in range(7, 15):
            metric = clean(sheet.cell(row=row, column=1).value)
            financials[year][currency][metric] = sheet.cell(
                row=row,
                column=column
            ).value

        if currency == "USD":
            exchange_rates[year] = sheet.cell(row=4, column=column).value

        if currency == "GHS":
            year_blocks.append((year, column))

    shipments = {}

    for year, start_column in year_blocks:
        shipments[year] = []

        for column in range(start_column, start_column + 3):
            customer = clean(sheet.cell(row=16, column=column).value)
            if not customer:
                continue

            shipments[year].append({
                "Customer": customer,
                "Cost per KG": sheet.cell(row=17, column=column).value,
                "Fair Trade Premium": sheet.cell(row=18, column=column).value,
                "Containers Shipped": sheet.cell(row=19, column=column).value,
                "Containers on Order": sheet.cell(row=20, column=column).value,
                "Total KG": sheet.cell(row=21, column=column).value,
                "Freight Included": clean(
                    sheet.cell(row=22, column=column).value
                ).title(),
            })

    grant_year = max(financials.keys()) if financials else None
    grants = []

    for column in range(2, 5):
        grantee = clean(sheet.cell(row=25, column=column).value)
        purpose = clean(sheet.cell(row=26, column=column).value)
        revenue = sheet.cell(row=27, column=column).value
        expenses = sheet.cell(row=28, column=column).value

        if not any([grantee, purpose, revenue is not None, expenses is not None]):
            continue

        grants.append({
            "Grantee": grantee or "Not specified",
            "Purpose": purpose or "Not specified",
            "Grant Revenue": revenue,
            "Grant Expenses": expenses,
        })

    shipment_notes = {}
    for year, start_column in year_blocks:
        year_notes = []
        for column in range(start_column, start_column + 3):
            note = clean(sheet.cell(row=23, column=column).value)
            if note and note not in year_notes:
                year_notes.append(note)
        shipment_notes[year] = year_notes

    return {
        "years": sorted(financials.keys()),
        "financials": financials,
        "exchange_rates": exchange_rates,
        "shipments": shipments,
        "grant_year": grant_year,
        "grants": grants,
        "shipment_notes": shipment_notes,
    }
