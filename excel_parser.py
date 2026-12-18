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

def _grant_field_name(value):
    """Map flexible Grants-sheet labels to dashboard field names."""
    label = " ".join(clean(value).lower().replace("&", " and ").split())
    compact = "".join(character for character in label if character.isalnum())

    if not compact:
        return None
    if "purpose" in compact or "description" in compact or "objective" in compact:
        return "Purpose"
    if "currency" in compact:
        return "Currency"
    if compact in ["year", "grantyear", "fundingyear"]:
        return "Year"
    if "total" in compact and any(
        word in compact for word in ["grant", "project", "funding", "value"]
    ):
        return "Total Project Value"

    contribution_words = [
        "contribution", "amount", "funding", "match", "cofund", "share"
    ]
    is_contribution = any(word in compact for word in contribution_words)

    if ("serendipalm" in compact or "spcl" in compact) and is_contribution:
        return "Serendipalm Contribution"
    if "matchedbyserendipalm" in compact or "serendipalmmatch" in compact:
        return "Serendipalm Contribution"
    if (
        any(word in compact for word in ["funder", "donor", "grant"])
        and (is_contribution or "revenue" in compact)
    ):
        return "Funder Contribution"
    if any(word in compact for word in ["funder", "donor", "grantor"]):
        return "Funder"
    if compact in ["fundingpartner", "fundedby", "grantee"]:
        return "Funder"
    if compact in [
        "grant", "grantname", "nameofgrant", "project", "projectname",
        "initiative", "programme", "program", "name"
    ]:
        return "Grant"
    return None


def _grant_number(value):
    """Return a numeric grant value or None for a blank/non-numeric cell."""
    if value is None or clean(value) in ["", "-", "–", "—"]:
        return None
    if isinstance(value, (int, float)):
        return value

    raw_text = clean(value)
    if raw_text.startswith("=") and not raw_text[1:].replace(".", "").replace(
        ",", ""
    ).isdigit():
        return None

    is_negative = raw_text.startswith("(") and raw_text.endswith(")")
    numeric_text = "".join(
        character
        for character in raw_text
        if character.isdigit() or character in [".", ",", "-"]
    )
    if not numeric_text or numeric_text == "-":
        return None

    # Support both 50,000.00 and European-style 50.000,00 values.
    if "," in numeric_text and "." in numeric_text:
        if numeric_text.rfind(",") > numeric_text.rfind("."):
            numeric_text = numeric_text.replace(".", "").replace(",", ".")
        else:
            numeric_text = numeric_text.replace(",", "")
    elif "," in numeric_text:
        comma_parts = numeric_text.split(",")
        if len(comma_parts) == 2 and len(comma_parts[-1]) in [1, 2]:
            numeric_text = numeric_text.replace(",", ".")
        else:
            numeric_text = numeric_text.replace(",", "")
    elif "." in numeric_text:
        dot_parts = numeric_text.split(".")
        if len(dot_parts) > 2 or (
            len(dot_parts) == 2 and len(dot_parts[-1]) == 3
        ):
            numeric_text = numeric_text.replace(".", "")

    try:
        parsed_value = float(numeric_text)
        return -abs(parsed_value) if is_negative else parsed_value
    except ValueError:
        return None


def _build_grant_record(values):
    """Normalize one grant record for the dashboard."""
    funder = clean(values.get("Funder"))
    grant_name = clean(values.get("Grant")) or funder
    purpose = clean(values.get("Purpose"))
    funder_contribution = _grant_number(values.get("Funder Contribution"))
    serendipalm_contribution = _grant_number(
        values.get("Serendipalm Contribution")
    )
    entered_total = _grant_number(values.get("Total Project Value"))

    calculated_total = None
    if funder_contribution is not None or serendipalm_contribution is not None:
        calculated_total = (funder_contribution or 0) + (
            serendipalm_contribution or 0
        )

    if not any([
        grant_name,
        purpose,
        funder_contribution is not None,
        serendipalm_contribution is not None,
    ]):
        return None

    year_value = values.get("Year")
    if isinstance(year_value, float) and year_value.is_integer():
        year_value = int(year_value)

    return {
        "Grant": grant_name or "Grant not specified",
        "Funder": funder or grant_name or "Funder not specified",
        "Purpose": purpose or "Purpose not specified",
        "Funder Contribution": funder_contribution,
        "Serendipalm Contribution": serendipalm_contribution,
        "Total Project Value": (
            entered_total if entered_total is not None else calculated_total
        ),
        "Currency": clean(values.get("Currency")).upper() or "EUR",
        "Year": year_value if year_value not in [None, ""] else None,
    }


def grants_sheet_data(sheet):
    """Parse the Grants sheet, supporting row-based or transposed layouts."""
    if sheet is None:
        return []

    # Current workbook layout:
    # A = Year, B = Funder, C = grant value from funder,
    # D = matching funds by Serendipalm, E = Purpose.
    positional_grants = []
    for row in range(6, sheet.max_row + 1):
        year_value = sheet.cell(row=row, column=1).value
        funder = clean(sheet.cell(row=row, column=2).value)
        funder_contribution = _grant_number(
            sheet.cell(row=row, column=3).value
        )
        serendipalm_contribution = _grant_number(
            sheet.cell(row=row, column=4).value
        )
        purpose = clean(sheet.cell(row=row, column=5).value)

        if clean(year_value).lower() == "year" or funder.lower() in [
            "funder", "donor", "funding partner"
        ]:
            continue
        if not any([
            funder,
            funder_contribution is not None,
            serendipalm_contribution is not None,
        ]):
            continue

        if isinstance(year_value, float) and year_value.is_integer():
            year_value = int(year_value)
        elif isinstance(year_value, str) and year_value.strip().isdigit():
            year_value = int(year_value.strip())

        positional_grants.append({
            "Grant": funder or "Funder not specified",
            "Funder": funder or "Funder not specified",
            "Purpose": purpose or "Purpose not specified",
            "Funder Contribution": funder_contribution,
            "Serendipalm Contribution": serendipalm_contribution,
            "Total Project Value": (
                (funder_contribution or 0) + (serendipalm_contribution or 0)
                if funder_contribution is not None
                or serendipalm_contribution is not None
                else None
            ),
            "Currency": "EUR",
            "Year": year_value if year_value not in [None, ""] else None,
        })

    if positional_grants:
        return positional_grants

    # Standard layout: one grant per row and field names across a header row.
    best_header = None
    for row in range(1, min(sheet.max_row, 25) + 1):
        fields = {}
        for column in range(1, sheet.max_column + 1):
            field = _grant_field_name(sheet.cell(row=row, column=column).value)
            if field and field not in fields:
                fields[field] = column
        score = len(fields)
        if best_header is None or score > best_header[0]:
            best_header = (score, row, fields)

    if best_header and best_header[0] >= 3:
        _, header_row, field_columns = best_header
        grants = []
        for row in range(header_row + 1, sheet.max_row + 1):
            values = {
                field: sheet.cell(row=row, column=column).value
                for field, column in field_columns.items()
            }
            record = _build_grant_record(values)
            if record:
                grants.append(record)
        if grants:
            return grants

    # Transposed layout: field names down one column and one grant per column.
    best_label_column = None
    for column in range(1, min(sheet.max_column, 10) + 1):
        fields = {}
        for row in range(1, sheet.max_row + 1):
            field = _grant_field_name(sheet.cell(row=row, column=column).value)
            if field and field not in fields:
                fields[field] = row
        score = len(fields)
        if best_label_column is None or score > best_label_column[0]:
            best_label_column = (score, column, fields)

    if not best_label_column or best_label_column[0] < 3:
        return []

    _, label_column, field_rows = best_label_column
    grants = []
    for column in range(label_column + 1, sheet.max_column + 1):
        values = {
            field: sheet.cell(row=row, column=column).value
            for field, row in field_rows.items()
        }
        record = _build_grant_record(values)
        if record:
            grants.append(record)
    return grants


def financial_dashboard_data(sheet, grants_sheet=None):
    """Parse Financials & Shipments plus the separate Grants sheet."""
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

    grants = grants_sheet_data(grants_sheet)
    grant_years = [
        grant["Year"] for grant in grants
        if isinstance(grant.get("Year"), (int, float))
    ]
    grant_year = max(grant_years) if grant_years else None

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
