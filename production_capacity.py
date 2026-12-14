import argparse
import math
import random
from pathlib import Path
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.properties import CalcProperties


# ============================================================
# CONFIGURATION
# ============================================================

STATION_COUNT = 10
PRODUCTS_PER_GROUP = 8
GROUP_COUNT = 2

SETTINGS_SHEET = "Shift Settings"
DATA_SHEET = "Production Data"

MARKER = "PRODUCTION_CAPACITY_TOOL_V1"

STATIONS = [
    f"Workstation_{i:02d}"
    for i in range(1, STATION_COUNT + 1)
]

# Four columns per workstation:
# Base Relative Factor | Standard Time |
# Station Relative Factor | Per-Person Capacity

FIRST_STATION_COL = 3

TOTAL_TIME_COL = FIRST_STATION_COL + STATION_COUNT * 4
TOTAL_FACTOR_COL = TOTAL_TIME_COL + 1
TOTAL_CAPACITY_COL = TOTAL_TIME_COL + 2

HEADER_ROW = 4
FIRST_DATA_ROW = 5

PRODUCT_NAMES = [
    "Sample_Product",
    "Demo_Product",
    "Test_Product",
    "Generic_Product",
    "Standard_Product",
    "Production_Item",
    "Assembly_Item",
    "Training_Product",
    "Example_Item",
    "Prototype_Item",
]


# ============================================================
# RANDOM DATA GENERATION
# ============================================================

def generate_products(rng, group_number):
    """Generate fictional products and standard times."""

    products = []

    for index in range(PRODUCTS_PER_GROUP):
        product_id = rng.randint(10000, 99999)

        product_name = (
            f"{rng.choice(PRODUCT_NAMES)}_"
            f"G{group_number}_{index + 1:02d}"
        )

        times = [
            round(rng.uniform(2.0, 15.0), 2)
            for _ in STATIONS
        ]

        products.append({
            "id": product_id,
            "name": product_name,
            "times": times,
        })

    # The first product in each group is the reference product.
    return products


# ============================================================
# EXCEL FORMATTING
# ============================================================

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
REFERENCE_FILL = PatternFill("solid", fgColor="FFF2CC")
TITLE_FILL = PatternFill("solid", fgColor="17365D")

THIN_BORDER = Border(
    bottom=Side(style="thin", color="D9E1F2")
)


def style_cell(cell, fill=None, bold=False, color="000000"):
    cell.font = Font(
        name="Arial",
        size=10,
        bold=bold,
        color=color,
    )

    cell.alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True,
    )

    cell.border = THIN_BORDER

    if fill:
        cell.fill = fill


# ============================================================
# WORKBOOK SETTINGS
# ============================================================

def create_settings_sheet(wb, shift_minutes):
    ws = wb.create_sheet(SETTINGS_SHEET)

    ws.append([MARKER, "Version 1.1"])
    ws.append(["Net Shift Duration (minutes)", shift_minutes])
    ws.append(["Revision", "02"])
    ws.append(["Generation Date", date.today()])
    ws.append(["Data Type", "Random Synthetic Data"])
    ws.append(["Reference Method", "First product in each group"])
    ws.append([
        "Capacity Formula",
        "Net shift duration / standard time",
    ])
    ws.append([
        "Factor Formula",
        "Standard time / reference value",
    ])
    ws.append([
        "Important",
        "All product names and production times are fictional.",
    ])

    ws["B4"].number_format = "yyyy-mm-dd"

    ws["B2"].fill = REFERENCE_FILL
    ws["B2"].font = Font(bold=True, color="0000FF")

    validation = DataValidation(
        type="decimal",
        operator="greaterThan",
        formula1="0",
    )
    validation.errorTitle = "Invalid Shift Duration"
    validation.error = "Enter a positive number."
    validation.showErrorMessage = True

    ws.add_data_validation(validation)
    validation.add(ws["B2"])

    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 75

    for row in ws.iter_rows(
        min_row=1,
        max_row=ws.max_row,
        max_col=2,
    ):
        for cell in row:
            style_cell(cell)

    ws.sheet_view.rightToLeft = False
    return ws


# ============================================================
# PRODUCTION TABLE
# ============================================================

def create_production_sheet(wb, groups):
    ws = wb.create_sheet(DATA_SHEET)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "C5"
    ws.sheet_view.rightToLeft = False

    ws.cell(HEADER_ROW, 1, "Product ID")
    ws.cell(HEADER_ROW, 2, "Product Name")

    for col in range(1, TOTAL_CAPACITY_COL + 1):
        style_cell(
            ws.cell(HEADER_ROW, col),
            fill=HEADER_FILL,
            bold=True,
            color="FFFFFF",
        )

    # Workstation headers and subheaders.
    for index, station in enumerate(STATIONS):
        start_col = FIRST_STATION_COL + index * 4

        ws.merge_cells(
            start_row=2,
            start_column=start_col,
            end_row=2,
            end_column=start_col + 3,
        )

        style_cell(
            ws.cell(2, start_col, station),
            fill=TITLE_FILL,
            bold=True,
            color="FFFFFF",
        )

        headers = [
            "Base Relative Factor",
            "Standard Time (min)",
            "Station Relative Factor",
            "Per-Person Capacity",
        ]

        for offset, title in enumerate(headers):
            style_cell(
                ws.cell(HEADER_ROW, start_col + offset, title),
                fill=SUBHEADER_FILL,
                bold=True,
            )

    summary_headers = [
        "Total Standard Time (min)",
        "Overall Factor",
        "Total Per-Person Capacity",
    ]

    for offset, title in enumerate(summary_headers):
        style_cell(
            ws.cell(HEADER_ROW, TOTAL_TIME_COL + offset, title),
            fill=HEADER_FILL,
            bold=True,
            color="FFFFFF",
        )

    shift_ref = f"'{SETTINGS_SHEET}'!$B$2"
    current_row = FIRST_DATA_ROW

    for group_index, products in enumerate(groups, 1):
        ws.merge_cells(
            start_row=current_row,
            start_column=1,
            end_row=current_row,
            end_column=TOTAL_CAPACITY_COL,
        )

        style_cell(
            ws.cell(current_row, 1, f"GROUP_{group_index:02d}"),
            fill=TITLE_FILL,
            bold=True,
            color="FFFFFF",
        )

        current_row += 1
        base_row = current_row

        # Product rows.
        base_total_col_letter = ws.cell(1, TOTAL_TIME_COL).column_letter

        for product_index, product in enumerate(products):
            row = current_row
            is_reference = product_index == 0

            ws.cell(row, 1, product["id"])
            product_name = product["name"]
            if is_reference:
                product_name += "_REFERENCE"
            ws.cell(row, 2, product_name)

            for station_index, standard_time in enumerate(product["times"]):
                start_col = FIRST_STATION_COL + station_index * 4

                time_cell = ws.cell(
                    row,
                    start_col + 1,
                    standard_time,
                )
                time_ref = time_cell.coordinate

                base_time_ref = ws.cell(
                    base_row,
                    start_col + 1,
                ).coordinate

                # Base Relative Factor:
                # Station standard time / reference product total time.
                base_total_ref = ws.cell(
                    base_row,
                    TOTAL_TIME_COL,
                ).coordinate

                ws.cell(
                    row,
                    start_col,
                    f"={time_ref}/${base_total_col_letter}${base_row}",
                )

                # Station Relative Factor:
                # Product station time / reference product station time.
                ws.cell(
                    row,
                    start_col + 2,
                    f"={time_ref}/{base_time_ref}",
                )

                # Per-person capacity:
                # Net shift duration / station standard time.
                ws.cell(
                    row,
                    start_col + 3,
                    f'=IFERROR(IF(AND(ISNUMBER({shift_ref}),'
                    f'{shift_ref}>0,ISNUMBER({time_ref}),'
                    f'{time_ref}>0),'
                    f'{shift_ref}/{time_ref},NA()),NA())',
                )

            # Total standard time for the product.
            station_time_refs = [
                ws.cell(
                    row,
                    FIRST_STATION_COL + i * 4 + 1,
                ).coordinate
                for i in range(STATION_COUNT)
            ]

            ws.cell(
                row,
                TOTAL_TIME_COL,
                "=" + "+".join(station_time_refs),
            )

            total_ref = ws.cell(row, TOTAL_TIME_COL).coordinate
            base_total_ref = ws.cell(
                base_row,
                TOTAL_TIME_COL,
            ).coordinate

            # Overall Factor:
            # Product total standard time / reference product total time.
            ws.cell(
                row,
                TOTAL_FACTOR_COL,
                f"={total_ref}/{base_total_ref}",
            )

            # Total per-person capacity.
            ws.cell(
                row,
                TOTAL_CAPACITY_COL,
                f'=IFERROR(IF(AND(ISNUMBER({shift_ref}),'
                f'{shift_ref}>0,ISNUMBER({total_ref}),'
                f'{total_ref}>0),'
                f'{shift_ref}/{total_ref},NA()),NA())',
            )

            # Number formatting and cell styling.
            for col in range(
                FIRST_STATION_COL,
                TOTAL_CAPACITY_COL + 1,
            ):
                cell = ws.cell(row, col)
                cell.number_format = "0.0000"
                style_cell(
                    cell,
                    fill=REFERENCE_FILL if is_reference else None,
                    bold=is_reference,
                )

            style_cell(
                ws.cell(row, 1),
                fill=REFERENCE_FILL if is_reference else None,
                bold=is_reference,
            )

            current_row += 1

        current_row += 2

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 28

    for col in range(
        FIRST_STATION_COL,
        TOTAL_CAPACITY_COL + 1,
    ):
        letter = ws.cell(1, col).column_letter
        ws.column_dimensions[letter].width = 19

    ws.auto_filter.ref = (
        f"A{HEADER_ROW}:"
        f"{ws.cell(ws.max_row, TOTAL_CAPACITY_COL).coordinate}"
    )

    return ws


# ============================================================
# WORKBOOK GENERATOR
# ============================================================

def generate_workbook(output_path, shift_minutes, seed=None):
    if not math.isfinite(shift_minutes) or shift_minutes <= 0:
        raise ValueError("Shift duration must be a positive number.")

    rng = random.Random(seed)

    groups = [
        generate_products(rng, group_number)
        for group_number in range(1, GROUP_COUNT + 1)
    ]

    wb = Workbook()
    wb.remove(wb.active)

    create_settings_sheet(wb, shift_minutes)
    create_production_sheet(wb, groups)

    # Ask Excel to recalculate formulas when the workbook is opened.
    wb.calculation = CalcProperties(
        calcId=0,
        fullCalcOnLoad=True,
        forceFullCalc=True,
        calcMode="auto",
    )

    output = Path(output_path)

    if output.suffix.lower() != ".xlsx":
        raise ValueError("Output file must have an .xlsx extension.")

    output.parent.mkdir(parents=True, exist_ok=True)

    wb.save(output)
    wb.close()

    return output


# ============================================================
# USER INPUT
# ============================================================

def ask_shift_duration():
    """Prompt until the user enters a valid net shift duration."""

    while True:
        raw_value = input(
            "Enter net shift duration in minutes (e.g. 450, 480, 540): "
        ).strip()

        # Accept either decimal point or decimal comma.
        normalized = raw_value.replace(",", ".")

        try:
            shift_minutes = float(normalized)
        except ValueError:
            print("Invalid input. Please enter a numeric value.")
            continue

        if not math.isfinite(shift_minutes) or shift_minutes <= 0:
            print("Shift duration must be a positive number.")
            continue

        return shift_minutes


# ============================================================
# COMMAND LINE INTERFACE
# ============================================================

def main():
    parser = argparse.ArgumentParser(
        description=(
            "Generate a synthetic production capacity Excel workbook."
        )
    )

    parser.add_argument(
        "--output",
        default="production_capacity_demo.xlsx",
        help="Output Excel file (default: production_capacity_demo.xlsx).",
    )

    parser.add_argument(
        "--seed",
        type=int,
        default=None,
        help="Optional random seed for reproducible synthetic data.",
    )

    args = parser.parse_args()

    try:
        # The user is prompted for the shift duration on every run.
        shift_minutes = ask_shift_duration()

        output = generate_workbook(
            output_path=args.output,
            shift_minutes=shift_minutes,
            seed=args.seed,
        )

        print()
        print("Workbook generated successfully.")
        print(f"Output: {output.resolve()}")
        print(f"Net shift duration: {shift_minutes:g} minutes")
        print(f"Groups: {GROUP_COUNT}")
        print(f"Products per group: {PRODUCTS_PER_GROUP}")
        print(f"Total products: {GROUP_COUNT * PRODUCTS_PER_GROUP}")
        print(f"Workstations: {STATION_COUNT}")
        print()
        print("All generated product data is synthetic.")
        print("Open the workbook in Excel to calculate formulas.")

    except (ValueError, OSError) as exc:
        parser.exit(2, f"Error: {exc}\n")


if __name__ == "__main__":
    main()
