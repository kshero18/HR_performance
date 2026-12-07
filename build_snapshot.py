"""Build a standalone Excel dashboard from the reporting pack's cached aggregates."""

import argparse
from pathlib import Path

import xlsxwriter
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent


def read_snapshot(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        def rows(name):
            return [row for row in workbook[name].values if row[0] is not None][1:]

        people, leavers, _, tenure, _ = rows("Data")[0]
        departments = []
        for name, size, years, _, percent, *_ in rows("Data_KpiDept"):
            left = round(size * percent / 100)
            if abs(100 * left / size - percent) > 0.005:
                raise ValueError(f"{name}: cannot reconcile the rounded attrition share")
            departments.append((name, size, left, years))
        tenure_groups = [(name, size, left) for name, left, size, *_ in
                         sorted(rows("Data_Tenure"), key=lambda row: row[4])]
        overtime = [(name, size, left) for name, left, size, *_ in rows("Data_Overtime")]
    finally:
        workbook.close()

    for group in (departments, tenure_groups, overtime):
        if any(size <= 0 or not 0 <= left <= size for _, size, left, *_ in group):
            raise ValueError("A group has an invalid employee or attrition count.")
        if (sum(row[1] for row in group), sum(row[2] for row in group)) != (people, leavers):
            raise ValueError("Group counts do not reconcile to the overview totals.")
    return people, leavers, tenure, departments, tenure_groups, overtime


def build_dashboard(source, destination):
    people, leavers, tenure, departments, tenure_groups, overtime = read_snapshot(source)
    with xlsxwriter.Workbook(destination) as book:
        overview = book.add_worksheet("Workforce overview")
        data = book.add_worksheet("Snapshot data")
        title = book.add_format({"font_size": 25, "bold": True, "font_color": "#17314A"})
        subtitle = book.add_format({"font_color": "#47586B", "text_wrap": True, "valign": "vcenter"})
        header = book.add_format({"bg_color": "#17314A", "font_color": "#FFFFFF", "bold": True})
        label = book.add_format({"bg_color": "#E5F2EF", "font_color": "#164A42", "bold": True})
        card = {"bg_color": "#E5F2EF", "font_color": "#17314A", "bold": True,
                "font_size": 23, "valign": "vcenter"}
        count_card = book.add_format({**card, "num_format": "#,##0"})
        rate_card = book.add_format({**card, "num_format": "0.00%"})
        tenure_card = book.add_format({**card, "num_format": '0.00" years"'})
        percent = book.add_format({"num_format": "0.00%"})
        decimal = book.add_format({"num_format": "0.00"})

        overview.hide_gridlines(2)
        overview.set_column("A:L", 10.75)
        overview.set_landscape()
        overview.fit_to_pages(1, 1)
        overview.print_area("A1:L32")
        overview.merge_range("A1:L2", "Workforce composition and attrition", title)
        overview.merge_range("A3:L4", "IBM HR Analytics sample · single extract with no reporting period", subtitle)

        data.set_column("A:A", 30)
        data.set_column("B:E", 21)
        data.freeze_panes(1, 1)
        for start, group, category in ((0, departments, "Department"), (6, tenure_groups, "Tenure group"),
                                       (13, overtime, "Overtime flag")):
            data.write_row(start, 0, [category, "Employee records", "Attrition = Yes", "Attrition share"], header)
            for i, (name, size, left, *years) in enumerate(group, start + 1):
                data.write_row(i, 0, [name, size, left])
                data.write_formula(i, 3, f"=IFERROR(C{i+1}/B{i+1},0)", percent, left / size)
                if years:
                    data.write_number(i, 4, years[0], decimal)
        data.write("E1", "Mean tenure (years)", header)
        data.write("A18", "Overall tenure from the source overview")
        data.write_number("B18", tenure, decimal)

        for label_range, value_range, cell, caption, formula, style, cached in (
            ("A6:D6", "A7:D8", "A7", "Employee records", "=SUM('Snapshot data'!B2:B4)", count_card, people),
            ("E6:H6", "E7:H8", "E7", "Attrition share", "=SUM('Snapshot data'!C2:C4)/A7", rate_card, leavers / people),
            ("I6:L6", "I7:L8", "I7", "Mean tenure", "='Snapshot data'!B18", tenure_card, tenure),
        ):
            overview.merge_range(label_range, caption, label)
            overview.merge_range(value_range, "", style)
            overview.write_formula(cell, formula, style, cached)

        for cell, chart_title, first, last, color in (
            ("A11", "Attrition share by department", 1, 3, "#176E65"),
            ("G11", "Attrition share by tenure", 7, 10, "#286493"),
        ):
            chart = book.add_chart({"type": "bar"})
            chart.set_title({"name": chart_title, "name_font": {"size": 12, "color": "#17314A"}})
            chart.set_legend({"none": True})
            chart.set_size({"width": 440, "height": 260})
            chart.add_series({
                "categories": ["Snapshot data", first, 0, last, 0],
                "values": ["Snapshot data", first, 3, last, 3],
                "fill": {"color": color},
                "border": {"none": True},
                "data_labels": {"value": True, "num_format": "0.0%", "position": "outside_end"},
            })
            chart.set_x_axis({"min": 0, "max": 0.45, "major_unit": 0.10, "num_format": "0%",
                              "major_gridlines": {"visible": True, "line": {"color": "#DDE5EC"}}})
            chart.set_y_axis({"reverse": True})
            chart.set_chartarea({"border": {"color": "#DDE5EC"}})
            overview.insert_chart(cell, chart)

        overview.merge_range("A26:L27", "Attrition share is the count flagged Yes divided by employee records in the selected group.", subtitle)
        overview.merge_range("A28:L29", "The analysis covers one sample extract. The tenure and overtime comparisons are descriptive.", subtitle)
        overview.merge_range("A30:L31", "See Snapshot data for group counts, source tenure and calculation inputs.", subtitle)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, default=ROOT / "HR_Dashboard.xlsm")
    parser.add_argument("--output", type=Path, default=ROOT / "HR_Workforce_Snapshot.xlsx")
    args = parser.parse_args()
    build_dashboard(args.source, args.output)


if __name__ == "__main__":
    main()
