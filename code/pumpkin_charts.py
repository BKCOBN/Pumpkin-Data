# builds the pumpkin charts excel: 7 charts on the dashboard sheet, their numbers on chart data, plus the cleaned data
# all the cleaning + chart data stats are in clean_pumpkin_data.py, this file just draws the charts
# run: py code/pumpkin_charts.py
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.chart.data_source import NumDataSource, NumRef
from openpyxl.chart.error_bar import ErrorBars
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties

from clean_pumpkin_data import (
    REPO_ROOT, START_DATE, END_DATE,
    load_rows, load_met, write_chart_data_sheet, write_cleaned_sheet,
)

# openpyxl puts minus before plus in errBars but excel wants plus first or it asks to repair the file
ErrorBars.__elements__ = ('errDir', 'errBarType', 'errValType', 'noEndCap', 'plus', 'minus', 'val', 'spPr')

OUT_FILE = REPO_ROOT / "processed" / "Pumpkin - Charts.xlsx"

CONTROL_COLOR = "4472C4"   # blue
PUMPKIN_COLOR = "ED7D31"   # orange
MET_COLOR = "7F7F7F"       # grey, dashed
MET_MIN_MAX_COLOR = "BFBFBF"
ZERO_COLOR = "A6A6A6"


# finds the header, first + last data rows of a table that starts at start_row
def table_rows(ws, start_row):
    # title is on start_row, headers right under it, data goes until the first blank cell in col A
    header_row = start_row + 1
    first_row = header_row + 1
    last_row = first_row
    while ws.cell(last_row + 1, 1).value is not None:
        last_row += 1
    return header_row, first_row, last_row


# makes an empty bar chart
def make_bar_chart(title, y_title):
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = title
    chart.y_axis.title = y_title
    chart.width = 22
    chart.height = 14
    return chart


# makes an empty line chart
def make_line_chart(title, y_title, x_title, x_number_format=None):
    chart = LineChart()
    chart.style = 10
    chart.title = title
    chart.y_axis.title = y_title
    chart.x_axis.title = x_title
    chart.width = 22
    chart.height = 14
    if x_number_format is not None:
        chart.x_axis.number_format = x_number_format
    return chart


# adds one line to a chart
def add_line_series(chart, ws, column, header_row, last_row, color, line_dash=None):
    data = Reference(ws, min_col=column, min_row=header_row, max_row=last_row)
    series = Series(data, title_from_data=True)
    series.graphicalProperties.line.solidFill = color
    series.graphicalProperties.line.width = 20000
    if line_dash is not None:
        series.graphicalProperties.line.dashStyle = line_dash
    chart.series.append(series)
    return series


# adds SD error bars to a line or bar
def add_error_bars(series, ws, std_column, first_row, last_row):
    # ±1 SD bars from a std column, black 1pt w/ caps
    col_letter = ws.cell(row=1, column=std_column).column_letter
    cell_range = "'" + ws.title + "'!$" + col_letter + "$" + str(first_row) + ":$" + col_letter + "$" + str(last_row)
    std_values = NumDataSource(numRef=NumRef(f=cell_range))
    black_line = GraphicalProperties(ln=LineProperties(solidFill="000000", w=12700))
    series.errBars = ErrorBars(errBarType='both', errValType='cust', noEndCap=False, plus=std_values, minus=std_values, spPr=black_line)


# tidies a chart and puts it on the dashboard
def place_chart(dash, chart, anchor_row):
    # openpyxl hides axis labels + smooths lines by default, undo that and keep legend/titles off the plot
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    if chart.legend is not None:
        chart.legend.position = 'b'
        chart.legend.overlay = False
    for title in [chart.title, chart.x_axis.title, chart.y_axis.title]:
        if title is not None:
            title.overlay = False
    for series in chart.series:
        series.smooth = False

    dash.add_chart(chart, "A" + str(anchor_row))
    return anchor_row + 29  # where the next chart goes


# makes all 7 charts
def build_dashboard(wb, ws, tables):
    dash = wb.create_sheet("Pumpkin Dashboard")
    anchor_row = 1

    # chart 1: weather, MET daily mean, min, max
    header_row, first_row, last_row = table_rows(ws, tables['weather'])
    chart = make_line_chart("MET Air Temperature — Daily Mean, Min and Max", "Temperature (°C)", "Date", x_number_format="mm-dd")
    add_line_series(chart, ws, 2, header_row, last_row, MET_COLOR)
    add_line_series(chart, ws, 3, header_row, last_row, MET_MIN_MAX_COLOR, line_dash="dash")
    add_line_series(chart, ws, 4, header_row, last_row, MET_MIN_MAX_COLOR, line_dash="dash")
    chart.set_categories(Reference(ws, min_col=1, min_row=first_row, max_row=last_row))
    anchor_row = place_chart(dash, chart, anchor_row)

    # chart 2: season avg at peak hours, control vs pumpkin, bars w/ ±1 SD
    header_row, first_row, last_row = table_rows(ws, tables['season'])
    chart = make_bar_chart("Season Average Temperature, Peak Hours 11:00-16:00 — Control vs Pumpkin AV", "Temperature (°C)")
    data = Reference(ws, min_col=2, min_row=header_row, max_row=last_row)
    series = Series(data, title_from_data=True)
    series.graphicalProperties.solidFill = CONTROL_COLOR
    pumpkin_bar = DataPoint(idx=1)  # 2nd bar is pumpkin, give it its own color
    pumpkin_bar.graphicalProperties.solidFill = PUMPKIN_COLOR
    series.dPt.append(pumpkin_bar)
    chart.series.append(series)
    add_error_bars(series, ws, 3, first_row, last_row)
    chart.set_categories(Reference(ws, min_col=1, min_row=first_row, max_row=last_row))
    chart.legend = None  # one series, the categories already say control / pumpkin
    anchor_row = place_chart(dash, chart, anchor_row)

    # chart 3: diurnal profile, control vs pumpkin + MET
    header_row, first_row, last_row = table_rows(ws, tables['profile'])
    profile_days = tables['profile_days']
    title = "Average Diurnal Profile — Control vs Pumpkin AV (" + min(profile_days).strftime('%m/%d') + "–" + max(profile_days).strftime('%m/%d') + ", " + str(len(profile_days)) + " days)"
    chart = make_line_chart(title, "Temperature (°C)", "Hour")
    add_line_series(chart, ws, 2, header_row, last_row, CONTROL_COLOR)
    add_line_series(chart, ws, 3, header_row, last_row, PUMPKIN_COLOR)
    add_line_series(chart, ws, 4, header_row, last_row, MET_COLOR, line_dash="dash")
    chart.set_categories(Reference(ws, min_col=1, min_row=first_row, max_row=last_row))
    anchor_row = place_chart(dash, chart, anchor_row)

    # chart 4: peak-hour daily mean, control vs pumpkin + MET, w/ ±1 SD
    header_row, first_row, last_row = table_rows(ws, tables['full_season'])
    start_date = ws.cell(first_row, 1).value.strftime('%m/%d')
    end_date = ws.cell(last_row, 1).value.strftime('%m/%d')
    title = "Full-Season Daily Mean Temperature — Pumpkin AV vs Control (" + start_date + "–" + end_date + "), Peak Hours 11:00–16:00"
    chart = make_line_chart(title, "Temperature (°C)", "Date", x_number_format="mm-dd")
    control_series = add_line_series(chart, ws, 2, header_row, last_row, CONTROL_COLOR)
    add_error_bars(control_series, ws, 4, first_row, last_row)
    pumpkin_series = add_line_series(chart, ws, 3, header_row, last_row, PUMPKIN_COLOR)
    add_error_bars(pumpkin_series, ws, 5, first_row, last_row)
    add_line_series(chart, ws, 6, header_row, last_row, MET_COLOR, line_dash="dash")
    chart.set_categories(Reference(ws, min_col=1, min_row=first_row, max_row=last_row))
    anchor_row = place_chart(dash, chart, anchor_row)

    # charts 5-6: control minus pumpkin, no error bars bc they're correlated so sqrt(sd1^2+sd2^2) overstates it
    for table_key, label in [['diff_daily', "Daily Mean"], ['diff_peak', "Peak Hours (11:00–16:00)"]]:
        header_row, first_row, last_row = table_rows(ws, tables[table_key])
        title = "Temperature Difference, " + label + ": Control − Pumpkin AV (positive = AV cooler)"
        chart = make_line_chart(title, "ΔT, Control − AV (°C)", "Date", x_number_format="mm-dd")
        add_line_series(chart, ws, 2, header_row, last_row, PUMPKIN_COLOR)
        add_line_series(chart, ws, 3, header_row, last_row, ZERO_COLOR, line_dash="dash")
        chart.set_categories(Reference(ws, min_col=1, min_row=first_row, max_row=last_row))
        anchor_row = place_chart(dash, chart, anchor_row)

    # chart 7: soil VWC daily mean, control vs pumpkin w/ ±1 SD
    header_row, first_row, last_row = table_rows(ws, tables['vwc'])
    chart = make_line_chart("Control vs. Pumpkin AV Soil Moisture (VWC) — Daily Mean", "VWC (m³/m³)", "Date", x_number_format="mm-dd")
    control_series = add_line_series(chart, ws, 2, header_row, last_row, CONTROL_COLOR)
    add_error_bars(control_series, ws, 4, first_row, last_row)
    pumpkin_series = add_line_series(chart, ws, 3, header_row, last_row, PUMPKIN_COLOR)
    add_error_bars(pumpkin_series, ws, 5, first_row, last_row)
    chart.set_categories(Reference(ws, min_col=1, min_row=first_row, max_row=last_row))
    anchor_row = place_chart(dash, chart, anchor_row)


# runs everything
def main():
    rows = load_rows()
    met = load_met()

    wb = Workbook()
    wb.remove(wb.active)  # drop the empty default sheet
    ws, tables = write_chart_data_sheet(wb, rows, met)
    build_dashboard(wb, ws, tables)
    write_cleaned_sheet(wb, rows, met)

    # dashboard goes first + opens on it
    dashboard_position = wb.index(wb["Pumpkin Dashboard"])
    wb.move_sheet("Pumpkin Dashboard", offset=-dashboard_position)
    wb.active = 0

    OUT_FILE.parent.mkdir(exist_ok=True)
    wb.save(OUT_FILE)
    print(len(rows), "logger rows,", START_DATE, "->", END_DATE)
    print("Saved " + str(OUT_FILE))


if __name__ == "__main__":
    main()
