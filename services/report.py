from io import BytesIO
import math
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.legend import LegendEntry
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.utils import get_column_letter


def _style_table(ws):
    ws.freeze_panes = 'A2'
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='4472C4')
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 30
    for col_cells in ws.columns:
        letter = get_column_letter(col_cells[0].column)
        max_len = max((len(str(c.value)) for c in col_cells if c.value is not None), default=10)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 45)
        for cell in col_cells[1:]:
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    headers = {cell.value: cell.column for cell in ws[1]}
    date_col = headers.get('date') or headers.get('Дата')
    if date_col:
        for row in ws.iter_rows(min_row=2, min_col=date_col, max_col=date_col):
            row[0].number_format = 'dd.mm.yyyy'


def _position_value_axis_title(chart):
    """Keep Excel's native value-axis title layout for maximum compatibility.

    A manually positioned axis-title layout can make Excel discard the drawing
    part when opening the generated workbook. Native axis-title placement keeps
    the title inside the chart, to the left of tick labels, and vertically centred.
    """
    if chart.y_axis.title:
        chart.y_axis.title.overlay = False
        chart.y_axis.tickLblPos = 'nextTo'


def _position_category_axis_title(chart):
    """Keep the category-axis title below tick labels and centred under the plot.

    Excel's native axis-title placement centres the horizontal-axis title under
    the plot area, inside the chart boundary. Disabling overlay reserves room
    for it below the category tick labels without fragile manual XML layouts.
    """
    if chart.x_axis.title:
        chart.x_axis.title.overlay = False
        chart.x_axis.tickLblPos = 'low'
        chart.x_axis.delete = False


def _nice_axis(axis, values, number_format='#,##0.##'):
    vals = [float(v) for v in values if pd.notna(v)]
    maximum = max(vals, default=0)
    axis.scaling.min = 0
    axis.majorGridlines = ChartLines()
    # Light gridlines keep values readable without visually dominating.
    try:
        axis.majorGridlines.spPr.ln.solidFill = 'E6EAF0'
        axis.majorGridlines.spPr.ln.w = 9525
    except AttributeError:
        pass
    axis.numFmt = number_format
    if maximum > 0:
        raw_step = maximum / 5
        magnitude = 10 ** math.floor(math.log10(raw_step)) if raw_step > 0 else 1
        normalized = raw_step / magnitude
        nice = 1 if normalized <= 1 else 2 if normalized <= 2 else 5 if normalized <= 5 else 10
        step = nice * magnitude
        axis.majorUnit = step
        axis.scaling.max = math.ceil(maximum / step) * step


def _write_data_table(ws, start_col, start_row, df, category_col, value_cols, labels):
    headers = [category_col] + labels
    for col, value in enumerate(headers, start_col):
        ws.cell(start_row, col, value)
    for row_idx, row in enumerate(df[[category_col] + value_cols].itertuples(index=False, name=None), start_row + 1):
        for col_idx, value in enumerate(row, start_col):
            if isinstance(value, pd.Timestamp):
                value = value.to_pydatetime()
            cell = ws.cell(row_idx, col_idx, value)
            if col_idx == start_col and isinstance(value, (pd.Timestamp,)):
                cell.number_format = 'dd.mm.yyyy'
            elif col_idx == start_col and hasattr(value, 'strftime') and not isinstance(value, str):
                cell.number_format = 'dd.mm.yyyy'
    return start_row, start_row + len(df), start_col, start_col + len(value_cols)


def _chart_base(title, width=15.0, height=7.5):
    chart = BarChart()
    chart.type = 'col'
    chart.style = 10
    chart.title = title
    chart.title.overlay = False
    chart.width = width
    chart.height = height
    chart.gapWidth = 65
    chart.overlap = 0
    chart.legend.position = 'r'
    chart.legend.overlay = False
    chart.display_blanks = 'gap'
    return chart


def _add_bar_chart(ws, data_ws, title, df, category_col, value_cols, labels, anchor,
                   horizontal=False, stacked=False, text=False, x_title=None, y_title=None,
                   highlight_categories=None):
    if df.empty or category_col not in df or not set(value_cols).issubset(df.columns):
        return False
    data = df[[category_col] + value_cols].copy()
    for col in value_cols:
        data[col] = pd.to_numeric(data[col], errors='coerce')
    data = data.dropna(subset=value_cols, how='all')
    if data.empty:
        return False
    data = data.reset_index(drop=True)
    start_row = data_ws.max_row + 2 if data_ws.max_row else 1
    start_col = 1
    bounds = _write_data_table(data_ws, start_col, start_row, data, category_col, value_cols, labels)
    min_row, max_row, min_col, max_col = bounds
    chart = _chart_base(title)
    if len(value_cols) == 1:
        chart.legend = None
    chart.type = 'bar' if horizontal else 'col'
    chart.grouping = 'stacked' if stacked else 'clustered'
    chart.overlap = 100 if stacked else 0
    # Keep the chart clean: the chart title and tick labels identify the
    # content, so separate axis titles only add clutter. In openpyxl a
    # horizontal BarChart still stores categories on x_axis (TextAxis) and
    # values on y_axis (NumericAxis); Excel rotates them when rendering.
    chart.x_axis.title = x_title
    chart.y_axis.title = y_title
    _position_value_axis_title(chart)
    _position_category_axis_title(chart)
    chart.y_axis.delete = False
    data_ref = Reference(data_ws, min_col=min_col + 1, max_col=max_col, min_row=min_row, max_row=max_row)
    cats = Reference(data_ws, min_col=min_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)
    # Explicit series colours and names make Excel match the dashboard.
    # The issue chart uses three independent clustered series, never stacking.
    if len(labels) > 1:
        severity_colors = {
            'Критическая': 'C00000',
            'Неполные данные': 'A5A5A5',
            'Предупреждение': 'ED7D31',
            'План': '636EFA',
            'Факт': 'EF553B',
            'Потребность': '636EFA',
            'Предыдущий период': '636EFA',
            'Текущий период': 'EF553B',
        }
        for idx, series in enumerate(chart.series):
            if idx < len(labels):
                series.tx = SeriesLabel(v=labels[idx])
                color = severity_colors.get(labels[idx])
                if color:
                    series.graphicalProperties.solidFill = color
                    series.graphicalProperties.line.solidFill = color
    # Highlight batches where at least one source record has fact >150% of plan.
    if highlight_categories and len(value_cols) >= 2 and len(chart.series) >= 2:
        fact_series = chart.series[1]
        fact_series.data_points = [
            DataPoint(idx=i, spPr=GraphicalProperties(solidFill='C00000'))
            for i, category in enumerate(data[category_col].astype(str).tolist())
            if category in highlight_categories
        ]
    vals = [v for col in value_cols for v in data[col].tolist() if pd.notna(v)]
    # Numeric values always belong to openpyxl's y_axis (NumericAxis),
    # including horizontal BarCharts. Applying scaling to x_axis (TextAxis)
    # can make Excel fail to render the welding chart.
    _nice_axis(chart.y_axis, vals)
    if text:
        for series in chart.series:
            series.graphicalProperties.line.noFill = True
    ws.add_chart(chart, anchor)
    return True


def _add_line_chart(ws, data_ws, title, df, category_col, value_cols, labels, anchor, height=7.5):
    if df.empty or category_col not in df or not set(value_cols).issubset(df.columns):
        return False
    data = df[[category_col] + value_cols].copy()
    if category_col == 'date':
        data[category_col] = pd.to_datetime(data[category_col], errors='coerce')
        data = data.dropna(subset=[category_col]).sort_values(category_col)
    for col in value_cols:
        data[col] = pd.to_numeric(data[col], errors='coerce')
    data = data.dropna(subset=value_cols, how='all').reset_index(drop=True)
    if data.empty:
        return False
    start_row = data_ws.max_row + 2 if data_ws.max_row else 1
    bounds = _write_data_table(data_ws, 1, start_row, data, category_col, value_cols, labels)
    min_row, max_row, min_col, max_col = bounds
    chart = LineChart()
    chart.style = 13
    chart.title = title
    chart.width = 14.0
    chart.height = 7.5
    # Minimal chart chrome: title, date/value ticks and a compact legend.
    chart.title.overlay = False
    # Let Excel calculate the plot area automatically; manual positioning
    # was causing the plot to appear off-centre in some Excel versions.
    chart.layout = None
    chart.y_axis.title = 'Количество, шт'
    _position_value_axis_title(chart)
    # Explicit native Excel axis layout for both line charts:
    # axis title -> numeric tick labels -> plot area. Keep automatic layout
    # (no ManualLayout) so Excel retains the drawing/chart XML on open.
    chart.y_axis.tickLblPos = 'nextTo'
    chart.y_axis.majorTickMark = 'out'
    chart.y_axis.minorTickMark = 'none'
    chart.y_axis.title.overlay = False
    chart.x_axis.title = 'Дата'
    _position_category_axis_title(chart)
    chart.x_axis.numFmt = 'dd.mm.yyyy'
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1
    chart.x_axis.delete = False
    chart.legend.position = 'r'
    chart.legend.overlay = False
    # Connect valid observations with straight segments, including across
    # dates with missing values; never use spline smoothing.
    chart.display_blanks = 'span'
    chart.marker = 'circle'
    chart.smooth = False
    data_ref = Reference(data_ws, min_col=min_col + 1, max_col=max_col, min_row=min_row, max_row=max_row)
    cats = Reference(data_ws, min_col=min_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)
    # Enforce straight, continuous line segments on every series. Setting
    # chart.smooth alone is not consistently honoured by all Excel versions.
    line_colors = ['636EFA', 'EF553B']
    for idx, series in enumerate(chart.series):
        series.smooth = False
        series.marker.symbol = 'circle'
        series.marker.size = 7
        series.graphicalProperties.line.noFill = False
        series.graphicalProperties.line.solidFill = line_colors[idx % len(line_colors)]
        series.graphicalProperties.line.prstDash = 'solid'
        series.graphicalProperties.line.width = 22860  # 1.8 pt
    _nice_axis(chart.y_axis, [v for col in value_cols for v in data[col].tolist() if pd.notna(v)])
    # Force Excel to render the numeric scale labels and major tick marks.
    # Some Excel builds suppress auto-generated labels for line charts when
    # the value-axis title is present unless these axis properties are explicit.
    chart.y_axis.delete = False
    chart.y_axis.tickLblPos = 'nextTo'
    chart.y_axis.majorTickMark = 'out'
    chart.y_axis.minorTickMark = 'none'
    chart.y_axis.crosses = 'autoZero'
    chart.y_axis.numFmt = '#,##0.##'
    ws.add_chart(chart, anchor)
    return True



def _add_issue_chart(ws, data_ws, issue_df, anchor='L45'):
    """Issue chart with a native Excel legend inside the chart boundary.

    The visible bars remain a single sequence of individually coloured points,
    preserving compact placement (no reserved empty severity slots). Three
    zero-value helper series provide native legend keys without drawing bars.
    """
    severities = ['Критическая', 'Неполные данные', 'Предупреждение']
    colors = {'Критическая': 'C00000', 'Неполные данные': 'A5A5A5', 'Предупреждение': 'ED7D31'}
    if issue_df.empty:
        return False
    rows = []
    for _, row in issue_df.iterrows():
        area = str(row['Участок'])
        first = True
        for severity in severities:
            value = int(row.get(severity, 0) or 0)
            if value <= 0:
                continue
            rows.append({
                'Участок': area if first else '',
                'Количество': value,
                'Критическая': 0,
                'Неполные данные': 0,
                'Предупреждение': 0,
                'Тип': severity,
            })
            first = False
        if not first:
            rows.append({'Участок': '', 'Количество': None, 'Критическая': None,
                         'Неполные данные': None, 'Предупреждение': None, 'Тип': None})
    if rows and rows[-1]['Тип'] is None:
        rows.pop()
    if not rows:
        return False
    data = pd.DataFrame(rows)
    start_row = data_ws.max_row + 2 if data_ws.max_row else 1
    bounds = _write_data_table(
        data_ws, 1, start_row, data, 'Участок',
        ['Количество', 'Критическая', 'Неполные данные', 'Предупреждение'],
        ['Количество', *severities],
    )
    min_row, max_row, min_col, max_col = bounds
    chart = _chart_base('Открытые проблемы качества по участкам', width=17.0, height=8.0)
    chart.legend.position = 'r'
    chart.legend.overlay = False
    chart.gapWidth = 55
    chart.x_axis.title = 'Участок'
    chart.y_axis.title = 'Проблемы, шт'
    _position_value_axis_title(chart)
    _position_category_axis_title(chart)
    chart.y_axis.delete = False
    data_ref = Reference(data_ws, min_col=min_col + 1, max_col=max_col, min_row=min_row, max_row=max_row)
    cats = Reference(data_ws, min_col=min_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)
    # The first series contains the real bars and has a per-point colour.
    chart.series[0].data_points = [
        DataPoint(idx=i, spPr=GraphicalProperties(solidFill=colors.get(kind, '4472C4')))
        for i, kind in enumerate(data['Тип'].tolist()) if kind
    ]
    # Helper series contain only zeros: they create native legend swatches,
    # but do not add visible columns or alter the compact bar placement.
    for idx, severity in enumerate(severities, start=1):
        series = chart.series[idx]
        series.tx = SeriesLabel(v=severity)
        series.graphicalProperties.solidFill = colors[severity]
        series.graphicalProperties.line.solidFill = colors[severity]
    # Hide the generic "Количество" entry; retain only the three severity keys.
    chart.legend.legendEntry = [LegendEntry(idx=0, delete=True)]
    values = [int(v) for v in data['Количество'].dropna().tolist()]
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = max(1, max(values, default=0))
    chart.y_axis.majorUnit = 1
    chart.y_axis.numFmt = '0'
    chart.y_axis.majorGridlines = ChartLines()
    ws.add_chart(chart, anchor)
    return True

def _chart_inputs(prep, weld, docs, issues, kpis, previous_kpis=None):
    # Keep transformations identical to the CEO dashboard.
    prep_valid = prep.copy()
    if not prep_valid.empty:
        prep_valid['plan_qty'] = pd.to_numeric(prep_valid['plan_qty'], errors='coerce')
        prep_valid['fact_qty'] = pd.to_numeric(prep_valid['fact_qty'], errors='coerce')
        prep_valid = prep_valid[prep_valid['plan_qty'].notna() & prep_valid['fact_qty'].notna() & (prep_valid['plan_qty'] >= 0) & (prep_valid['fact_qty'] >= 0) & ~((prep_valid['plan_qty'] == 0) & (prep_valid['fact_qty'] > 0))]
    prep_batch = (prep_valid.groupby('batch_id', as_index=False)[['plan_qty', 'fact_qty']].sum()
                  if not prep_valid.empty else pd.DataFrame(columns=['batch_id', 'plan_qty', 'fact_qty']))
    prep_trend = (prep_valid.groupby('date', as_index=False)[['plan_qty', 'fact_qty']].sum()
                  if not prep_valid.empty else pd.DataFrame(columns=['date', 'plan_qty', 'fact_qty']))

    weld_valid = weld.copy()
    if not weld_valid.empty:
        weld_valid['need_qty'] = pd.to_numeric(weld_valid['need_qty'], errors='coerce')
        weld_valid = weld_valid[weld_valid['need_qty'].notna() & (weld_valid['need_qty'] >= 0)]
    weld_batch = (weld_valid.groupby('batch_id', as_index=False)['need_qty'].sum()
                  if not weld_valid.empty else pd.DataFrame(columns=['batch_id', 'need_qty']))

    docs_valid = docs.copy()
    if not docs_valid.empty:
        docs_valid['plan_docs'] = pd.to_numeric(docs_valid['plan_docs'], errors='coerce')
        docs_valid['fact_docs'] = pd.to_numeric(docs_valid['fact_docs'], errors='coerce')
        docs_valid = docs_valid[docs_valid['plan_docs'].notna() & docs_valid['fact_docs'].notna() & (docs_valid['plan_docs'] >= 0) & (docs_valid['fact_docs'] >= 0) & ~((docs_valid['plan_docs'] == 0) & (docs_valid['fact_docs'] > 0))]
    docs_trend = (docs_valid.groupby('date', as_index=False)[['plan_docs', 'fact_docs']].sum()
                  if not docs_valid.empty else pd.DataFrame(columns=['date', 'plan_docs', 'fact_docs']))

    compare_rows = []
    period_sets = [('Текущий период', kpis)]
    if previous_kpis is not None:
        period_sets.insert(0, ('Предыдущий период', previous_kpis))
    for period_label, metrics in period_sets:
        for area, key in [('Заготовка', 'preparation'), ('Документация', 'documentation')]:
            value = metrics[key]['completion']
            if value is not None:
                compare_rows.append({'Период': period_label, 'Участок': area, 'Выполнение, %': value})
    compare = pd.DataFrame(compare_rows)

    active = issues[issues['status'].eq('open')].copy() if not issues.empty and 'status' in issues else pd.DataFrame()
    issue_areas = ['Заготовка', 'Сварка', 'Документация']
    ordered = ['Критическая', 'Неполные данные', 'Предупреждение']
    if not active.empty:
        issue = active.groupby(['source_type', 'severity']).size().reset_index(name='Количество')
        issue['Участок'] = issue['source_type'].map({'preparation': 'Заготовка', 'welding': 'Сварка', 'documentation': 'Документация'}).fillna(issue['source_type'])
        issue['Тип проблемы'] = issue['severity'].map({'error': 'Критическая', 'incomplete': 'Неполные данные', 'warning': 'Предупреждение'}).fillna(issue['severity'])
        issue = issue.pivot_table(index='Участок', columns='Тип проблемы', values='Количество', aggfunc='sum', fill_value=0)
        issue = issue.reindex(index=issue_areas, columns=ordered, fill_value=0).reset_index()
    else:
        issue = pd.DataFrame(columns=['Участок'] + ordered)
    return prep_batch, prep_trend, weld_batch, docs_trend, compare, issue


def create_excel_report(prep, weld, docs, issues, kpis, start_date, end_date, previous_kpis=None):
    output = BytesIO()
    summary_rows = [
        {'Участок': 'Заготовка', 'План': kpis['preparation']['plan'], 'Факт': kpis['preparation']['fact'],
         'Выполнение, %': kpis['preparation']['completion'], 'Валидных записей': kpis['preparation']['rows'],
         'Исключено из KPI': kpis['preparation']['excluded']},
        {'Участок': 'Сварка', 'План': None, 'Факт / потребность': kpis['welding']['need'],
         'Выполнение, %': None, 'Валидных записей': kpis['welding']['rows'],
         'Исключено из KPI': kpis['welding']['excluded']},
        {'Участок': 'Документация', 'План': kpis['documentation']['plan'], 'Факт': kpis['documentation']['fact'],
         'Выполнение, %': kpis['documentation']['completion'], 'Валидных записей': kpis['documentation']['rows'],
         'Исключено из KPI': kpis['documentation']['excluded']},
    ]
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name='Сводка', index=False)
        prep.to_excel(writer, sheet_name='Заготовка', index=False)
        weld.to_excel(writer, sheet_name='Сварка', index=False)
        docs.to_excel(writer, sheet_name='Документация', index=False)
        (issues if not issues.empty else pd.DataFrame(columns=['issue_id', 'source_type', 'record_id', 'severity', 'error_code', 'description', 'status'])).to_excel(writer, sheet_name='Проблемы данных', index=False)
        wb = writer.book
        summary = wb['Сводка']
        summary.insert_rows(1, 2)
        summary['A1'] = 'Отчёт руководителя'
        summary['A1'].font = Font(size=16, bold=True, color='FFFFFF')
        summary['A1'].fill = PatternFill('solid', fgColor='1F4E78')
        summary.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(6, summary.max_column))
        summary['A2'] = f'Период: {start_date:%d.%m.%Y} — {end_date:%d.%m.%Y}'
        summary['A2'].font = Font(italic=True, color='666666')
        _style_table(summary)
        for ws in wb.worksheets:
            if ws.title != 'Сводка':
                _style_table(ws)

        # A single dashboard-like sheet: six fixed, non-overlapping chart slots.
        chart_ws = wb.create_sheet('Графики')
        chart_ws.sheet_view.showGridLines = False
        chart_ws['A1'] = 'Графики панели генерального директора'
        chart_ws['A1'].font = Font(size=18, bold=True, color='FFFFFF')
        chart_ws['A1'].fill = PatternFill('solid', fgColor='1F4E78')
        chart_ws.merge_cells('A1:Z1')
        chart_ws['A2'] = f'Период: {start_date:%d.%m.%Y} — {end_date:%d.%m.%Y}. Состав и расчёты соответствуют панели генерального директора.'
        chart_ws['A2'].font = Font(italic=True, color='666666')
        for col in range(1, 27):
            chart_ws.column_dimensions[get_column_letter(col)].width = 11
        chart_ws.column_dimensions['U'].width = 3
        chart_ws.column_dimensions['V'].width = 20
        chart_ws.row_dimensions[3].height = 8
        for row in (21, 39, 57):
            chart_ws.row_dimensions[row].height = 8

        data_ws = wb.create_sheet('_Данные графиков')
        prep_batch, prep_trend, weld_batch, docs_trend, compare, issue = _chart_inputs(prep, weld, docs, issues, kpis, previous_kpis)
        warning_rows = prep.copy()
        if not warning_rows.empty:
            warning_rows['plan_qty'] = pd.to_numeric(warning_rows['plan_qty'], errors='coerce')
            warning_rows['fact_qty'] = pd.to_numeric(warning_rows['fact_qty'], errors='coerce')
            warning_rows = warning_rows[(warning_rows['plan_qty'] > 0) & (warning_rows['fact_qty'] > warning_rows['plan_qty'] * 1.5)]
            warning_batches = set(warning_rows['batch_id'].astype(str))
        else:
            warning_batches = set()
        prep_chart_added = _add_bar_chart(
            chart_ws, data_ws, 'Заготовка: план и факт по партиям', prep_batch,
            'batch_id', ['plan_qty', 'fact_qty'], ['План', 'Факт'], 'A4',
            x_title='Партия', y_title='Количество, шт', highlight_categories=warning_batches,
        )
        if prep_chart_added and warning_batches:
            chart_ws['A20'] = 'Красный столбец факта: в партии есть запись с фактом более 150% плана.'
            chart_ws['A20'].font = Font(italic=True, color='C00000', size=9)
        _add_line_chart(chart_ws, data_ws, 'Заготовка: динамика плана и факта', prep_trend, 'date', ['plan_qty', 'fact_qty'], ['План', 'Факт'], 'L4')
        _add_bar_chart(chart_ws, data_ws, 'Сварка: потребность по партиям', weld_batch.sort_values('need_qty', ascending=False) if not weld_batch.empty else weld_batch, 'batch_id', ['need_qty'], ['Потребность'], 'A24', horizontal=False, x_title='Партия', y_title='Потребность, шт')
        _add_line_chart(chart_ws, data_ws, 'Документация: план и факт по датам', docs_trend, 'date', ['plan_docs', 'fact_docs'], ['План', 'Факт'], 'L24', height=8.5)
        if not compare.empty:
            compare_data = compare.copy()
            compare_data['Период'] = pd.Categorical(compare_data['Период'], ['Предыдущий период', 'Текущий период'], ordered=True)
            compare_data = compare_data.sort_values(['Участок', 'Период'])
            compare_pivot = compare_data.pivot(index='Участок', columns='Период', values='Выполнение, %').reset_index()
            compare_pivot.columns.name = None
            compare_pivot = compare_pivot.rename(columns={'Предыдущий период': 'Предыдущий период', 'Текущий период': 'Текущий период'})
            compare_cols = ['Предыдущий период', 'Текущий период']
            for col in compare_cols:
                if col not in compare_pivot.columns:
                    compare_pivot[col] = None
            _add_bar_chart(chart_ws, data_ws, 'Выполнение плана: текущий и предыдущий периоды', compare_pivot, 'Участок', compare_cols, compare_cols, 'A44', x_title='Участок', y_title='Выполнение, %')
        _add_issue_chart(chart_ws, data_ws, issue, anchor='L45')
        chart_ws.freeze_panes = 'A4'
        # Print the dashboard without splitting charts horizontally. Two pages
        # vertically preserve readable chart size while keeping a fixed layout.
        from openpyxl.worksheet.properties import PageSetupProperties
        chart_ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True, autoPageBreaks=False)
        chart_ws.page_setup.orientation = 'landscape'
        chart_ws.page_setup.fitToWidth = 1
        chart_ws.page_setup.fitToHeight = 2
        chart_ws.print_area = 'A1:Z62'
        chart_ws.page_margins.left = 0.25
        chart_ws.page_margins.right = 0.25
        chart_ws.page_margins.top = 0.35
        chart_ws.page_margins.bottom = 0.35
        data_ws.sheet_state = 'hidden'
    output.seek(0)
    return output.getvalue()
