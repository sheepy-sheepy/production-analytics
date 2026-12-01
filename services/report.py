from io import BytesIO
import math
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.axis import ChartLines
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
    chart.legend.position = 'b'
    chart.legend.overlay = False
    chart.display_blanks = 'gap'
    return chart


def _add_bar_chart(ws, data_ws, title, df, category_col, value_cols, labels, anchor,
                   horizontal=False, stacked=False, text=False):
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
    chart.x_axis.title = None
    chart.y_axis.title = None
    chart.x_axis.tickLblPos = 'low'
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    data_ref = Reference(data_ws, min_col=min_col + 1, max_col=max_col, min_row=min_row, max_row=max_row)
    cats = Reference(data_ws, min_col=min_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)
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
    chart.y_axis.title = None
    chart.x_axis.title = None
    chart.x_axis.tickLblPos = 'low'
    chart.x_axis.numFmt = 'dd.mm.yyyy'
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1
    chart.x_axis.delete = False
    chart.legend.position = 'b' if len(value_cols) > 1 else 'r'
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
    for series in chart.series:
        series.smooth = False
        series.marker.symbol = 'circle'
        series.graphicalProperties.line.noFill = False
        series.graphicalProperties.line.prstDash = 'solid'
        series.graphicalProperties.line.width = 22860  # 1.8 pt
    _nice_axis(chart.y_axis, [v for col in value_cols for v in data[col].tolist() if pd.notna(v)])
    ws.add_chart(chart, anchor)
    return True


def _chart_inputs(prep, weld, docs, issues, kpis):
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

    p, d = kpis['preparation'], kpis['documentation']
    compare = pd.DataFrame([
        {'Участок': 'Заготовка', 'Выполнение, %': p['completion']},
        {'Участок': 'Документация', 'Выполнение, %': d['completion']},
    ]).dropna()

    active = issues[issues['status'].eq('open')].copy() if not issues.empty and 'status' in issues else pd.DataFrame()
    if not active.empty:
        issue = active.groupby(['source_type', 'severity']).size().reset_index(name='Количество')
        issue['Участок'] = issue['source_type'].map({'preparation': 'Заготовка', 'welding': 'Сварка', 'documentation': 'Документация'}).fillna(issue['source_type'])
        issue['Тип проблемы'] = issue['severity'].map({'error': 'Критическая', 'incomplete': 'Неполные данные', 'warning': 'Предупреждение'}).fillna(issue['severity'])
        issue = issue.pivot_table(index='Участок', columns='Тип проблемы', values='Количество', aggfunc='sum', fill_value=0).reset_index()
        ordered = ['Критическая', 'Неполные данные', 'Предупреждение']
        for col in ordered:
            if col not in issue:
                issue[col] = 0
        issue = issue[['Участок'] + ordered]
        area_order = {'Заготовка': 0, 'Сварка': 1, 'Документация': 2}
        issue['_order'] = issue['Участок'].map(area_order).fillna(99)
        issue = issue.sort_values('_order').drop(columns='_order').reset_index(drop=True)
    else:
        issue = pd.DataFrame(columns=['Участок', 'Критическая', 'Неполные данные', 'Предупреждение'])
    return prep_batch, prep_trend, weld_batch, docs_trend, compare, issue


def create_excel_report(prep, weld, docs, issues, kpis, start_date, end_date):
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
        chart_ws.merge_cells('A1:W1')
        chart_ws['A2'] = f'Период: {start_date:%d.%m.%Y} — {end_date:%d.%m.%Y}. Состав и расчёты соответствуют панели генерального директора.'
        chart_ws['A2'].font = Font(italic=True, color='666666')
        for col in range(1, 24):
            chart_ws.column_dimensions[get_column_letter(col)].width = 11
        chart_ws.row_dimensions[3].height = 8
        for row in (21, 39, 57):
            chart_ws.row_dimensions[row].height = 8

        data_ws = wb.create_sheet('_Данные графиков')
        prep_batch, prep_trend, weld_batch, docs_trend, compare, issue = _chart_inputs(prep, weld, docs, issues, kpis)
        _add_bar_chart(chart_ws, data_ws, 'Заготовка: план и факт по партиям', prep_batch, 'batch_id', ['plan_qty', 'fact_qty'], ['План', 'Факт'], 'A4')
        _add_line_chart(chart_ws, data_ws, 'Заготовка: динамика плана и факта', prep_trend, 'date', ['plan_qty', 'fact_qty'], ['План', 'Факт'], 'L4')
        _add_bar_chart(chart_ws, data_ws, 'Сварка: потребность по партиям', weld_batch.sort_values('need_qty') if not weld_batch.empty else weld_batch, 'batch_id', ['need_qty'], ['Потребность'], 'A24', horizontal=True)
        _add_line_chart(chart_ws, data_ws, 'Документация: план и факт по датам', docs_trend, 'date', ['plan_docs', 'fact_docs'], ['План', 'Факт'], 'L24', height=8.5)
        _add_bar_chart(chart_ws, data_ws, 'Выполнение плана: сопоставимые показатели', compare, 'Участок', ['Выполнение, %'], ['Выполнение, %'], 'A44')
        _add_bar_chart(chart_ws, data_ws, 'Открытые проблемы качества по участкам', issue, 'Участок', ['Критическая', 'Неполные данные', 'Предупреждение'], ['Критическая', 'Неполные данные', 'Предупреждение'], 'L45', horizontal=True, stacked=True)
        chart_ws.freeze_panes = 'A4'
        # Print the dashboard without splitting charts horizontally. Two pages
        # vertically preserve readable chart size while keeping a fixed layout.
        from openpyxl.worksheet.properties import PageSetupProperties
        chart_ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True, autoPageBreaks=False)
        chart_ws.page_setup.orientation = 'landscape'
        chart_ws.page_setup.fitToWidth = 1
        chart_ws.page_setup.fitToHeight = 2
        chart_ws.print_area = 'A1:W62'
        chart_ws.page_margins.left = 0.25
        chart_ws.page_margins.right = 0.25
        chart_ws.page_margins.top = 0.35
        chart_ws.page_margins.bottom = 0.35
        data_ws.sheet_state = 'hidden'
    output.seek(0)
    return output.getvalue()
