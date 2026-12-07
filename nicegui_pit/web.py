from __future__ import annotations
import datetime
import io
import json
import logging
from nicegui import app, run, ui
from . import core
from .paths import APP_DIR
from .security import AdminSession, authorized
from .styles import APP_CSS

LOG = logging.getLogger(__name__)
APP_VERSION = '5.0'
FIELDS = ['date_reported', 'system_number', 'product_family', 'issue_type', 'sps_number',
          'ncr_number', 'status', 'issue_desc', 'solution', 'solution_date', 'crf', 'esw', 'scv', 'remarks']


def button(label, callback, kind='secondary', **kwargs):
    return ui.button(label, on_click=callback, color=None, **kwargs).classes(f'{kind}-btn').props('no-caps')


def notify_error(exc):
    if isinstance(exc, (ValueError, PermissionError)):
        ui.notify(str(exc), type='negative')
    else:
        LOG.exception('PIT operation failed')
        ui.notify(f'Operation failed: {exc}', type='negative', timeout=10000)


COPY_TO_CLIPBOARD = '''async (text, field) => {
        if (navigator.clipboard && window.isSecureContext) {
            try { await navigator.clipboard.writeText(text); return true; } catch (_) {}
        }
        const previous = document.activeElement;
        const temporary = !field;
        if (temporary) {
            field = document.createElement('textarea');
            field.value = text;
            field.style.position = 'fixed';
            field.style.opacity = '0';
            (previous?.closest('.q-dialog') || document.body).appendChild(field);
        }
        field.focus({preventScroll: true});
        field.select();
        let copied = false;
        try { copied = document.execCommand('copy'); } catch (_) {}
        if (temporary) field.remove();
        if (copied || temporary) previous?.focus({preventScroll: true});
        return copied;
    }'''


def clipboard_result(success, *, confirm=False):
    if not success:
        ui.notify('Clipboard access was blocked. Select the text and press Ctrl+C.', type='warning')
    elif confirm:
        ui.notify('Copied to clipboard.', type='positive')


async def copy_text(text):
    success = await ui.run_javascript(f'({COPY_TO_CLIPBOARD})({json.dumps(str(text))})')
    clipboard_result(success)


class Workspace:
    def __init__(self, owner, tracker):
        self.owner, self.tracker = owner, tracker
        self.rows = []
        with ui.row().classes('panel w-full items-center'):
            with ui.column().classes('gap-1 flex-1'):
                ui.label(f'{tracker} Workspace').classes('text-lg font-bold')
                ui.label('Filter, search, create, and resolve issues from one control surface.').classes('muted')
            self.selection = ui.label('').classes('muted')
            self.search = ui.input(placeholder='Search every visible field...', on_change=self.search_apply).props('outlined dense').classes('w-64')
            self.matches = ui.label('').classes('muted')
            button('Clear', lambda: self.search.set_value(''))
        self.metrics = {}
        with ui.row().classes('w-full flex-wrap'):
            for status, color in [('Total', '#6fc926'), ('Open', '#ff776f'), ('Clarification', '#f5b85b'), ('Closed', '#65d5a7')]:
                with ui.column().classes('metric gap-1') as card:
                    ui.label(status).classes('muted')
                    self.metrics[status] = ui.label('0').classes('metric-value').style(f'color:{color}')
                if status != 'Total':
                    card.on('click', lambda _, s=status: self.filters[0].set_value('All' if self.filters[0].value == s else s))
        with ui.column().classes('panel w-full gap-2'):
            ui.label('Filters').classes('font-bold')
            with ui.row().classes('filters'):
                self.filters = [ui.select(options, value='All', label=label, on_change=self.filter_changed).props('outlined dense')
                                for label, options in [('Status', ['All','Open','Clarification','Closed']),
                                                      ('Family', ['All'] + core.FAMILIES), ('Issue', ['All'] + core.ISSUE_TYPES),
                                                      ('Month', core.MONTH_NAMES), ('Year', sorted(set(core.YEAR_OPTS + core._available_issue_years()), reverse=True))]]
                button('Reset Filters', self.reset)
        columns = []
        for (alias, label, width, wrap), field in zip(core.TABLE_COLS, FIELDS):
            col = {'field': field, 'headerName': label, 'width': width, 'wrapText': True, 'autoHeight': True,
                   'sortable': True, 'resizable': True}
            if field in ('date_reported', 'solution_date'):
                col[':valueFormatter'] = "p => p.value && /^\\d{4}-\\d{2}-\\d{2}$/.test(p.value) ? p.value.split('-').reverse().join('/') : (p.value || '')"
            if field == 'status':
                col[':cellStyle'] = "p => ({color: ({Open:'#ff776f',Clarification:'#f5b85b',Closed:'#65d5a7'})[p.value] || '#f4f7f6'})"
            columns.append(col)
        self.grid = ui.aggrid({'columnDefs': columns, 'rowData': [], 'rowSelection': 'multiple',
                               'suppressRowClickSelection': False, 'animateRows': False,
                               'defaultColDef': {'editable': False}, ':getRowId': 'p => String(p.data.id)',
                               'overlayNoRowsTemplate': 'No matching issues'}, theme='balham', auto_size_columns=False).classes('w-full ag-theme-balham-dark').style('height: max(350px, calc(100vh - 580px))')
        self.grid.on('cellDoubleClicked', lambda e: owner.issue_dialog(self.tracker, e.args['data']['id']), args=['data'])
        self.grid.on('keydown', self.copy_cell, args=['value'], js_handler='''event => {
            if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'c') {
                const cell = event.target.closest('.ag-cell');
                if (cell) {
                    event.preventDefault();
                    emit({value: cell.innerText});
                }
            }
        }''')
        self.grid.on('selectionChanged', self.selection_changed)
        self.grid.on('cellContextMenu', self.context_menu, args=['data'])
        with ui.row().classes('w-full items-center'):
            ui.label('Select a cell, then Ctrl+C to copy · Double-click to view / edit · Ctrl-click to select multiple rows').classes('muted')
            ui.space()
            owner.write_buttons.append(button('Delete Selected', self.delete_selected, 'danger'))
        self.refresh()

    def query(self, tracker=None):
        return core.fetch_issues(*(f.value for f in self.filters), tracker_type=tracker or self.tracker)

    def refresh(self, *_):
        try:
            rows = self.query()
            if rows != self.rows:
                self.rows = rows
                self.search_apply()
            total, opened, closed, clarification = core.get_counts(self.tracker)
            for name, count in [('Total',total), ('Open',opened), ('Closed',closed), ('Clarification',clarification)]:
                self.metrics[name].set_text(str(count))
        except Exception as exc:
            notify_error(exc)

    def filter_changed(self, *_):
        self.search.set_value('')
        self.refresh()

    def search_apply(self, *_):
        tokens = (self.search.value or '').lower().split()
        rows = [r for r in self.rows if all(t in ' '.join(core._fmt_display_date(r.get(k,'')) if k.endswith('date') or k=='date_reported' else str(r.get(k) or '') for k in FIELDS).lower() for t in tokens)]
        self.grid.options['rowData'] = rows
        self.grid.update()
        self.matches.set_text(f'{len(rows)} / {len(self.rows)} matches' if tokens else '')
        self.selection.set_text('')

    def reset(self):
        for f in self.filters:
            f.set_value('All')
        self.search.set_value('')
        self.refresh()

    async def copy_cell(self, e):
        if e.args.get('value') is not None:
            await copy_text(str(e.args['value']))

    async def selection_changed(self, *_):
        rows = await self.grid.get_selected_rows()
        self.selection.set_text(f'{len(rows)} selected' if rows else '')

    def context_menu(self, e):
        record_id = e.args['data']['id']
        with ui.dialog() as dialog, ui.card():
            button('View / Edit Issue', lambda: (dialog.close(), self.owner.issue_dialog(self.tracker, record_id)))
            delete = button('Delete Issue', lambda: (dialog.close(), self.owner.confirm_delete([record_id])), 'danger')
            delete.set_enabled(self.owner.session.active)
            button('Cancel', dialog.close)
        dialog.open()

    async def delete_selected(self):
        rows = await self.grid.get_selected_rows()
        if not rows:
            ui.notify('Select rows to delete first.')
            return
        self.owner.confirm_delete([r['id'] for r in rows])


class TrackerPage:
    def __init__(self):
        self.session = AdminSession()
        self.write_buttons, self.workspaces = [], {}
        self.client = ui.context.client
        ui.dark_mode().enable()
        ui.colors(primary='#6fc926', secondary='#65d5a7', negative='#ff776f')
        ui.add_css(APP_CSS)
        with ui.element('div').classes('pit-shell'):
            with ui.column().classes('sidebar panel'):
                with ui.column().classes('brand gap-1'):
                    logo = APP_DIR / 'logo.png'
                    if logo.exists():
                        ui.image(logo).classes('w-20')
                    ui.label('Production Issue').classes('text-lg font-bold')
                    ui.label('Tracker Studio').classes('text-lg font-bold').style('color:var(--lime)')
                    ui.label('A faster way to log, triage, and export issues.').classes('muted')
                ui.label('Quick Actions').classes('font-bold')
                with ui.column().classes('quick-actions w-full'):
                    self.write_buttons.append(button('New Issue', lambda: self.issue_dialog(self.active), 'primary').classes('w-full'))
                    button('Trend Showcase', self.trends).classes('w-full')
                    self.write_buttons.append(button('Bulk Import', self.bulk_import).classes('w-full'))
                    button('Refresh All', self.refresh_all).classes('w-full')
                    button('Export Excel', self.export).classes('w-full')
                with ui.column().classes('snapshot w-full'):
                    ui.label('Current Snapshot').classes('font-bold')
                    self.snapshot = ui.label('').classes('whitespace-pre-line')
                ui.separator()
                self.lock_label = ui.label('View only · Admin locked').classes('muted')
                self.lock_button = button('Unlock Admin', self.toggle_lock).classes('w-full')
                ui.label(f'Made by Sankar | v{APP_VERSION}').classes('muted mt-auto pt-3')
            with ui.column().classes('main-pane gap-3'):
                with ui.row().classes('panel w-full items-center'):
                    with ui.column().classes('gap-1'):
                        ui.label('AMAT Production Issue Tracker').classes('text-xl font-bold')
                        ui.label('Two focused workspaces for engineering and material issues.').classes('muted')
                    ui.space()
                    self.scope = ui.label('Active: Engineering').style('color:var(--lime)')
                with ui.tabs(on_change=self.tab_changed).classes('w-full') as self.tabs:
                    for tracker in core.TRACKER_TYPES:
                        ui.tab(tracker, label=f'{tracker} Workspace')
                with ui.tab_panels(self.tabs, value='Engineering').classes('w-full bg-transparent'):
                    for tracker in core.TRACKER_TYPES:
                        with ui.tab_panel(tracker).classes('gap-3'):
                            self.workspaces[tracker] = Workspace(self, tracker)
        self.update_lock()
        self.sync_sidebar()
        ui.timer(2, self.update_lock)
        ui.timer(30, self.refresh_all)
        self.client.on_disconnect(self.session.lock)

    @property
    def active(self):
        return self.tabs.value or 'Engineering'

    def tab_changed(self, *_):
        if hasattr(self, 'snapshot') and self.workspaces:
            self.sync_sidebar()

    def sync_sidebar(self):
        total, opened, closed, clarif = core.get_counts(self.active)
        self.scope.set_text(f'Active: {self.active}')
        self.snapshot.set_text(f'{self.active} Workspace\nTotal: {total}\nOpen: {opened}\nClarification: {clarif}\nClosed: {closed}')

    def refresh_all(self, *_):
        for workspace in self.workspaces.values():
            workspace.refresh()
        self.sync_sidebar()

    def update_lock(self):
        active = self.session.active
        for b in self.write_buttons:
            b.set_enabled(active)
        self.lock_label.set_text('Admin unlocked · Editing enabled' if active else 'View only · Admin locked')
        self.lock_button.set_text('Lock Admin' if active else 'Unlock Admin')

    def toggle_lock(self):
        if self.session.active:
            self.session.lock()
            self.update_lock()
            return
        with ui.dialog() as dialog, ui.card().classes('w-96 max-w-full'):
            ui.label('Unlock Admin').classes('text-lg font-bold')
            password = ui.input('Admin Password', password=True, password_toggle_button=True).props('outlined').classes('w-full')
            error = ui.label('').classes('text-red-400')
            def login():
                try:
                    address = self.client.request.client.host if self.client.request and self.client.request.client else 'unknown'
                    self.session.login(password.value or '', address)
                    password.set_value('')
                    dialog.close()
                    self.update_lock()
                except (ValueError, RuntimeError) as exc:
                    error.set_text(str(exc))
                    password.set_value('')
            password.on('keydown.enter', login)
            with ui.row():
                button('Cancel', dialog.close)
                button('Unlock', login, 'primary')
        dialog.open()

    def issue_dialog(self, tracker, record_id=None):
        existing = core.fetch_by_id(record_id) if record_id else None
        if record_id and not existing:
            ui.notify('This issue has been deleted.', type='warning')
            self.refresh_all()
            return
        if not record_id and not self.session.active:
            ui.notify('Unlock Admin to create an issue.', type='warning')
            return
        record = existing or {'date_reported': datetime.date.today().isoformat(), 'product_family':core.FAMILIES[0],
                              'issue_type': 'Request for Deviation' if tracker == 'Material' else core.ISSUE_TYPES[0], 'status':'Open'}
        controls = {}
        with ui.dialog() as dialog, ui.card().classes('issue-dialog' if existing else 'new-issue-dialog'):
            ui.label(f'{tracker} Issue' if existing else f'New {tracker} Issue').classes('text-lg font-bold')
            if existing:
                ui.label(f"Created: {existing['created_at']}").classes('muted')
            with ui.element('div').classes('issue-form'):
                if existing:
                    ui.label('Basic Information').classes('section-label')
                descriptors = [('date_reported','Date Reported *','date'), ('system_number','System Number(s) *','text'),
                               ('product_family','Product Family *',core.FAMILIES), ('issue_type','Issue Type *',core.ISSUE_TYPES),
                               ('issue_desc','Issue Description *','text'), ('sps_number','SPS Number *','input'), ('ncr_number','NCR Number','input')]
                if existing:
                    descriptors += [('status','Status',['Open','Clarification','Closed']), ('section','Resolution',None),
                                    ('solution','Solution','text'), ('solution_date','Solution Date','date'),
                                    ('section','Change Controls',None), ('crf','CRF','input'), ('esw','ESW','input'), ('scv','SCV','input'),
                                    ('section','Remarks',None), ('remarks','Remarks','text')]
                for field, label, kind in descriptors:
                    if field == 'section':
                        ui.label(label).classes('section-label')
                        continue
                    ui.label(label).classes('pt-3')
                    value = record.get(field) or ''
                    if isinstance(kind, list):
                        if value and value not in kind:
                            kind = kind + [value]
                        control = ui.radio(kind, value=value).props('inline') if field == 'status' else ui.select(kind, value=value).props('outlined dense')
                    elif kind == 'text':
                        control = ui.textarea(value=value).props('outlined' if not existing else 'outlined autogrow').classes('w-full')
                        if not existing:
                            control.classes('large-issue-text')
                        if field in ('system_number','issue_desc'):
                            control.props('hint="' + ('One system per line for multiple systems.' if field=='system_number' else 'Separate multiple issues with a blank line.') + '"')
                    else:
                        control = ui.input(value=value).props('outlined dense').classes('w-full')
                        if field == 'sps_number':
                            control.props('placeholder="e.g. 752766"')
                        elif field == 'ncr_number':
                            control.props('placeholder="e.g. NCR281174 (fill after creating in Agile)"')
                        if kind == 'date':
                            with control.add_slot('append'):
                                with ui.icon('event').classes('cursor-pointer'):
                                    with ui.menu() as menu:
                                        ui.date(value=value or None).bind_value(control).on('update:model-value', menu.close)
                    controls[field] = control
                    control.set_enabled(self.session.active)
            def save():
                try:
                    values = {k: str(c.value or '').strip() for k,c in controls.items()}
                    if not existing and not all(values[k] for k in ['date_reported','system_number','issue_desc','sps_number']):
                        raise ValueError('Date Reported, System Number, Issue Description and SPS Number are required.')
                    for field in ['date_reported','solution_date']:
                        if values.get(field):
                            values[field] = datetime.date.fromisoformat(values[field]).isoformat()
                    with authorized(self.session):
                        if existing:
                            if core.fetch_by_id(record_id) != existing:
                                raise ValueError('This issue changed while you were viewing it. Reopen it before saving.')
                            core.update_issue(record_id, *(values[k] for k in ['date_reported','system_number','product_family','issue_type',
                                             'issue_desc','sps_number','ncr_number','status','solution','solution_date','crf','esw','scv','remarks']), tracker)
                        else:
                            core.insert_issue(*(values[k] for k in ['date_reported','system_number','product_family','issue_type','issue_desc','sps_number','ncr_number']), tracker)
                    dialog.close()
                    self.refresh_all()
                    ui.notify('Issue updated.' if existing else 'Issue created.', type='positive')
                except Exception as exc:
                    notify_error(exc)
            with ui.row().classes('w-full items-center shrink-0 issue-footer'):
                if existing:
                    b = button('Delete', lambda: self.confirm_delete([record_id], dialog), 'danger')
                    b.set_enabled(self.session.active)
                ui.space()
                button('Cancel' if self.session.active else 'Close', dialog.close)
                button('Generate Copy-Paste Text', lambda: self.copy_paste(controls))
                b = button('Save Changes' if existing else 'Submit', save, 'primary')
                b.set_enabled(self.session.active)
        dialog.open()

    def copy_paste(self, controls):
        system, desc, sps = (controls[k].value or '' for k in ['system_number','issue_desc','sps_number'])
        texts = [('Email body', f'Hi KB / Zach,\n\nSPS {sps} submitted for the following issue(s):\n\n{system}\n\n{desc}\n\nBest regards,'),
                 ('NCR - Desc. of Def. / Req. for Change', f'{system}\n\n{desc}'),
                 ('NCR - Det. Dispos. / Reas. for Change', f'AMAT SPS {sps} submitted.')]
        with ui.dialog() as dialog, ui.card().classes('w-[640px] max-w-full'):
            for title, text in texts:
                ui.label(title).classes('font-bold')
                field = ui.textarea(value=text).props('readonly outlined autogrow').classes('w-full')
                button('Copy', None).on('click', lambda e: clipboard_result(e.args, confirm=True), js_handler=f'''async () => {{
                    const element = getHtmlElement({field.id});
                    const field = element instanceof HTMLTextAreaElement ? element : element?.querySelector('textarea');
                    emit(field ? await ({COPY_TO_CLIPBOARD})(field.value, field) : false);
                }}''')
            button('Close', dialog.close)
        dialog.open()

    def confirm_delete(self, ids, parent=None):
        with ui.dialog() as dialog, ui.card():
            ui.label(f'Permanently delete {len(ids)} issue(s)? This cannot be undone.')
            def remove():
                try:
                    with authorized(self.session):
                        core.delete_by_ids(ids)
                    dialog.close()
                    if parent:
                        parent.close()
                    self.refresh_all()
                    ui.notify('Issue(s) deleted.', type='positive')
                except Exception as exc:
                    notify_error(exc)
            with ui.row():
                button('Cancel', dialog.close)
                button('Delete', remove, 'danger').set_enabled(self.session.active)
        dialog.open()

    def export(self):
        workspace = self.workspaces[self.active]
        with ui.dialog() as dialog, ui.card().classes('w-[480px] max-w-full'):
            ui.label('Select Export Scope').classes('text-lg font-bold')
            scope = ui.radio({'Engineering':'Engineering Issues Only', 'Material':'Material Issues Only', 'Both':'Both Engineering and Material Issues'}, value='Both')
            customer = ui.checkbox('Customer Report (no internal fields)', value=False)
            with ui.column().classes('gap-1') as trend_prompt:
                ui.label('Add a three-month SPS dashboard across all statuses?')
                include_dashboard = ui.radio(['Yes', 'No'], value='No').props('inline')
            trend_prompt.bind_visibility_from(customer, 'value')

            async def download():
                try:
                    export_scope = scope.value
                    customer_mode = customer.value
                    add_trend = customer_mode and include_dashboard.value == 'Yes'
                    output = io.BytesIO()
                    engineering = workspace.query('Engineering') if export_scope in ('Both','Engineering') else []
                    material = workspace.query('Material') if export_scope in ('Both','Material') else []
                    await run.io_bound(core.export_excel, engineering, material, output, customer_mode, export_scope, add_trend)
                    suffix = '_Customer' if customer_mode else ''
                    ui.download.content(output.getvalue(), f'AMAT_Issues_{export_scope}{suffix}_{datetime.date.today()}.xlsx')
                    dialog.close()
                except Exception as exc:
                    notify_error(exc)
            with ui.row():
                button('Cancel', dialog.close)
                button('Export', download, 'primary')
        dialog.open()

    def bulk_import(self):
        with ui.dialog() as dialog, ui.card().classes('w-[600px] max-w-full'):
            ui.label('Bulk Import').classes('text-lg font-bold')
            ui.label('Download the template, fill it in Excel, then upload the completed workbook.').classes('muted')
            def template():
                output = io.BytesIO()
                core.create_bulk_import_template(output)
                ui.download.content(output.getvalue(), 'PIT_Bulk_Import_Template.xlsx')
            button('Download Template', template)
            pending = {}
            busy = False
            status = ui.label('')
            async def uploaded(e):
                pending['content'] = await e.file.read()
                status.set_text(f'{e.file.name} ready. Click Import to confirm.')
            upload = ui.upload(on_upload=uploaded, auto_upload=True, max_files=1, max_file_size=20_000_000,
                               on_rejected=lambda: ui.notify('Choose one .xlsx workbook under 20 MB.', type='warning')).props('accept=.xlsx').classes('w-full')
            async def commit():
                nonlocal busy
                if busy:
                    return
                try:
                    if not pending:
                        raise ValueError('Upload a completed workbook first.')
                    busy = True
                    import_button.disable()
                    content, tracker = pending['content'], self.active
                    def import_authorized():
                        with authorized(self.session):
                            return core.import_bulk_issues(io.BytesIO(content), tracker)
                    imported, skipped = await run.io_bound(import_authorized)
                    pending.clear()
                    upload.reset()
                    status.set_text(f'Imported {imported} issues. Skipped {len(skipped)} rows.')
                    self.refresh_all()
                    ui.notify(f'Imported {imported} issues.', type='positive')
                except Exception as exc:
                    notify_error(exc)
                finally:
                    busy = False
                    import_button.set_enabled(self.session.active)
            with ui.row():
                button('Close', dialog.close)
                import_button = button('Import', commit, 'primary')
                import_button.set_enabled(self.session.active)
        dialog.open()

    def trends(self):
        with ui.dialog() as dialog, ui.card().classes('trend-dialog'):
            ui.label('Trend Showcase').classes('text-lg font-bold')
            ui.label('See issue volume by month, grouped by issue type or product family.').classes('muted')
            with ui.row().classes('w-full'):
                scope = ui.select(['All']+core.TRACKER_TYPES, value=self.active, label='Tracker Scope').props('outlined').classes('flex-1 trend-select')
                years = ['All'] + core._available_issue_years()
                year = ui.select(years, value=str(datetime.date.today().year) if str(datetime.date.today().year) in years else 'All', label='Year').props('outlined').classes('flex-1 trend-select')
                dimension = ui.select(['Issue Type','Product Family'], value='Issue Type', label='Breakdown').props('outlined').classes('flex-1 trend-select')
            with ui.row().classes('w-full items-stretch'):
                with ui.column().classes('metric gap-1'):
                    ui.label('Total').classes('muted')
                    total_value = ui.label('0').classes('metric-value').style('color:var(--lime)')
                with ui.column().classes('metric gap-1'):
                    ui.label('Peak Month').classes('muted')
                    peak_value = ui.label('-').classes('metric-value').style('color:#ff776f')
                with ui.column().classes('metric gap-1'):
                    top_label = ui.label('Top Issue Type').classes('muted')
                    top_value = ui.label('-').classes('text-lg font-bold').style('color:var(--green)')
            chart = ui.echart({}).classes('w-full').style('height:450px')
            def refresh():
                data = core.fetch_trend_data(scope.value, year.value, 'All', 'issue_type' if dimension.value=='Issue Type' else 'product_family')
                totals, months = data['totals'], data['months']
                peak = max(months, key=lambda m: sum(months[m].values()))
                top = max(totals, key=totals.get) if totals else '-'
                total_value.set_text(str(sum(totals.values())))
                peak_value.set_text(core.TREND_MONTHS[peak-1] if totals else '-')
                top_label.set_text(f'Top {dimension.value}')
                top_value.set_text(f'{top} ({totals[top]})' if totals else '-')
                chart.options.clear()
                chart.options.update({'backgroundColor':'transparent','textStyle':{'color':'#8faab5'}, 'tooltip':{'trigger':'axis'},
                                      'legend':{'textStyle':{'color':'#f4f7f6'},'type':'scroll','top':8,'bottom':'auto','left':'center'},
                                      'grid':{'left':25,'right':25,'bottom':35,'top':70,'containLabel':True},
                                      'xAxis':{'type':'category','data':core.TREND_MONTHS},'yAxis':{'type':'value','minInterval':1},
                                      'series':[{'name':bucket,'type':'bar','data':[months[m].get(bucket,0) for m in range(1,13)],
                                                 'itemStyle':{'color':core.TREND_ISSUE_COLORS.get(bucket,core.BULK_IMPORT_COLORS[i%len(core.BULK_IMPORT_COLORS)])}}
                                                for i,bucket in enumerate(totals)]})
                chart.update()
            for control in [scope,year,dimension]:
                control.on_value_change(refresh)
            refresh()
            with ui.row():
                button('Refresh', refresh)
                button('Close', dialog.close)
        dialog.open()


def register_pages():
    @ui.page('/')
    def index():
        TrackerPage()

    @app.get('/health')
    def health():
        with core._db() as conn:
            conn.execute('SELECT 1 FROM issues LIMIT 1').fetchone()
        return {'status':'ok'}
