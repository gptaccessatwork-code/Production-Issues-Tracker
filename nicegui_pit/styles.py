"""Palette and controls shared with Delta BOM, System Identifier and Excel Scraper."""
APP_CSS = '''
:root { --bg:#081116; --surface:#0d191f; --panel:#111e24; --border:#29404a;
 --muted:#8faab5; --text:#f4f7f6; --green:#65d5a7; --lime:#6fc926; }
body,.q-page {background:var(--bg);color:var(--text);font-family:Inter,"Segoe UI",sans-serif}
.nicegui-content {padding:0!important; gap:0}
.pit-shell {display:flex;gap:14px;padding:16px;width:100%;min-height:100vh;align-items:stretch}
.sidebar {width:250px;flex-shrink:0;align-self:stretch}
.main-pane {flex:1;min-width:0}
.panel {background:var(--panel);border:1px solid var(--border);border-radius:14px;box-shadow:none;padding:18px}
.brand {background:#0d2b23;border-radius:12px;padding:16px;width:100%}
.muted {color:var(--muted);font-size:12px}
.primary-btn {background:var(--lime)!important;color:#07120d!important;border-radius:9px;font-weight:750}
.secondary-btn {background:#122129!important;color:#eaf2ef!important;border:1px solid #34515c;border-radius:9px}
.danger-btn {background:#d85d58!important;color:white!important;border-radius:9px}
.q-field__control {background:#09151a;border-radius:9px}
.q-dialog__inner > div,.q-menu {background:var(--panel);color:var(--text)}
.metric {flex:1;min-width:130px;border:1px solid var(--border);border-radius:12px;background:var(--panel);padding:14px 18px;cursor:pointer}
.metric-value {font-size:26px;font-weight:650}
.filters {display:flex;flex-wrap:wrap;gap:10px;width:100%;align-items:center}
.filters .q-field {flex:1;min-width:120px}
.issue-form {display:grid;grid-template-columns:140px minmax(0,1fr);width:100%;gap:10px 18px;align-items:start}
.issue-dialog {width:720px;max-width:95vw;max-height:90vh;overflow:auto}
.new-issue-dialog {width:800px;max-width:95vw;height:min(1000px,calc(100dvh - 40px));max-height:calc(100dvh - 40px);padding:24px;display:flex;flex-direction:column;
 --issue-box-height:clamp(150px,calc((100dvh - 470px)/2),240px)}
.new-issue-dialog .issue-form {grid-template-columns:170px minmax(0,1fr);grid-auto-rows:max-content;gap:8px 18px;flex:1;min-height:0;overflow-y:auto;padding-right:4px}
.new-issue-dialog .q-field__control {min-height:44px}
.new-issue-dialog .large-issue-text .q-field__control {height:var(--issue-box-height);min-height:var(--issue-box-height)}
.new-issue-dialog .large-issue-text .q-field__control-container {height:100%}
.new-issue-dialog .large-issue-text textarea {height:100%!important;min-height:0!important;resize:none}
.issue-footer {gap:8px}
.trend-dialog {width:1100px;max-width:95vw;max-height:calc(100dvh - 48px);overflow:auto}
.trend-select {min-width:150px}
.trend-select .q-field__control {padding:0 16px;min-height:54px}
.section-label {grid-column:1/-1;background:var(--surface);padding:8px;font-weight:700}
.ag-theme-balham-dark {--ag-background-color:#0d191f;--ag-header-background-color:#17252c;--ag-odd-row-background-color:#111e24;
 --ag-foreground-color:#f4f7f6;--ag-border-color:#29404a;--ag-selected-row-background-color:#153b30;--ag-font-family:"Segoe UI",sans-serif;--ag-font-size:13px}
.ag-cell {white-space:pre-wrap!important;line-height:1.5!important;padding:8px!important}
.q-tab-panel {padding:14px 0 0}
@media(max-width:950px){.pit-shell{flex-direction:column}.sidebar{width:100%}.sidebar .quick-actions{flex-direction:row;flex-wrap:wrap}.sidebar .snapshot{display:none}}
@media(max-width:600px){.issue-form,.new-issue-dialog .issue-form{grid-template-columns:1fr}.new-issue-dialog{padding:16px}.pit-shell{padding:8px}.metric{min-width:110px}.section-label{grid-column:1}}
'''
