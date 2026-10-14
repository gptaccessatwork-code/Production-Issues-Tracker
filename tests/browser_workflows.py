from pathlib import Path
import time
import json
import urllib.request
import openpyxl
from browser_smoke import Browser

b = Browser()
b.call('Emulation.setDeviceMetricsOverride',{'width':1420,'height':900,'deviceScaleFactor':1,'mobile':False})
b.call('Page.navigate',{'url':'http://127.0.0.1:8097/'})
b.wait('document.body !== null')
b.wait("document.body.innerText.includes('TEST-SYSTEM')")
# Public issue details must be readable but locked.
b.evaluate("document.querySelector('.ag-row [col-id=system_number]').dispatchEvent(new MouseEvent('dblclick',{bubbles:true}))")
b.wait("document.body.innerText.includes('Created:')")
assert b.evaluate("document.querySelector('.q-dialog textarea').disabled")
b.click('Close')
b.click('Unlock Admin')
b.input('input[type=password]','BrowserTest123!')
b.click('Unlock')
b.wait("document.body.innerText.includes('Admin unlocked')")
# A second browser page never inherits the first page's authorization.
new_id = b.call('Target.createTarget',{'url':'http://127.0.0.1:8097/'})['targetId']
targets = json.load(urllib.request.urlopen('http://127.0.0.1:9227/json/list'))
viewer = Browser(next(t for t in targets if t['id']==new_id))
viewer.wait('document.body !== null')
viewer.wait("document.body.innerText.includes('TEST-SYSTEM')")
assert viewer.evaluate("Array.from(document.querySelectorAll('button')).find(b=>b.innerText.trim()==='New Issue').disabled")
# Edit through the browser.
b.evaluate("document.querySelector('.ag-row [col-id=system_number]').dispatchEvent(new MouseEvent('dblclick',{bubbles:true}))")
b.wait("document.body.innerText.includes('Save Changes')")
b.input('.q-dialog textarea','BROWSER-EDITED')
b.click('Save Changes')
b.wait("!document.querySelector('.q-dialog')")
b.wait("document.body.innerText.includes('BROWSER-EDITED')")
# Actual bulk file upload followed by confirmed import.
workbook = openpyxl.Workbook()
workbook.active.append(['Date Reported','System Number','Product Family','Issue Type','Issue Description','SPS Number'])
workbook.active.append(['2026-10-14','BROWSER-IMPORT','EPI','Design Error','Uploaded from browser','654321'])
upload_path = Path('.qa/browser-import.xlsx').resolve()
workbook.save(upload_path)
b.click('Bulk Import')
b.wait("document.querySelector('input[type=file]') !== null")
root = b.call('DOM.getDocument')['root']['nodeId']
node = b.call('DOM.querySelector',{'nodeId':root,'selector':'input[type=file]'})['nodeId']
b.call('DOM.setFileInputFiles',{'nodeId':node,'files':[str(upload_path)]})
b.wait("document.body.innerText.includes('ready. Click Import')")
b.click('Import')
b.wait("document.body.innerText.includes('Imported 1 issues.')")
b.click('Close')
b.wait("document.body.innerText.includes('BROWSER-IMPORT')")
# Download and read the real exported workbook.
downloads = Path('.qa/downloads').resolve()
downloads.mkdir(exist_ok=True)
b.call('Browser.setDownloadBehavior',{'behavior':'allow','downloadPath':str(downloads)})
b.click('Export Excel')
b.wait("document.body.innerText.includes('Select Export Scope')")
b.click('Export')
deadline = time.monotonic()+10
while not list(downloads.glob('*.xlsx')) and time.monotonic()<deadline:
    time.sleep(.2)
files = list(downloads.glob('*.xlsx'))
assert files, 'Export did not download'
sheet = openpyxl.load_workbook(max(files,key=lambda f:f.stat().st_mtime)).active
assert sheet['A1'].value=='ENGINEERING ISSUES LOG'
# Delete the imported record with confirmation.
b.evaluate("Array.from(document.querySelectorAll('.ag-row [col-id=system_number]')).find(e=>e.innerText==='BROWSER-IMPORT').dispatchEvent(new MouseEvent('dblclick',{bubbles:true}))")
b.wait("document.body.innerText.includes('Save Changes')")
b.click('Delete')
b.wait("document.body.innerText.includes('Permanently delete 1 issue')")
b.click('Delete')
b.wait("!document.querySelector('.q-dialog')")
b.wait("!document.body.innerText.includes('BROWSER-IMPORT')")
b.click('Lock Admin')
errors = [e for e in b.events if e.get('method')=='Runtime.exceptionThrown']
assert not errors,errors
print('Browser workflow checks passed: public read-only details, separate visitor lock, edit, upload/import, real Excel export, confirmed deletion.')
b.call('Target.closeTarget',{'targetId':new_id})
