"""Verify the requested UI changes against the isolated local QA server."""
import time
from browser_smoke import Browser

b = Browser()
b.call('Emulation.setDeviceMetricsOverride',{'width':1420,'height':980,'deviceScaleFactor':1,'mobile':False})
b.call('Page.navigate',{'url':'http://127.0.0.1:8097/'})
b.wait('document.body !== null')
b.wait("document.body.innerText.includes('Made by Sankar | v4.1')")
b.wait("document.querySelector('.ag-row .ag-cell') !== null")
expected = b.evaluate("document.querySelector('.ag-row [col-id=date_reported]').innerText")
b.evaluate("window.__copies=[];Object.defineProperty(navigator,'clipboard',{configurable:true,value:{writeText:async text=>{window.__copies.push(text)}}})")
b.evaluate("(()=>{const c=document.querySelector('.ag-row [col-id=date_reported]');c.click();c.focus();})()")
time.sleep(.5)
assert b.evaluate('window.__copies.length')==0, 'A single click copied the cell'
b.evaluate("document.querySelector('.ag-row [col-id=date_reported]').dispatchEvent(new KeyboardEvent('keydown',{key:'c',ctrlKey:true,bubbles:true,cancelable:true}))")
b.wait('window.__copies.length === 1')
assert b.evaluate('window.__copies[0]')==expected, 'Ctrl+C did not copy the displayed date'
b.click('Unlock Admin')
b.input('input[type=password]','BrowserTest123!')
b.click('Unlock')
b.wait("document.body.innerText.includes('Admin unlocked')")
b.click('New Issue')
b.wait("document.querySelector('.new-issue-dialog') !== null")
sizes = b.evaluate("(()=>{const dialog=document.querySelector('.new-issue-dialog').getBoundingClientRect();const boxes=Array.from(document.querySelectorAll('.large-issue-text .q-field__control')).map(e=>e.getBoundingClientRect().height);const footer=document.querySelector('.issue-footer').getBoundingClientRect();return {height:dialog.height,boxes,footerBottom:footer.bottom,viewport:innerHeight}})()")
assert sizes['height']>=900, sizes
assert len(sizes['boxes'])==2 and abs(sizes['boxes'][0]-sizes['boxes'][1])<1, sizes
assert min(sizes['boxes'])>=220, sizes
assert sizes['footerBottom']<=sizes['viewport'], sizes
b.screenshot('.qa/new-issue-tall.png')
b.click('Cancel')
b.click('Trend Showcase')
b.wait("document.body.innerText.includes('Peak Month')")
time.sleep(.5)
padding = b.evaluate("Array.from(document.querySelectorAll('.trend-select .q-field__control')).map(e=>parseFloat(getComputedStyle(e).paddingLeft))")
assert len(padding)==3 and min(padding)>=16, padding
b.screenshot('.qa/trends-spacing.png')
b.call('Emulation.setDeviceMetricsOverride',{'width':1000,'height':620,'deviceScaleFactor':1,'mobile':False})
time.sleep(.4)
b.screenshot('.qa/trends-spacing-small.png')
b.click('Close')
b.click('New Issue')
b.wait("document.querySelector('.new-issue-dialog') !== null")
assert b.evaluate("document.querySelector('.issue-footer').getBoundingClientRect().bottom <= innerHeight")
b.screenshot('.qa/new-issue-small.png')
b.click('Cancel')
errors = [e for e in b.events if e.get('method')=='Runtime.exceptionThrown']
assert not errors,errors
print('UI checks passed: exact credit/version, no click copy, Ctrl+C copies focused cell, equal large text boxes, reachable footer, dropdown padding.')
