"""Local QA via an isolated Chrome debugging session (no downloaded browser tools)."""
import base64
import json
from pathlib import Path
import time
import urllib.request
import websocket


class Browser:
    def __init__(self, target=None):
        targets = json.load(urllib.request.urlopen('http://127.0.0.1:9227/json/list'))
        target = target or next(t for t in targets if t['type']=='page')
        self.socket = websocket.create_connection(target['webSocketDebuggerUrl'],timeout=10)
        self.sequence = 0
        self.events = []
        self.call('Runtime.enable')
        self.call('Page.enable')

    def call(self, method, params=None):
        self.sequence += 1
        self.socket.send(json.dumps({'id':self.sequence,'method':method,'params':params or {}}))
        while True:
            response = json.loads(self.socket.recv())
            if response.get('id')==self.sequence:
                if 'error' in response:
                    raise RuntimeError(response['error'])
                return response.get('result',{})
            self.events.append(response)

    def evaluate(self, expression):
        result = self.call('Runtime.evaluate',{'expression':expression,'returnByValue':True,'awaitPromise':True})
        if 'exceptionDetails' in result:
            raise RuntimeError(result['exceptionDetails'])
        return result.get('result',{}).get('value')

    def wait(self, expression, seconds=10):
        deadline = time.monotonic()+seconds
        while time.monotonic()<deadline:
            if self.evaluate(expression):
                return
            time.sleep(.15)
        raise AssertionError('Timed out: '+expression+'\n'+str(self.evaluate('document.body.innerText')))

    def click(self, label):
        self.evaluate(f"Array.from(document.querySelectorAll('button')).filter(b=>b.innerText.trim()=={json.dumps(label)} && b.getClientRects().length).at(-1).click()")
        time.sleep(.4)

    def input(self, selector, value):
        self.evaluate(f"(()=>{{let e=document.querySelector({json.dumps(selector)});e.value={json.dumps(value)};e.dispatchEvent(new Event('input',{{bubbles:true}}));e.dispatchEvent(new Event('change',{{bubbles:true}}));}})()")
        time.sleep(.2)

    def screenshot(self, path):
        data = self.call('Page.captureScreenshot',{'format':'png','captureBeyondViewport':False})['data']
        Path(path).write_bytes(base64.b64decode(data))


if __name__=='__main__':
    b = Browser()
    b.call('Emulation.setDeviceMetricsOverride',{'width':1420,'height':900,'deviceScaleFactor':1,'mobile':False})
    b.call('Page.navigate',{'url':'http://127.0.0.1:8097/'})
    b.wait('document.body !== null')
    b.wait("document.body.innerText.includes('TEST-SYSTEM')")
    assert b.evaluate("Array.from(document.querySelectorAll('button')).find(b=>b.innerText.trim()==='New Issue').disabled")
    b.screenshot('.qa/pit-desktop.png')
    b.click('Unlock Admin')
    b.input('input[type=password]','BrowserTest123!')
    b.click('Unlock')
    b.wait("document.body.innerText.includes('Admin unlocked')")
    b.click('New Issue')
    b.wait("document.body.innerText.includes('New Engineering Issue')")
    b.input('.q-dialog textarea','BROWSER-NEW')
    b.input('.q-dialog textarea:nth-of-type(1)','BROWSER-NEW')
    b.evaluate("(()=>{let es=document.querySelectorAll('.q-dialog textarea'); es[1].value='Created in browser';es[1].dispatchEvent(new Event('input',{bubbles:true}));let inputs=document.querySelectorAll('.q-dialog input');let e=inputs[inputs.length-2];e.value='987654';e.dispatchEvent(new Event('input',{bubbles:true}));})()")
    b.click('Submit')
    b.wait("!document.querySelector('.q-dialog')")
    b.wait("document.body.innerText.includes('BROWSER-NEW')")
    b.click('Trend Showcase')
    b.wait("document.body.innerText.includes('Peak Month')")
    b.screenshot('.qa/pit-trends.png')
    b.click('Close')
    b.click('Bulk Import')
    b.wait("document.body.innerText.includes('Download Template')")
    b.click('Close')
    b.click('Export Excel')
    b.wait("document.body.innerText.includes('Select Export Scope')")
    b.click('Cancel')
    b.click('Lock Admin')
    b.wait("document.body.innerText.includes('View only')")
    b.call('Emulation.setDeviceMetricsOverride',{'width':1000,'height':620,'deviceScaleFactor':1,'mobile':False})
    b.screenshot('.qa/pit-minimum.png')
    assert b.evaluate('document.documentElement.scrollWidth <= window.innerWidth')
    b.call('Emulation.setDeviceMetricsOverride',{'width':1920,'height':1080,'deviceScaleFactor':1,'mobile':False})
    b.screenshot('.qa/pit-large.png')
    b.call('Emulation.setDeviceMetricsOverride',{'width':600,'height':900,'deviceScaleFactor':1,'mobile':False})
    time.sleep(.4)
    b.screenshot('.qa/pit-narrow.png')
    assert b.evaluate('document.documentElement.scrollWidth <= window.innerWidth')
    errors = [e for e in b.events if e.get('method')=='Runtime.exceptionThrown']
    assert not errors, errors
    print('Browser smoke checks passed: locked viewer, admin unlock, create issue, trends, import/export dialogs, relock, responsive widths.')
