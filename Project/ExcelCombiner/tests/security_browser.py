"""Browser security/functional regression; requires Python Playwright + Chromium."""
import json, threading, tempfile, base64, os
from pathlib import Path
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from functools import partial
from playwright.sync_api import sync_playwright

root=Path(__file__).resolve().parent.parent
headers=json.loads((root/'vercel.json').read_text())['headers'][0]['headers']
class Handler(SimpleHTTPRequestHandler):
    def end_headers(self):
        for item in headers:self.send_header(item['key'],item['value'])
        super().end_headers()

server=ThreadingHTTPServer(('127.0.0.1',0),partial(Handler,directory=str(root)))
threading.Thread(target=server.serve_forever,daemon=True).start()
url=f'http://127.0.0.1:{server.server_port}/'
with sync_playwright() as p:
    browser=p.chromium.launch(headless=True, executable_path=os.environ.get("CHROMIUM_PATH"))
    page=browser.new_page(accept_downloads=True)
    errors=[]
    page.on('pageerror',lambda e:errors.append(str(e)))
    requests=[]
    page.on('request',lambda req:requests.append(req.url))
    result=page.goto(url);assert result.status==200
    assert "connect-src 'none'" in result.headers['content-security-policy']
    assert page.evaluate("XLSX.version")=='0.20.3'
    page.evaluate("""() => {
      const sheet=XLSX.utils.aoa_to_sheet([['Item','Quantity'],['A',2],['B',4],['<img src=x onerror=alert(1)>',5]]);
      const book=XLSX.utils.book_new();XLSX.utils.book_append_sheet(book,sheet,'Sample');
      const buffer=XLSX.write(book,{bookType:'xlsx',type:'array'});
      const data=new DataTransfer();
      data.items.add(new File([buffer],'test.xlsx'));
      document.querySelector('#dropzone').dispatchEvent(new DragEvent('drop',{dataTransfer:data,bubbles:true,cancelable:true}));
    }""")
    page.locator('#worksheetSelect option[value="Sample"]').wait_for(state='attached')
    page.locator('#worksheetSelect').select_option('Sample')
    page.get_by_text('<img src=x onerror=alert(1)>',exact=True).wait_for()
    with page.expect_download() as download:
        page.locator('#combineButton').click()
    output=download.value
    assert output.suggested_filename=='combined_output.xlsx',output.suggested_filename
    data=base64.b64encode(Path(output.path()).read_bytes()).decode()
    rows=page.evaluate("""data=>XLSX.utils.sheet_to_json(XLSX.read(data,{type:'base64'}).Sheets.Combined)""",data)
    assert len(rows)==3 and rows[0]['Item']=='A' and rows[1]['Quantity']==4, rows
    assert rows[2]['Item']=='<img src=x onerror=alert(1)>'
    page.evaluate("""() => {
      const data=new DataTransfer();
      for(let i=0;i<501;i++)data.items.add(new File(['x'], i+'.xlsx'));
      document.querySelector('#dropzone').dispatchEvent(new DragEvent('drop',{dataTransfer:data,bubbles:true,cancelable:true}));
    }""")
    page.get_by_text('Select at most 500 Excel files, up to 50 MB each and 250 MB total.').wait_for()
    assert page.evaluate("""async()=>{try{await fetch('https://example.invalid/');return false}catch{return true}}""")
    assert all(r.startswith(url) for r in requests),requests
    assert not errors,errors
    browser.close()
server.shutdown()
print('Excel Combiner: production-style CSP, local parser, malicious-looking text escaped, workbook preview and download, file-count rejection, and no external network requests passed.')


