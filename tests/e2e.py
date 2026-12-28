import sys,os,functools,threading,http.server,zipfile,io
from playwright.sync_api import sync_playwright, expect
root=os.path.abspath(sys.argv[1] if len(sys.argv)>1 else '.')
class Q(http.server.SimpleHTTPRequestHandler):
    def log_message(self,*a):pass
srv=http.server.ThreadingHTTPServer(('127.0.0.1',0),functools.partial(Q,directory=root));threading.Thread(target=srv.serve_forever,daemon=True).start()
csv="Campaign name,Day,Amount spent (INR),Impressions,Reach,Link clicks,Results,Purchases,Purchase conversion value,App installs\nAlpha – दिवाली,13/03/2026,Rs. 500,10000,8000,200,20,5,2500,10\nBeta,14/03/2026,1500,30000,21000,450,30,9,1200,15\nTotal,,2000,40000,29000,650,50,14,3700,25\n"
bad=[]
with sync_playwright() as p:
  for name in ['chromium','firefox','webkit']:
    try:b=getattr(p,name).launch()
    except Exception as e:print(name,'NOT AVAILABLE');continue
    for url in [f'http://127.0.0.1:{srv.server_port}/index.html','file://'+root+'/index.html']:
      pg=b.new_page(accept_downloads=True);errs=[]
      pg.on('pageerror',lambda e:errs.append(str(e)));pg.on('console',lambda m:m.type=='error' and errs.append(m.text));pg.on('dialog',lambda d:d.accept())
      try:
        pg.goto(url);pg.click('#newBtn')
        def dl(sel):
          with pg.expect_download(timeout=90000) as d:pg.click(sel)
          return open(d.value.path(),'rb').read()
        for t in ['t1','t2','t3','t4']:
          pg.click('#newBtn');pg.click(f'[data-t={t}]');pg.fill('#f_brand','Acme '+t);pg.fill('#f_dur','7')
          pg.set_input_files('#fi',files=[{'name':'a.csv','mimeType':'text/csv','buffer':csv.encode()}]);pg.wait_for_selector('#fileInfo .note')
          pg.click('#gen');pg.wait_for_selector('#report .vp canvas')
          tot=pg.evaluate("model(CUR).T");assert tot['spend']==2000 and tot['clicks']==650,tot
          assert pg.evaluate("model(CUR).D.map(d=>d.n)")==['2026-03-13','2026-03-14']
          assert dl('#bPdf')[:4]==b'%PDF';assert dl('#bPng')[:4]==b'\x89PNG'
          x=zipfile.ZipFile(io.BytesIO(dl('#bXls')));assert x.testzip() is None and 'xl/charts/chart1.xml' in x.namelist()
          pg.click('#bRe');pg.wait_for_selector('#report .vp canvas')
          pg.click('#bEdit');pg.click('[data-t=t1]');pg.click('#gen');pg.wait_for_selector('#report.t1 .vp')
        pg.click('#newBtn');pg.fill('#f_brand','Manual');pg.fill('#f_dur','0');pg.click('#mMan');pg.click('#gen');assert pg.locator('#gen').count()
        pg.fill('#f_dur','3');pg.fill('[data-i="0"][data-k=spend]','900');pg.fill('[data-i="0"][data-k=leads]','9');pg.click('#addR');pg.click('#gen');pg.wait_for_selector('#report.t1')
        assert pg.evaluate("model(CUR).T.cpa")==100
        pg.reload();pg.wait_for_selector('.hi');assert pg.locator('.hi').count()==5
        pg.fill('#q','manual');expect(pg.locator(".hi")).to_have_count(1);pg.fill('#q','')
        expect(pg.locator(".hi")).to_have_count(5);pg.click('.hi >> nth=0');pg.wait_for_selector('#report')
        pg.click('.hi .x >> nth=0');expect(pg.locator(".hi")).to_have_count(4)
        pg.click('#newBtn');pg.set_input_files('#fi',files=[{'name':'x.txt','mimeType':'text/plain','buffer':b'no'}]);pg.wait_for_selector('.t.err')
        for w in [390,820,1440]:
          pg.set_viewport_size({'width':w,'height':850});pg.wait_for_timeout(150)
          o=pg.evaluate("document.documentElement.scrollWidth-innerWidth");o>1 and bad.append(f'{name} overflow {o}px at {w}')
        pg.click('#clearAll');expect(pg.locator(".hi")).to_have_count(0)
        assert not errs,errs
        print('PASS',name,url.split(':')[0])
      except Exception as e:bad.append(f'{name} {url.split(":")[0]}: {str(e)[:300]} {errs[:3]}')
      pg.close()
    b.close()
print('\n'.join(bad) or 'ALL RAN CHECKS PASSED')
