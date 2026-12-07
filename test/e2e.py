import json, sys, urllib.request, pathlib
from playwright.sync_api import sync_playwright
BASE='http://localhost:8787'; KEY=(pathlib.Path(__file__).parent/'.testkey').read_text().strip()
R=[]
def check(n,c,i=''): R.append(bool(c)); print(('OK  ' if c else 'NG  ')+n, str(i)[:300])
def mode(m): urllib.request.urlopen(f'{BASE}/__mode?m={m}').read()
def dump(): return json.loads(urllib.request.urlopen(f'{BASE}/__dump').read())
def sheet(n): return next(s['data'] for s in dump()['sheets'] if s['name']==n)
with sync_playwright() as p:
    b=p.chromium.launch(); ctx=b.new_context(viewport={'width':390,'height':844}); pg=ctx.new_page()
    errs=[]; pg.on('pageerror',lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: d.accept())
    pg.goto(BASE); pg.wait_for_timeout(800)
    check('シート構成', [s['name'] for s in dump()['sheets']]==['app_cash','app_holdings','app_snapshots','app_assumptions','app_history'], [s['name'] for s in dump()['sheets']])
    check('初回はキー入力画面', pg.locator('#gateKey').count()==1)
    pg.fill('#gateKey','wrong'); pg.click('#gateForm button'); pg.wait_for_timeout(800)
    check('キー違いは理由を表示して入力画面', pg.locator('#gateKey').count()==1 and 'アクセスキーが違います' in pg.inner_text('#app'), pg.inner_text('#app'))
    pg.fill('#gateKey',KEY); pg.click('#gateForm button'); pg.wait_for_timeout(1200)
    check('正しいキーで開く', pg.locator('#gateKey').count()==0 and not pg.locator('#tabs').get_attribute('hidden') is not None)
    check('キーが端末に保存', pg.evaluate("localStorage.getItem('assetHome.key')")==KEY)
    reqs=[]; pg.on('request', lambda r: reqs.append(r.url))
    pg.reload(); pg.wait_for_timeout(1200)
    check('再起動後は入力不要', pg.locator('#gateKey').count()==0)
    check('キーがURLに載らない', not any(KEY in u for u in reqs), [u for u in reqs if '127.0.0.1' in u])
    # 画面と同じ順で保存
    pg.evaluate("""async()=>{const cur=ym(new Date());
      const cash=[{owner:'夫',label:'銀行',value:1500000},{owner:'妻',label:'銀行',value:1200000}];
      const holdings=[{id:'h1',name:'eMAXIS Slim 米国株式(S&P500)',category:'投資信託(つみたて)',code:'03311187',value:1200000,cost:1020000,asOf:cur,memo:'x'}];
      await apiPost({action:'saveCash',items:cash}); await apiPost({action:'saveHoldings',items:holdings});
      await apiPost({action:'saveSnapshot',doc:{id:cur,date:cur+'-01',cash:2700000,invest:1200000}});
      await apiPost({action:'saveSnapshot',doc:{id:'2026-07',date:'2026-07-01',cash:2742000,invest:2690000}});
      await apiPost({action:'saveAssumptions',data:{...S.data.assumptions,goal:20000000,hAge:35,ocrCodeMap:JSON.stringify({'03311187':'eMAXIS'})}});
      await reload();}""")
    pg.wait_for_timeout(500)
    d=pg.evaluate("S.data")
    check('保存→再読込：現金', [c['value'] for c in d['cash']]==[1500000,1200000], d['cash'])
    h=d['holdings'][0]
    check('保存→再読込：銘柄（コード・追加項目も保持）', h['code']=='03311187' and h['cost']==1020000 and h['memo']=='x', h)
    check('保存→再読込：月次（過去月含む・並び順）', [s['id'] for s in d['snapshots']]==['2026-07','2026-12'], d['snapshots'])
    a=d['assumptions']
    check('保存→再読込：設定（任意項目・文字列JSON）', a['goal']==20000000 and a['hAge']==35 and pg.evaluate("ocrCodeMap()['03311187']")=='eMAXIS' and a['bonusMonths']=='7,12', a)
    check('上書き前の履歴', len(sheet('app_history'))==6, len(sheet('app_history')))
    for t in ['home','portfolio','trend','input','exit','settings']:
        pg.click(f'#tabs [data-tab="{t}"]'); pg.wait_for_timeout(400)
    check('全タブ表示でJSエラーなし', not errs, errs)
    mode('down404'); pg.reload(); pg.wait_for_timeout(1000)
    check('404：入力画面を出さない', pg.locator('#gateKey').count()==0 and pg.locator('#retryBtn').count()==1)
    check('404：原因表示（CORSなし404は通信不可として表示）', 'サーバーに届きませんでした' in pg.inner_text('#app'), pg.inner_text('#app'))
    mode('cors-off'); pg.reload(); pg.wait_for_timeout(1000)
    check('Load failed相当：原因表示・キー保持', 'サーバーに届きませんでした' in pg.inner_text('#app') and pg.evaluate("localStorage.getItem('assetHome.key')")==KEY, pg.inner_text('#app'))
    pg.screenshot(path=str(pathlib.Path(__file__).parent/'shot-home-error.png'))
    mode('normal'); pg.click('#retryBtn'); pg.wait_for_timeout(1200)
    check('復旧後「もう一度読み込む」で開く', pg.locator('#retryBtn').count()==0 and pg.locator('#gateKey').count()==0)
    pg.screenshot(path=str(pathlib.Path(__file__).parent/'shot-home.png'))
    check('JSエラーなし', not errs, errs)
    b.close()
print(f'\n{sum(R)}/{len(R)} passed'); sys.exit(0 if all(R) else 1)
