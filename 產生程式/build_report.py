# -*- coding: utf-8 -*-
"""全聯A/B級巡補週進度報表產生程式
用法：py -I build_report.py <工作管理.xlsx> <客戶資料.xlsx> <週一 YYYY-MM-DD> <輸出資料夾> <巡補回報.xlsx>... [--note="這版改了什麼"]（給 --note 就新增版本序號＝版本紀錄.json 最大序號+1；沒給就沿用最新序號重產）
classic＝比照打卡異常檢核工具版面（v0.1）；nordic＝北歐量販風、數字可點選下鑽、麵包屑與返回上一步（v0.2）
"""
import sys, os, re, html, json, hashlib, zipfile, datetime as dt, collections
import xml.etree.ElementTree as ET
import openpyxl

VER = 'v0.1'
VERLIST = []
OFFICE_ORDER = ['景美', '新店', '七堵', '中正', '三重', '三峽', '板橋', '蘆洲', '中和', '艋舺', '士林', '大安', '土城', '新莊', '行銷課']
DENSE_DAYS = 7          # 已停用（v0.3 起 B級密集改依「同一週」判定，見 b_status）
FLOW_KEY = '「全聯社」巡補回報'


def oidx(o):
    for i, k in enumerate(OFFICE_ORDER):
        if o and o.startswith(k):
            return i
    return 99


def d(s):
    s = str(s or '').strip()
    return dt.date.fromisoformat(s[:10]) if re.match(r'\d{4}-\d{2}-\d{2}', s) else None


def cs(s):
    return re.sub(r'^[\*＊\s]+', '', str(s or '')).strip()


def pname(s):
    s = cs(s)
    return s.split('-')[0] if re.search(r'-\d+$', s) else s


def rows_of(p):
    ws = openpyxl.load_workbook(p, read_only=True).worksheets[0]
    return list(ws.iter_rows(values_only=True))


def load_stores(p):
    R = rows_of(p); h = list(R[0]); ix = {k: h.index(k) for k in h if k}
    st = {}
    for r in R[1:]:
        if r[ix['店家型態']] != '全聯社' or r[ix['營業狀態']] != '營業中' or r[ix['客戶等級']] != 'S':
            continue
        lv = r[ix['店家等級']]
        if lv not in ('連鎖超市A', '連鎖超市B'):
            continue
        code = r[ix['店家代碼']]
        st[code] = dict(code=code, name=r[ix['店家名稱']], lv=lv[-1], ofc=r[ix['營業所/課']] or '其他',
                        man=pname(r[ix['執行人員']]), addr=r[ix['店家地址']] or '')
    return st


def load_visits(p):
    R = rows_of(p); h = list(R[0]); ix = {k: h.index(k) for k in h if k}
    vis = collections.defaultdict(lambda: collections.defaultdict(set))  # code -> date -> {人員}
    maxts = ''
    for r in R[1:]:
        if FLOW_KEY not in str(r[ix['工作流程']]) or r[ix['任務狀態']] != '完成':
            continue
        ts = r[ix['打卡時間']] or r[ix['工作可執行期間']]
        day = d(ts)
        if not day:
            continue
        maxts = max(maxts, str(ts))
        vis[r[ix['店家代碼']]][day].add(pname(r[ix['業務員']]))
    rng = (min(str(r[ix['工作可執行期間']]) for r in R[1:]), max(str(r[ix['打卡時間']] or '') for r in R[1:]))
    return vis, rng


ACT_ORDER = '督巡查到'


def act_codes(flow):
    """月總覽代碼（v1.3）：工作流程含「督導」→督、含「巡補回報」→巡、含「查核」→查；三者都沒有（只有到站打卡＋必填問卷等）→到"""
    f = str(flow or '')
    # 使用者 2026-12-30 11:15 決定（#015）：工作管理裡有查核、巡補、督導都一併顯示（例：巡查、督巡查）
    c = ('督' if '督導' in f else '') + ('巡' if '巡補回報' in f else '') + ('查' if '查核' in f else '')
    return c or '到'


def load_acts(p):
    """所有已完成的全聯社任務：code -> date -> {人員: 代碼集合}（同人同日多筆合併）"""
    R = rows_of(p); h = list(R[0]); ix = {k: h.index(k) for k in h if k}
    acts = collections.defaultdict(lambda: collections.defaultdict(lambda: collections.defaultdict(set)))
    flows = collections.Counter()
    for r in R[1:]:
        if r[ix['店家型態']] != '全聯社' or r[ix['任務狀態']] != '完成':
            continue
        day = d(r[ix['打卡時間']] or r[ix['工作可執行期間']])
        if not day:
            continue
        c = act_codes(r[ix['工作流程']])
        for item in str(r[ix['工作流程']] or '').split(','):
            flows[(item.strip(), act_codes(item) if item.strip() not in ('到站打卡', '「※必填－訪店紀錄」') else '到')] += 1
        acts[r[ix['店家代碼']]][day][pname(r[ix['業務員']])].update(c)
        if '查' in c and '巡' not in c:
            CK_ONLY.add((r[ix['店家代碼']], day))
    return acts, flows


CK_ONLY = set()   # 獨立查核任務（不含巡補）的 (店家代碼, 日期)，只用來回報對照數字


def eff_count(days):
    """B級：當月有巡補的週數（週一～週日；同店同日已先合併為 1 次）"""
    return len({x.isocalendar()[:2] for x in days})


def b_status(days, asof):
    """B級規則（使用者 2026-12-17 確認）：間隔天數本身不算密集（隔 1 天也可以）；
    當月所有巡補集中在同一週、之後整月都沒再巡補＝密集；月份未結束時只標「密集風險」，月底後才定案。"""
    if not days: return '未到'
    if len(days) == 1: return '1次'
    if eff_count(days) >= 2: return '達成'
    m_end = (days[0].replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
    return '密集' if asof >= m_end else '密集風險'


# ---------- 照片：讀 xlsx 內嵌圖（drawing 錨點列 → 資料列），只取「啤酒」冰箱陳列欄 ----------
NS = {'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'pr': 'http://schemas.openxmlformats.org/package/2006/relationships'}


def extract_photos(p, outdir, wk0, wk1, seen):
    R = rows_of(p)
    h0 = [str(x or '').strip() for x in R[0]]; h1 = [str(x or '').strip() for x in R[1]]
    fcol = next(i for i, x in enumerate(h1) if '啤酒」冰箱' in x)
    h0 = [('打卡時間' if (x == '回報時間' and '打卡時間' not in h0) else x) for x in h0]  # 有的匯出欄名是「回報時間」
    ci = {k: h0.index(k) for k in ('店家', '店家代碼', '業務員', '營業所/課', '打卡時間')}
    z = zipfile.ZipFile(p)
    dr = [n for n in z.namelist() if re.match(r'xl/drawings/drawing\d+\.xml$', n)]
    got = []
    for dn in dr:
        rels = ET.fromstring(z.read(dn.replace('drawings/', 'drawings/_rels/') + '.rels'))
        rmap = {e.get('Id'): e.get('Target') for e in rels.findall('pr:Relationship', NS)}
        root = ET.fromstring(z.read(dn))
        for anc in list(root):
            fr = anc.find('xdr:from', NS)
            blip = anc.find('.//a:blip', NS)
            if fr is None or blip is None:
                continue
            row = int(fr.find('xdr:row', NS).text); col = int(fr.find('xdr:col', NS).text)
            if col != fcol or row < 2 or row >= len(R):
                continue
            r = R[row]
            day = d(r[ci['打卡時間']])
            if not day or not (wk0 <= day <= wk1):
                continue
            tgt = rmap[blip.get('{%s}embed' % NS['r'])]
            media = os.path.normpath(os.path.join('xl/drawings', tgt)).replace('\\', '/')
            data = z.read(media)
            code = r[ci['店家代碼']]
            key = (code, day, hashlib.md5(data).hexdigest())
            if key in seen:
                continue
            seen.add(key)
            ofc = r[ci['營業所/課']] or '其他'
            sub = os.path.join('照片', day.strftime('%m%d'), ofc)
            os.makedirs(os.path.join(outdir, sub), exist_ok=True)
            n = sum(1 for k in seen if k[0] == code and k[1] == day)
            ext = '.jpg' if data[:3] == b'\xff\xd8\xff' else '.png' if data[:4] == b'\x89PNG' else (os.path.splitext(media)[1].lower() or '.jpg')
            safe = re.sub(r'[\\/:*?"<>|]', '_', str(r[ci['店家']]))
            fn = os.path.join(sub, f"{day.strftime('%m%d')}_{safe}_{pname(r[ci['業務員']])}_{n}{ext}")
            with open(os.path.join(outdir, fn), 'wb') as f:
                f.write(data)
            got.append(dict(code=code, day=day, file=fn.replace('\\', '/'), store=r[ci['店家']], ofc=ofc,
                            man=pname(r[ci['業務員']])))
    return got


# ---------- HTML ----------
CSS = """
:root{--bg:#f8fafc;--card:#fff;--tx:#0f172a;--mu:#3d5a80;--bd:#e2e8f0;--ac:#2563eb;--hd:#eff6ff;--am:#dc2626;--ok:#16a34a;--wa:#d97706}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--tx);font:14px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,"Noto Sans TC","Microsoft JhengHei",sans-serif}
.hdr{background:linear-gradient(180deg,#1e293b,#0f172a);color:#fff;padding:.5rem 1rem;display:flex;align-items:center;gap:.7rem;position:sticky;top:0;z-index:30;border-bottom:2px solid var(--ac);flex-wrap:wrap}
.hdr h1{font-size:1.05rem;font-weight:800;margin:0;white-space:nowrap}.ver{font-size:.72rem;font-weight:800;padding:.1rem .5rem;border-radius:99px;background:rgba(96,165,250,.25);color:#bfdbfe}
.hsub{font-size:.75rem;color:#93c5fd;font-weight:700}.sp{flex:1}
.card{background:#fff;margin:.7rem 1rem;border:1px solid var(--bd);border-radius:.8rem;box-shadow:0 1px 2px rgba(15,23,42,.05);padding:.6rem .8rem}
.mu{color:var(--mu);font-size:.8rem}
.kpis{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:.6rem;margin:.7rem 1rem}
.kpi{background:#fff;border:1px solid var(--bd);border-left:5px solid var(--ac);border-radius:.8rem;padding:.55rem .8rem;box-shadow:0 1px 2px rgba(15,23,42,.05)}
.kpi .t{font-size:.78rem;color:var(--mu);font-weight:700}.kpi b{display:block;font-size:1.6rem;line-height:1.2;color:#1e3a8a}.kpi span{font-size:.75rem;color:var(--mu)}
.kpi.r{border-left-color:var(--am)}.kpi.r b{color:var(--am)}.kpi.w{border-left-color:var(--wa)}.kpi.w b{color:var(--wa)}.kpi.g{border-left-color:var(--ok)}
.tabs{display:flex;gap:6px;flex-wrap:wrap;margin:.2rem 1rem}.tabs button{font:inherit;border:1px solid #bfdbfe;color:#1e3a8a;background:#fff;border-radius:6px;padding:5px 12px;font-weight:700;cursor:pointer}
.tabs button.on{background:var(--ac);color:#fff;border-color:var(--ac);box-shadow:0 2px 8px -3px var(--ac)}
.ofs{display:flex;gap:6px;flex-wrap:wrap;margin:.5rem 1rem}.ofs button{font:inherit;border:1px solid #bfdbfe;background:#fff;color:#1e3a8a;border-radius:99px;padding:3px 12px;cursor:pointer;font-size:.82rem}.ofs button.on{background:#1e3a8a;color:#fff}
.tw{overflow:auto;max-height:70vh}table{border-collapse:collapse;width:100%;font-size:.82rem}
th,td{border-bottom:1px solid var(--bd);padding:5px 8px;text-align:left;white-space:nowrap}th{background:#1e293b;color:#fff;position:sticky;top:0;font-weight:800;z-index:1}
td.n,th.n{text-align:right}tbody tr:hover td{background:#eff6ff}tr.tot td{background:#1e3a8a;color:#fff;font-weight:700}
.tag{border-radius:10px;padding:1px 8px;font-size:.75rem;color:#fff;font-weight:700}.t-ok{background:#16a34a}.t-no{background:#dc2626}.t-de{background:#d97706}.t-one{background:#64748b}
.bar{display:inline-block;height:8px;border-radius:4px;background:#dbeafe;width:90px;vertical-align:middle;overflow:hidden}.bar i{display:block;height:100%;background:var(--ac)}
.dot{display:inline-block;min-width:34px;text-align:center;border-radius:6px;padding:0 4px;font-size:.75rem}.d1{background:#dbeafe;color:#1e3a8a;font-weight:700}.d0{color:#cbd5e1}
.sec{font-weight:800;color:#1e3a8a;margin:.2rem 0 .4rem}
.ph{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:10px}
.pc{border:1px solid var(--bd);border-radius:.6rem;overflow:hidden;background:#fff}.pc .im{display:flex;gap:2px;overflow-x:auto;background:#0f172a}
.pc img{height:200px;width:auto;object-fit:cover;cursor:zoom-in}.pc .cap{padding:4px 8px;font-size:.78rem}
.note li{margin:2px 0}
.hidden{display:none!important}
#zoom{position:fixed;inset:0;background:rgba(0,0,0,.85);display:flex;align-items:center;justify-content:center;z-index:99}#zoom img{max-width:95vw;max-height:95vh}
@media print{.hdr{position:static}.tabs,.ofs{display:none}.pg{display:block!important}.tw{max-height:none}}
@media (max-width:760px){.kpis{grid-template-columns:repeat(2,minmax(0,1fr))}}
"""


def esc(x):
    return html.escape(str(x if x is not None else ''))


NORDIC_CSS = """
:root{--blue:#0058a3;--blue2:#004f93;--yel:#ffdb00;--ink:#111;--mu:#484848;--mu2:#767676;--gray:#f5f5f5;--line:#dfdfdf;--red:#cc0008;--grn:#0a8a00;--org:#b35c00}
*{box-sizing:border-box}html{scroll-behavior:smooth}
body{margin:0;background:#fff;color:var(--ink);font:15px/1.55 "Noto Sans TC","Microsoft JhengHei",Arial,sans-serif;-webkit-font-smoothing:antialiased}
button{font:inherit;cursor:pointer}
.top{position:sticky;top:0;z-index:40;background:#fff;border-bottom:1px solid var(--line)}
.bar1{display:flex;align-items:center;gap:14px;padding:12px 28px;flex-wrap:wrap}
.brand{font-weight:800;font-size:1.15rem;letter-spacing:-.01em;cursor:pointer}
.vp{background:var(--yel);color:var(--ink);font-weight:800;font-size:.72rem;border-radius:99px;padding:3px 10px}
.meta{color:var(--mu2);font-size:.8rem}.sp{flex:1}
.nav{display:flex;gap:6px;flex-wrap:wrap}
.nav button,.pill{border:1px solid var(--line);background:#fff;color:var(--ink);border-radius:64px;padding:7px 16px;font-weight:700;font-size:.85rem;transition:border-color .15s,background .15s}
.nav button:hover,.pill:hover{border-color:var(--ink)}
.nav button.on,.pill.on{background:var(--ink);color:#fff;border-color:var(--ink)}
.pill .c{font-weight:400;margin-left:6px;opacity:.75}.pill.z{color:#aaa}
.bar2{display:flex;align-items:center;gap:10px;padding:8px 28px 10px;flex-wrap:wrap}
.back{border:0;background:var(--blue);color:#fff;border-radius:64px;padding:7px 16px;font-weight:700;font-size:.85rem}
.back:disabled{background:#cfd8e3;cursor:default}
.crumb{display:flex;gap:4px;flex-wrap:wrap;align-items:center;font-size:.85rem;color:var(--mu2)}
.crumb a{color:var(--ink);text-decoration:underline;cursor:pointer}.crumb b{color:var(--ink)}.crumb i{font-style:normal;color:#bbb;margin:0 2px}
main{max-width:none;margin:0;padding:22px 32px 60px}
h2{font-size:2rem;line-height:1.2;font-weight:800;letter-spacing:-.02em;margin:6px 0 4px}
h3{font-size:1.2rem;font-weight:800;margin:28px 0 12px}
.lead{color:var(--mu);margin:0 0 18px}
.kpis{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:14px}
.kpi{background:var(--gray);border-radius:16px;padding:18px 18px 16px;cursor:pointer;transition:transform .15s,box-shadow .15s;position:relative}
.kpi:hover{transform:translateY(-2px);box-shadow:0 10px 24px -12px rgba(0,0,0,.35)}
.kpi .t{font-size:.82rem;font-weight:700;color:var(--mu)}
.kpi .v{font-size:2.3rem;font-weight:800;line-height:1.15;letter-spacing:-.02em;margin:6px 0 4px}
.kpi .s{font-size:.8rem;color:var(--mu)}
.kpi.hl{background:var(--yel)}.kpi.hl .t,.kpi.hl .s{color:var(--ink)}
.kpi.bl{background:var(--blue);color:#fff}.kpi.bl .t,.kpi.bl .s{color:#dbe8f5}.kpi.bl .ln{color:#fff}
.kpi .go{position:absolute;right:14px;top:14px;width:28px;height:28px;border-radius:50%;background:#fff;color:var(--ink);display:flex;align-items:center;justify-content:center;font-weight:800;font-size:.9rem}
.ln{color:var(--blue);text-decoration:underline;text-underline-offset:3px;cursor:pointer;font-weight:700;background:none;border:0;padding:0}
.ln:hover{color:var(--ink)}.ln.z{color:#bbb;text-decoration:none;cursor:default;font-weight:400}
.days{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:10px}
.day{border:1px solid var(--line);border-radius:16px;padding:12px 14px}.day .w{font-size:.8rem;color:var(--mu2);font-weight:700}.day .n{font-size:1.5rem;font-weight:800}
.day.fut{background:var(--gray);border-color:var(--gray)}
.tw{overflow:auto;border:1px solid var(--line);border-radius:16px;max-height:72vh}
table{border-collapse:separate;border-spacing:0;width:100%;font-size:.88rem}
th,td{padding:10px 14px;text-align:left;white-space:nowrap;border-bottom:1px solid var(--line)}
th{position:sticky;top:0;background:#fff;font-weight:800;font-size:.8rem;color:var(--mu);z-index:1;border-bottom:2px solid var(--ink)}
td.n,th.n{text-align:right}tbody tr:last-child td{border-bottom:0}
tbody tr.rk{cursor:pointer}tbody tr.rk:hover td{background:#f7f9fc}
tr.tot td{background:var(--gray);font-weight:800}
th.c1,td.c1{position:sticky;left:0;background:#fff}th.c1{z-index:2}tr.tot td.c1{background:var(--gray)}
.tag{display:inline-block;border-radius:64px;padding:2px 10px;font-size:.75rem;font-weight:800}
.t-ok{background:#e3f4e1;color:var(--grn)}.t-no{background:#fde7e8;color:var(--red)}.t-de{background:#fff1d6;color:var(--org)}.t-one{background:#e8eef6;color:var(--blue)}
.pbar{display:inline-block;width:80px;height:6px;border-radius:6px;background:#e5e5e5;vertical-align:middle;margin-right:8px;overflow:hidden}.pbar i{display:block;height:100%;background:var(--blue)}
.dot{display:inline-block;width:26px;height:26px;line-height:26px;border-radius:50%;text-align:center;font-size:.78rem;font-weight:800}
.dot.y{background:var(--blue);color:#fff}.dot.n{background:var(--gray);color:#bbb}
.fl{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:8px 0}.fl .lb{font-size:.8rem;font-weight:800;color:var(--mu);min-width:54px}
.cnt{font-size:.9rem;color:var(--mu);margin:14px 0 10px}.cnt b{color:var(--ink);font-size:1.1rem}
.sc{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.box{background:var(--gray);border-radius:16px;padding:18px 20px}
.box dl{display:grid;grid-template-columns:88px 1fr;gap:6px 10px;margin:0}.box dt{color:var(--mu2);font-size:.85rem}.box dd{margin:0;font-weight:700}
.wk{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:8px}
.wk div{background:#fff;border-radius:12px;padding:10px;text-align:center;font-size:.8rem}.wk div.y{background:var(--blue);color:#fff}.wk div b{display:block;font-size:.95rem}
.vl{list-style:none;padding:0;margin:0}.vl li{padding:8px 0;border-bottom:1px solid var(--line);display:flex;gap:10px}.vl li:last-child{border:0}.vl .gap{color:var(--mu2);font-size:.8rem;margin-left:auto}
.vl .gap.bad{color:var(--org);font-weight:700}
.ph{display:grid;grid-template-columns:repeat(auto-fill,minmax(240px,1fr));gap:16px}
.pc{border-radius:16px;overflow:hidden;background:var(--gray)}
.pc .im{display:flex;gap:2px;overflow-x:auto;background:#000}.pc img{height:240px;width:auto;cursor:zoom-in;display:block}
.pc .cap{padding:10px 14px;font-size:.85rem}.pc .cap .ln{font-size:.95rem}
.note{background:var(--gray);border-radius:16px;padding:18px 24px}.note li{margin:6px 0}
.empty{background:var(--gray);border-radius:16px;padding:28px;text-align:center;color:var(--mu)}
#zoom{position:fixed;inset:0;background:rgba(0,0,0,.88);display:flex;align-items:center;justify-content:center;z-index:99;cursor:zoom-out}#zoom img{max-width:95vw;max-height:95vh;border-radius:8px}
@media (min-width:901px) and (max-width:1300px){body:not(.mob) .kpis{grid-template-columns:repeat(3,minmax(0,1fr))}}
@media (max-width:900px){.kpis{grid-template-columns:repeat(2,minmax(0,1fr))}.days,.wk{grid-template-columns:repeat(4,minmax(0,1fr))}.sc{grid-template-columns:1fr}main,.bar1,.bar2{padding-left:14px;padding-right:14px}h2{font-size:1.5rem}}
@media print{.top{position:static}.back,.nav{display:none}.tw{max-height:none}}
"""

NORDIC_JS = r"""
const D=window.PXDATA;
const MOB=document.body.classList.contains('mob');
const S=D.stores,SM=Object.fromEntries(S.map(s=>[s.c,s])),PH=D.photos,NT=D.notes,M=D.meta,WK=M.weeks,WM=Object.fromEntries(WK.map(w=>[w.k,w]));
const $=s=>document.querySelector(s),esc=x=>String(x??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const so=o=>o.replace('營業所',''),md=d=>d.slice(5).replace('-','/'),WD='日一二三四五六',wd=d=>WD[new Date(d+'T00:00').getDay()];
const addD=(d,n)=>{const x=new Date(d+'T00:00');x.setDate(x.getDate()+n);return x.getFullYear()+'-'+String(x.getMonth()+1).padStart(2,'0')+'-'+String(x.getDate()).padStart(2,'0')};
const monOf=d=>{const x=new Date(d+'T00:00');return addD(d,-((x.getDay()+6)%7))};
const AST=['已到','未到'],BST=['達成','密集','密集風險','1次','未到'];
const TAG={'已到':'t-ok','達成':'t-ok','未到':'t-no','密集':'t-de','密集風險':'t-de','1次':'t-one','尚缺':'t-no'};
const tag=t=>`<span class="tag ${TAG[t]}">${t}</span>`;
// ---- 週別：A級看所選週；B級看當月、計到所選週週日（或資料截止日） ----
let W=WK[WK.length-1];
function wkDays(w){const a=[];for(let i=0;i<7;i++)a.push(addD(w.k,i));return a}
function inW(d,w){return d>=w.s&&d<=w.e}
function cut(w){return w.e<M.asofd?w.e:M.asofd}
function bStat(s,w){const ds=Object.keys(s.p).filter(d=>d<=cut(w)).sort();if(!ds.length)return '未到';if(ds.length===1)return '1次';
 if(new Set(ds.map(monOf)).size>=2)return '達成';return cut(w)>=M.mend?'密集':'密集風險'}
function stOf(s,w){if(s.lv==='A')return Object.keys(s.p).some(d=>inW(d,w))?'已到':'未到';return bStat(s,w)}
function moDays(s,w){return Object.keys(s.p).filter(d=>d<=cut(w)).sort()}
// ---- 查核（#015）：每家店每月至少 1 次；工作流程含「查核」且任務完成就算（含巡補任務附帶的查核）；同店同日只算 1 次 ----
function ckDays(s,w){const mo=M.mend.slice(0,7);return Object.entries(s.v||{}).filter(([d,L])=>d.startsWith(mo)&&d<=cut(w)&&L.some(x=>x[1].includes('查'))).map(([d])=>d).sort()}
function ckOf(s,w){return ckDays(s,w).length?'已查':'未查'}
function dgDays(s,w){const mo=M.mend.slice(0,7);return Object.entries(s.v||{}).filter(([d,L])=>d.startsWith(mo)&&d<=cut(w)&&L.some(x=>x[1].includes('督'))).length}
function wPh(c,w){return (PH[c]||[]).filter(x=>inW(x.d,w))}
function wNt(c,w){return (NT[c]||[]).filter(x=>inW(x.d,w))}
// ---- 狀態 ⇄ 網址 hash ----
const enc=st=>'#'+new URLSearchParams(Object.entries(st).filter(([k,v])=>v!==''&&v!=null)).toString();
const dec=h=>{const p=new URLSearchParams(h.replace(/^#/,''));const o={};p.forEach((v,k)=>o[k]=v);if(!o.v)o.v='home';if(!o.w||!WM[o.w])o.w=WK[WK.length-1].k;return o};
let CUR={v:'home',w:WK[WK.length-1].k};
function go(st){st={w:CUR.w,...st};const h=enc(st);if(h===location.hash)return;location.hash=h}
const ln=(n,st,cls='')=>n?`<button class="ln ${cls}" data-go='${esc(JSON.stringify(st))}'>${n}</button>`:`<span class="ln z">0</span>`;
// ---- 歷史堆疊（麵包屑） ----
const SS={get(){try{return sessionStorage.getItem('px_stk2')}catch(e){return null}},set(v){try{sessionStorage.setItem('px_stk2',v)}catch(e){}}};
let STK=JSON.parse(SS.get()||'[]');
function track(h){const i=STK.lastIndexOf(h);if(i>=0)STK=STK.slice(0,i+1);else STK.push(h);SS.set(JSON.stringify(STK))}
function label(st){const w=WM[st.w]||W,wl=w.short;
 if(st.v==='home')return '週總覽 '+wl;
 if(st.v==='list'){const a=[st.lv==='AB'?'A＋B級':st.lv==='B'?'B級':'A級'];if(st.ck)a.push('查核'+st.ck);if(st.o)a.push(so(st.o));if(st.d)a.push(md(st.d)+'到店');if(st.st)a.push(st.st);if(st.m)a.push(st.m);if(st.nt)a.push('有備註');return a.join('・')}
 if(st.v==='store')return (SM[st.c]||{}).n||st.c;
 if(st.v==='photos'){const a=['冰箱照'];if(st.d)a.push(md(st.d));if(st.o)a.push(so(st.o));return a.join('・')}
 if(st.v==='notes'){const a=['訪員備註'];if(st.o)a.push(so(st.o));return a.join('・')}
 if(st.v==='month'){const a=['月總覽'];if(st.o)a.push(so(st.o));if(st.lv)a.push(st.lv+'級');if(st.m)a.push(st.m);return a.join('・')}
 if(st.v==='rules')return '規則與假設';return st.v}
// ---- 篩選 ----
function sel(st){return S.filter(s=>{
 if(st.lv!=='AB'&&s.lv!==(st.lv||'A'))return false;
 if(st.ck&&ckOf(s,W)!==st.ck)return false;
 if(st.o&&s.o!==st.o)return false;
 if(st.m&&s.m!==st.m)return false;
 if(st.d&&!(s.p[st.d]))return false;
 if(st.nt&&!wNt(s.c,W).length)return false;
 if(st.st){const t=stOf(s,W);if(st.st==='尚缺'){if(!(t==='1次'||t==='未到'))return false}else if(t!==st.st)return false}
 return true})}
const pc=(a,b)=>b?(a/b*100).toFixed(1)+'%':'—';
// ---- 照片全螢幕（左右滑動切換） ----
let ZL=[],ZI=0;
function zShow(){const z=$('#zoom');if(!z)return;z.querySelector('img').src=ZL[ZI].src;z.querySelector('.zc').textContent=(ZI+1)+' / '+ZL.length+'　'+(ZL[ZI].closest('.pc')?.querySelector('.cap')?.innerText.replace(/\n/g,' ')||'')}
function zStep(k){ZI=(ZI+k+ZL.length)%ZL.length;zShow()}
function openZoom(im){ZL=[...document.querySelectorAll('.pc img')];ZI=ZL.indexOf(im);const z=document.createElement('div');z.id='zoom';
 z.innerHTML='<img alt=""><button class="zx" aria-label="關閉">✕</button><button class="zp" aria-label="上一張">‹</button><button class="zn" aria-label="下一張">›</button><div class="zc"></div>';
 let sx=null;z.addEventListener('touchstart',e=>{sx=e.touches[0].clientX},{passive:true});
 z.addEventListener('touchend',e=>{if(sx==null)return;const dx=e.changedTouches[0].clientX-sx;sx=null;if(Math.abs(dx)>40)zStep(dx<0?1:-1)});
 z.onclick=e=>{if(e.target.closest('.zp'))zStep(-1);else if(e.target.closest('.zn'))zStep(1);else if(e.target.closest('.zx')||e.target===z)z.remove()};
 document.body.appendChild(z);zShow()}
// ---- 手機版卡片 ----
function mOff(A,B,c){return '<div class="mo">'+[...M.offices,''].map(o=>{const a=A.filter(s=>!o||s.o===o),b=B.filter(s=>!o||s.o===o),ad=c(a,'已到'),oo=o||'';
 const nn=a.reduce((t,s)=>t+wNt(s.c,W).length,0),np=a.reduce((t,s)=>t+wPh(s.c,W).length,0),ab=a.concat(b),kd=ab.filter(s=>ckOf(s,W)==='已查').length;
 return `<div class="moc ${o?'':'tot'}"><div class="mh">${o?ln(so(o)+'營業所',{v:'list',lv:'A',o}):'<b>全部合計</b>'}<span class="mp">A級 ${pc(ad,a.length)}</span></div><div class="pbar w"><i style="width:${a.length?ad/a.length*100:0}%"></i></div>
 <div class="mr ma"><span class="k">A級</span>已到 ${ln(ad,{v:'list',lv:'A',o:oo,st:'已到'})} / ${ln(a.length,{v:'list',lv:'A',o:oo})}<span class="d">未到 ${ln(a.length-ad,{v:'list',lv:'A',o:oo,st:'未到'})}</span></div>
 <div class="mr mb"><span class="k">B級</span>達成 ${ln(c(b,'達成'),{v:'list',lv:'B',o:oo,st:'達成'})} / ${ln(b.length,{v:'list',lv:'B',o:oo})}<span class="d">1次 ${ln(c(b,'1次'),{v:'list',lv:'B',o:oo,st:'1次'})}・未到 ${ln(c(b,'未到'),{v:'list',lv:'B',o:oo,st:'未到'})}・密集 ${ln(c(b,'密集')+c(b,'密集風險'),{v:'list',lv:'B',o:oo,st:c(b,'密集')?'密集':'密集風險'})}</span></div>
 <div class="mr mk"><span class="k">查核</span>已查 ${ln(kd,{v:'list',lv:'AB',o:oo,ck:'已查'})} / ${ln(ab.length,{v:'list',lv:'AB',o:oo})}<span class="d">未查核 ${ln(ab.length-kd,{v:'list',lv:'AB',o:oo,ck:'未查'})}・督導 ${ab.reduce((t,s)=>t+dgDays(s,W),0)}</span></div>
 <div class="mr"><span class="k">本週</span>備註 ${ln(nn,{v:'notes',o:oo})}<span class="d">冰箱照 ${ln(np,{v:'photos',o:oo})}</span></div></div>`}).join('')+'</div>'}
function mList(L,isA){const days=wkDays(W);return '<div class="ml">'+L.map(s=>{const t=stOf(s,W),nt=wNt(s.c,W),ds=moDays(s,W),npx=wPh(s.c,W).length;
 return `<div class="mc" data-go='${esc(JSON.stringify({v:'store',c:s.c}))}'><div class="mt"><b>${esc(s.n)}</b>${tag(t)}</div><div class="ms">${so(s.o)}・${esc(s.m)}　12月 ${ds.length} 天${npx?`・📷 ${npx}`:''}・查核 ${ckDays(s,W).length?ckDays(s,W).length+' 次':'<b class="red">未查</b>'}</div>`+
 (isA?`<div class="md">${days.map(d=>`<span class="dot ${s.p[d]?'y':'n'}">${WD[new Date(d+'T00:00').getDay()]}</span>`).join('')}</div>`:`<div class="ms">${ds.map(md).join('、')||'12 月尚無巡補'}（${new Set(ds.map(monOf)).size} 週）</div>`)+
 (nt.length?`<div class="mn">📝 ${esc(nt[nt.length-1].t.replace(/\s+/g,' ').slice(0,60))}${nt.length>1?`（+${nt.length-1}）`:''}</div>`:'')+'</div>'}).join('')+'</div>'}
// ---- 畫面 ----
function vHome(){
 const A=S.filter(s=>s.lv==='A'),B=S.filter(s=>s.lv==='B'),c=(L,t)=>L.filter(s=>stOf(s,W)===t).length;
 const ad=c(A,'已到'),am=c(A,'未到'),bo=c(B,'達成'),bd=c(B,'密集'),br=c(B,'密集風險'),b1=c(B,'1次'),b0=c(B,'未到');
 const nn=A.reduce((t,s)=>t+wNt(s.c,W).length,0),np=A.reduce((t,s)=>t+wPh(s.c,W).length,0);
 const AB=S,ck=AB.filter(s=>ckOf(s,W)==='已查').length;
 let h=`<h2>${W.cur?'本週':''}全聯巡補進度　<span class="wl">${W.label}</span></h2><p class="lead">${W.cur?'進行中，':''}資料截至 ${M.asof}　·　A級看這一週、B級看 12 月累計到 ${md(cut(W))}　·　點任何底線數字或卡片可下鑽，用上方「← 返回上一步」回來</p>`;
 const K=(cls,t,v,s,st)=>`<div class="kpi ${cls}" data-go='${esc(JSON.stringify(st))}'><span class="go">→</span><div class="t">${t}</div><div class="v">${v}</div><div class="s">${s}</div></div>`;
 h+='<div class="kpis">'+
  K('bl','① A級週達成率',pc(ad,A.length),`${ln(ad,{v:'list',lv:'A',st:'已到'})} / ${ln(A.length,{v:'list',lv:'A'})} 家已到`,{v:'list',lv:'A',st:'已到'})+
  K('hl','② 未到 A 級點',am+' 家',W.cur?'週日前要補到':'這週沒有巡補紀錄',{v:'list',lv:'A',st:'未到'})+
  K('','③ B級12月達成',`${bo} / ${B.length}`,`達成率 ${pc(bo,B.length)}（累計到 ${md(cut(W))}）`,{v:'list',lv:'B',st:'達成'})+
  K('','④ B級密集',bd+' 家',`密集風險（待觀察）${ln(br,{v:'list',lv:'B',st:'密集風險'})} 家・月底定案`,{v:'list',lv:'B',st:bd?'密集':'密集風險'})+
  K('','⑤ B級尚缺',(b1+b0)+' 家',`只到1次 ${ln(b1,{v:'list',lv:'B',st:'1次'})}・未到 ${ln(b0,{v:'list',lv:'B',st:'未到'})}`,{v:'list',lv:'B',st:'尚缺'})+
  K('ck','⑥ 查核達成（12月）',`${ck} / ${AB.length}`,`達成率 ${pc(ck,AB.length)}・未查核 ${ln(AB.length-ck,{v:'list',lv:'AB',ck:'未查'})} 家`,{v:'list',lv:'AB',ck:'未查'})+'</div>';
 h+=`<div class="sub2">本週 A 級訪員備註 ${ln(nn,{v:'notes'})} 則　·　冰箱照 ${ln(np,{v:'photos'})} 張</div>`;
 h+='<h3>A 級每日到店家數</h3><div class="days">'+wkDays(W).map(d=>{const n=A.filter(s=>s.p[d]).length,f=d>M.asofd,out=!inW(d,W);
  return `<div class="day ${f||out?'fut':''}"><div class="w">${md(d)}（${wd(d)}）</div><div class="n">${out?'<small>非12月</small>':f?'—':ln(n,{v:'list',lv:'A',d})}</div></div>`}).join('')+'</div>';
 if(MOB){h+='<h3>營業所彙總</h3>'+mOff(A,B,c);return h}
 h+='<h3>營業所彙總</h3><div class="tw og"><table><thead><tr class="grp"><th class="c1"></th><th colspan="6" class="gA gs">A級　本週（'+W.short+'）</th><th colspan="7" class="gB gs">B級　12 月累計到 '+md(cut(W))+'</th><th colspan="5" class="gC gs">查核　12 月累計（每家每月 ≥1 次）</th></tr>'+
  '<tr><th class="c1">營業所</th><th class="n gs a">A級家數</th><th class="n a">已到</th><th class="n a">未到</th><th class="a">A級達成率</th><th class="n a">備註</th><th class="n a">冰箱照</th><th class="n gs b">B級家數</th><th class="n b">達成</th><th class="n b">密集</th><th class="n b">密集風險</th><th class="n b">1次</th><th class="n b">未到</th><th class="b">B級達成率</th><th class="n gs k">應查核</th><th class="n k">已查核</th><th class="n k">未查核</th><th class="k">查核達成率</th><th class="n k">督導跟訪</th></tr></thead><tbody>';
 const row=(o,lab,cls)=>{const a=A.filter(s=>!o||s.o===o),b=B.filter(s=>!o||s.o===o),ad=c(a,'已到'),bo=c(b,'達成'),ab=a.concat(b),kd=ab.filter(s=>ckOf(s,W)==='已查').length,dg=ab.reduce((t,s)=>t+dgDays(s,W),0);
  const np=a.reduce((t,s)=>t+wPh(s.c,W).length,0),nn=a.reduce((t,s)=>t+wNt(s.c,W).length,0),oo=o||'';
  return `<tr class="${cls}"><td class="c1">${o?ln(lab,{v:'list',lv:'A',o}):lab}</td><td class="n gs a">${ln(a.length,{v:'list',lv:'A',o:oo})}</td><td class="n a">${ln(ad,{v:'list',lv:'A',o:oo,st:'已到'})}</td><td class="n a">${ln(a.length-ad,{v:'list',lv:'A',o:oo,st:'未到'})}</td>
  <td class="a"><span class="pbar"><i style="width:${a.length?ad/a.length*100:0}%"></i></span>${pc(ad,a.length)}</td><td class="n a">${ln(nn,{v:'notes',o:oo})}</td><td class="n a">${ln(np,{v:'photos',o:oo})}</td>
  <td class="n gs b">${ln(b.length,{v:'list',lv:'B',o:oo})}</td>`+BST.map(t=>`<td class="n b">${ln(c(b,t),{v:'list',lv:'B',o:oo,st:t})}</td>`).join('')+
  `<td class="b"><span class="pbar pb"><i style="width:${b.length?bo/b.length*100:0}%"></i></span>${pc(bo,b.length)}</td>
  <td class="n gs k">${ln(ab.length,{v:'list',lv:'AB',o:oo})}</td><td class="n k">${ln(kd,{v:'list',lv:'AB',o:oo,ck:'已查'})}</td><td class="n k ${ab.length-kd?'red':''}">${ln(ab.length-kd,{v:'list',lv:'AB',o:oo,ck:'未查'})}</td>
  <td class="k"><span class="pbar pk"><i style="width:${ab.length?kd/ab.length*100:0}%"></i></span>${pc(kd,ab.length)}</td><td class="n k">${dg}</td></tr>`};
 h+=M.offices.map(o=>row(o,o,'')).join('')+row('','合計','tot')+'</tbody></table></div>';
 return h}
function chips(st,key,opts,cnt){return opts.map(([v,lab])=>{const n=cnt(v),on=(st[key]||'')===v;
 return `<button class="pill ${on?'on':''} ${n||on?'':'z'}" data-go='${esc(JSON.stringify({...st,[key]:v}))}'>${lab}<span class="c">${n}</span></button>`}).join('')}
const wDaysIn=()=>wkDays(W).filter(d=>inW(d,W)&&d<=M.asofd);
function vList(st){
 st.lv=st.lv||'A';const L=sel(st),isA=st.lv==='A',isAB=st.lv==='AB';
 let h=`<h2>${label(st)}　<span class="wl">${W.label}</span></h2><p class="lead">${isAB?'查核：每家店每月至少 1 次（連鎖超市A、B 都一樣）；累計到 '+md(cut(W)):isA?'A級每週至少 1 次（看所選週）':'B級 12 月 2 次、要分在不同週；同一週跑 2 次、之後整月沒再去＝密集（月底前標密集風險）；累計到 '+md(cut(W))}；同店同日多人只算 1 次</p>`;
 h+=`<div class="fl"><span class="lb">等級</span>`+[['A','A級'],['B','B級'],['AB','A＋B']].map(([l,t])=>`<button class="pill ${st.lv===l?'on':''}" data-go='${esc(JSON.stringify({v:'list',lv:l,o:st.o||'',ck:st.ck||''}))}'>${t}<span class="c">${sel({...st,lv:l,st:'',d:'',nt:''}).length}</span></button>`).join('')+'</div>';
 h+=`<div class="fl"><span class="lb">營業所</span>`+chips(st,'o',[['','全部'],...M.offices.map(o=>[o,so(o)])],v=>sel({...st,o:v}).length)+'</div>';
 if(!isAB){const SO=isA?AST:[...BST,'尚缺'];
 h+=`<div class="fl"><span class="lb">狀態</span>`+chips(st,'st',[['','全部'],...SO.map(t=>[t,t])],v=>sel({...st,st:v}).length)+'</div>'}
 h+=`<div class="fl"><span class="lb">查核</span>`+chips(st,'ck',[['','全部'],['已查','已查核'],['未查','未查核']],v=>sel({...st,ck:v}).length)+'</div>';
 if(isA){h+=`<div class="fl"><span class="lb">到店日</span>`+chips(st,'d',[['','整週'],...wDaysIn().map(d=>[d,md(d)+'('+wd(d)+')'])],v=>sel({...st,d:v}).length)+'</div>';
  h+=`<div class="fl"><span class="lb">備註</span>`+chips(st,'nt',[['','不限'],['1','有訪員備註']],v=>sel({...st,nt:v}).length)+'</div>'}
 if(st.m)h+=`<div class="fl"><span class="lb">負責人</span><button class="pill on" data-go='${esc(JSON.stringify({...st,m:''}))}'>${esc(st.m)} ✕</button></div>`;
 h+=`<div class="cnt">共 <b>${L.length}</b> 家　·　點列看門市明細，點負責人看他負責的店</div>`;
 if(!L.length)return h+'<div class="empty">目前條件下沒有門市</div>';
 if(MOB)return h+mList(L,isA);
 const days=wkDays(W);
 if(isA){h+='<div class="tw"><table><thead><tr><th class="c1">店名</th><th>營業所</th><th>負責人</th><th>狀態</th>'+days.map(d=>`<th>${md(d)}</th>`).join('')+'<th class="n">12月次數</th><th class="n">12月查核</th><th class="n">冰箱照</th><th>訪員備註（本週）</th><th>巡補人員</th></tr></thead><tbody>';
  h+=L.map(s=>{const wd_=days.filter(d=>s.p[d]),ppl=[...new Set(wd_.flatMap(d=>s.p[d]))].join('、'),nt=wNt(s.c,W);
   return `<tr class="rk" data-go='${esc(JSON.stringify({v:'store',c:s.c}))}'><td class="c1"><b>${esc(s.n)}</b></td><td>${so(s.o)}</td><td>${ln(esc(s.m),{v:'list',lv:'A',m:s.m,o:s.o})}</td><td>${tag(stOf(s,W))}</td>`+
   days.map(d=>`<td><span class="dot ${s.p[d]?'y':'n'}">${s.p[d]?'✓':'·'}</span></td>`).join('')+
   `<td class="n">${ln(moDays(s,W).length,{v:'store',c:s.c})}</td><td class="n ${ckDays(s,W).length?'':'red'}">${ckDays(s,W).length||'未查'}</td><td class="n">${ln(wPh(s.c,W).length,{v:'store',c:s.c})}</td><td class="ntc">${nt.length?'📝 '+esc(nt[nt.length-1].t.replace(/\s+/g,' ').slice(0,28))+(nt.length>1?` <small>(+${nt.length-1})</small>`:''):''}</td><td>${esc(ppl)}</td></tr>`}).join('')}
 else{h+=`<div class="tw"><table><thead><tr><th class="c1">店名</th>${isAB?'<th>等級</th>':''}<th>營業所</th><th>負責人</th><th>狀態</th><th class="n">到店天數</th><th class="n">巡補週數</th><th>12月到店日期</th><th class="n">12月查核</th><th>查核日期</th></tr></thead><tbody>`;
  h+=L.map(s=>{const ds=moDays(s,W),kd=ckDays(s,W);return `<tr class="rk" data-go='${esc(JSON.stringify({v:'store',c:s.c}))}'><td class="c1"><b>${esc(s.n)}</b></td>${isAB?`<td>${s.lv}</td>`:''}<td>${so(s.o)}</td><td>${ln(esc(s.m),{v:'list',lv:st.lv,m:s.m,o:s.o})}</td><td>${tag(stOf(s,W))}</td><td class="n">${ln(ds.length,{v:'store',c:s.c})}</td><td class="n">${new Set(ds.map(monOf)).size}</td><td>${ds.map(md).join('、')||'—'}</td><td class="n ${kd.length?'':'red'}">${kd.length||'未查'}</td><td>${kd.map(md).join('、')||'—'}</td></tr>`}).join('')}
 return h+'</tbody></table></div>'}
function ntBlock(L,withStore){return L.length?'<div class="ntl">'+L.map(x=>`<div class="nt"><div class="nh"><b>${md(x.d)}（${wd(x.d)}）</b>${withStore?' '+ln(esc(SM[x.c].n),{v:'store',c:x.c})+'・'+so(SM[x.c].o):''}・${esc(x.m)}</div><div class="nb">${esc(x.t).replace(/\n/g,'<br>')}</div></div>`).join('')+'</div>':'<div class="empty">沒有訪員備註</div>'}
function vStore(st){const s=SM[st.c];if(!s)return '<div class="empty">找不到這家店</div>';
 const t=stOf(s,W),ds=moDays(s,W);
 let h=`<h2>${esc(s.n)}</h2><p class="lead">${s.lv}級　·　${tag(t)}（${W.label}）　·　${so(s.o)}營業所　·　負責人 ${ln(esc(s.m),{v:'list',lv:s.lv,m:s.m,o:s.o})}</p><div class="sc"><div class="box"><dl>
 <dt>店家代碼</dt><dd>${esc(s.c)}</dd><dt>營業所</dt><dd>${ln(esc(s.o),{v:'list',lv:s.lv,o:s.o})}</dd><dt>負責人</dt><dd>${esc(s.m)}</dd><dt>地址</dt><dd>${esc(s.a)}</dd>
 <dt>12月查核</dt><dd>${ckDays(s,W).length?ckDays(s,W).length+' 次（'+ckDays(s,W).map(md).join('、')+'）':'<b class="red">未查核</b>（每月至少 1 次）'}</dd><dt>12月到店</dt><dd>${ds.length} 天${s.lv==='B'?`（分布在 ${new Set(ds.map(monOf)).size} 週）`:''}</dd></dl></div><div class="box"><b>這週到店（${W.label}）</b><div class="wk" style="margin-top:10px">`+
 wkDays(W).map(d=>`<div class="${s.p[d]?'y':''}">${md(d)}（${wd(d)}）<b>${s.p[d]?'✓':'—'}</b>${s.p[d]?esc(s.p[d].join('、')):''}</div>`).join('')+'</div></div></div>';
 const AN=(NT[s.c]||[]).filter(x=>x.d<=cut(W));
 h+=`<h3>訪員備註（12 月，${AN.length} 則）</h3>`+ntBlock(AN.slice().reverse().map(x=>({...x,c:s.c})),false);
 h+='<h3>12 月到店紀錄</h3><div class="box"><ul class="vl">'+(ds.length?ds.map((d,i)=>{let g='';if(i){const n=(new Date(d)-new Date(ds[i-1]))/864e5;g=`<span class="gap">距上次 ${n} 天</span>`}
  return `<li><b>${md(d)}（${wd(d)}）</b><span>${esc(s.p[d].join('、'))}</span>${g}</li>`}).join(''):'<li>12 月尚無巡補紀錄</li>')+'</ul></div>'+
  (t==='密集風險'?'<p class="lead" style="margin-top:10px">⚠ 12 月的巡補都在同一週；若到月底都沒再去，會判定為「密集」。</p>':t==='密集'?'<p class="lead" style="margin-top:10px">⚠ 12 月的巡補都集中在同一週，之後整月沒再巡補＝密集。</p>':'');
 const P=(PH[s.c]||[]).filter(x=>x.d<=cut(W)).slice().reverse();h+=`<h3>12 月啤酒冰箱照（${P.length}）</h3>`;
 h+=P.length?'<div class="ph">'+P.map(x=>`<div class="pc ${inW(x.d,W)?'':'old'}"><div class="im"><img loading="lazy" src="${esc(x.f)}"></div><div class="cap">${md(x.d)}（${wd(x.d)}）・${esc(x.m)}</div></div>`).join('')+'</div>'
  :`<div class="empty">12 月沒有這家店的冰箱照${ds.length?'（有到店，但該日的巡補回報 Excel 未附冰箱照）':''}</div>`;
 return h}
function vPhotos(st){const all=[];Object.entries(PH).forEach(([c,L])=>L.forEach(x=>{if(inW(x.d,W))all.push({...x,c,s:SM[c]})}));
 const f=(o,d)=>all.filter(x=>x.s&&(!o||x.s.o===o)&&(!d||x.d===d));const L=f(st.o,st.d);
 let h=`<h2>${label(st)}　<span class="wl">${W.label}</span></h2><p class="lead">取自業務王「全聯社」巡補回報 Excel 內嵌的「啤酒」冰箱陳列照片，未逐張下載原圖。</p>`;
 h+=`<div class="fl"><span class="lb">日期</span>`+chips(st,'d',[['','整週'],...wDaysIn().map(d=>[d,md(d)+'('+wd(d)+')'])],v=>f(st.o,v).length)+'</div>';
 h+=`<div class="fl"><span class="lb">營業所</span>`+chips(st,'o',[['','全部'],...M.offices.map(o=>[o,so(o)])],v=>f(v,st.d).length)+'</div>';
 h+=`<div class="cnt">共 <b>${L.length}</b> 張</div>`;
 const G={};L.forEach(x=>{const k=x.c+'|'+x.d;(G[k]=G[k]||[]).push(x)});
 const ks=Object.keys(G).sort((a,b)=>a.split('|')[1].localeCompare(b.split('|')[1])||M.offices.indexOf(G[a][0].s.o)-M.offices.indexOf(G[b][0].s.o));
 return h+(ks.length?'<div class="ph">'+ks.map(k=>{const g=G[k],s=g[0].s,n=(NT[s.c]||[]).filter(x=>x.d===g[0].d);return `<div class="pc"><div class="im">${g.map(x=>`<img loading="lazy" src="${esc(x.f)}">`).join('')}</div><div class="cap">${ln(esc(s.n),{v:'store',c:s.c})}<br>${md(g[0].d)}（${wd(g[0].d)}）・${so(s.o)}・${esc([...new Set(g.map(x=>x.m))].join('、'))}${n.length?`<div class="pn">📝 ${esc(n.map(x=>x.t).join('／'))}</div>`:''}</div></div>`}).join('')+'</div>':'<div class="empty">此條件沒有照片</div>')}
function vNotes(st){const all=[];Object.entries(NT).forEach(([c,L])=>L.forEach(x=>{if(inW(x.d,W)&&SM[c]&&(!st.o||SM[c].o===st.o))all.push({...x,c})}));
 all.sort((a,b)=>b.d.localeCompare(a.d)||M.offices.indexOf(SM[a.c].o)-M.offices.indexOf(SM[b.c].o));
 let h=`<h2>${label(st)}　<span class="wl">${W.label}</span></h2><p class="lead">訪員在巡補回報「備註」欄寫的事項（缺貨、下單、在途…），點店名看門市明細。</p>`;
 const cnt=o=>{let n=0;Object.entries(NT).forEach(([c,L])=>L.forEach(x=>{if(inW(x.d,W)&&SM[c]&&(!o||SM[c].o===o))n++}));return n};
 h+=`<div class="fl"><span class="lb">營業所</span>`+chips(st,'o',[['','全部'],...M.offices.map(o=>[o,so(o)])],cnt)+'</div>';
 return h+`<div class="cnt">共 <b>${all.length}</b> 則</div>`+ntBlock(all,true)}
// ---- 月總覽（v1.3）：每列一家門市，欄＝當月日期，格子＝誰去、做什麼 ----
const ACT={督:'督導跟訪',巡:'全聯社巡補回報',查:'全聯社查核',到:'只有到站打卡＋必填問卷'};
const MOS=[...new Set(S.flatMap(s=>Object.keys(s.v||{}).map(d=>d.slice(0,7))))].sort();
function moDaysOf(mo){const [y,m]=mo.split('-').map(Number),n=new Date(y,m,0).getDate(),a=[];for(let i=1;i<=n;i++)a.push(mo+'-'+String(i).padStart(2,'0'));return a}
function vIn(s,mo,m){return Object.entries(s.v||{}).filter(([d])=>d.startsWith(mo)).map(([d,L])=>[d,m?L.filter(x=>x[0]===m):L]).filter(([d,L])=>L.length)}
function mSel(st,mo){return S.filter(s=>(!st.lv||s.lv===st.lv)&&(!st.o||s.o===st.o)&&(!st.m||s.m===st.m||vIn(s,mo,st.m).length))}
function mCell(L,narrow){return L.map(([m,c])=>`<span class="ac">${c.split('').map(k=>`<i class="k-${k}">${k}</i>`).join('')}${narrow?'':`<small>${esc(m)}</small>`}</span>`).join('')}
function vMonth(st){
 const mo=st.mo&&MOS.includes(st.mo)?st.mo:MOS[MOS.length-1];if(!mo)return '<div class="empty">沒有資料</div>';
 const days=moDaysOf(mo),L=mSel(st,mo),mm=+mo.slice(5),TD=M.asofd;
 const ppl={};S.filter(s=>(!st.lv||s.lv===st.lv)&&(!st.o||s.o===st.o)).forEach(s=>{const set=new Set(vIn(s,mo,'').flatMap(([d,L])=>L.map(x=>x[0])));set.add(s.m);set.forEach(m=>{if(m)ppl[m]=(ppl[m]||0)+1})});
 if(st.m&&!(st.m in ppl))ppl[st.m]=0;
 const pk=Object.keys(ppl).sort((a,b)=>a.localeCompare(b,'zh-Hant')),sj=esc(JSON.stringify(st));
 const selM=`<select class="msel" data-k="m" data-st='${sj}'><option value="">全部訪員（${pk.length} 人）</option>`+pk.map(m=>`<option value="${esc(m)}" ${st.m===m?'selected':''}>${esc(m)}（${ppl[m]} 家）</option>`).join('')+'</select>';
 let h=`<div class="mfl"><h2>月總覽　<span class="wl">${mo.slice(0,4)} 年 ${mm} 月</span></h2><p class="lead">每列一家門市，日期由左到右；格子顯示那天去的訪員與工作（同一天 2 位以上訪員都列出）。資料截至 ${M.asof}　·　點格子看門市明細</p>`;
 h+='<div class="lgd">'+Object.entries(ACT).map(([k,t])=>`<span><i class="k-${k}">${k}</i>${t}</span>`).join('')+'<span class="lgn">一格多字＝同一人同一天做了多項，例如「巡查」「督巡查」</span></div>';
 if(MOS.length>1)h+=`<div class="fl"><span class="lb">月份</span>`+MOS.map(x=>`<button class="pill ${x===mo?'on':''}" data-go='${esc(JSON.stringify({...st,mo:x}))}'>${+x.slice(5)}月</button>`).join('')+'</div>';
 h+=`<div class="fl"><span class="lb">營業所</span>`+chips(st,'o',[['','全部'],...M.offices.map(o=>[o,so(o)])],v=>mSel({...st,o:v},mo).length)+'</div>';
 h+=`<div class="fl"><span class="lb">等級</span>`+chips(st,'lv',[['','全部'],['A','A級點'],['B','B級點']],v=>mSel({...st,lv:v},mo).length)+'</div>';
 h+=`<div class="fl"><span class="lb">訪員</span>${selM}</div>`;
 h+=`<div class="cnt">共 <b>${L.length}</b> 家${st.m?`　·　只顯示 ${esc(st.m)} 的紀錄（他負責或去過的店）`:''}</div></div>`;
 // 捲動後出現的單行吸頂工具列
 h+=`<div class="mbar"><b>月總覽 ${mm}月</b><select data-k="o" data-st='${sj}'>`+[['','全部營業所'],...M.offices.map(o=>[o,so(o)])].map(([v,t])=>`<option value="${esc(v)}" ${(st.o||'')===v?'selected':''}>${t}（${mSel({...st,o:v},mo).length}）</option>`).join('')+'</select>'+
  `<select data-k="lv" data-st='${sj}'>`+[['','全部等級'],['A','A級點'],['B','B級點']].map(([v,t])=>`<option value="${v}" ${(st.lv||'')===v?'selected':''}>${t}（${mSel({...st,lv:v},mo).length}）</option>`).join('')+'</select>'+selM.replace('class="msel"','class="msel ms2"')+
  `<span class="mlg">${Object.keys(ACT).map(k=>`<i class="k-${k}">${k}</i>${k==='督'?'督導':k==='巡'?'巡補':k==='查'?'查核':'到店'}`).join(' ')}</span><span class="mbc">共 ${L.length} 家</span></div>`;
 if(!L.length)return h+'<div class="empty">目前條件下沒有門市</div>';
 const xc=s=>vIn(s,mo,st.m).filter(([d,L])=>L.some(x=>x[1].includes('巡'))).length,kc=s=>vIn(s,mo,'').filter(([d,L])=>L.some(x=>x[1].includes('查'))).length;
 const cls=d=>{const g=new Date(d+'T00:00').getDay();return (g===0||g===6?'we ':'')+(d>TD?'fu ':'')+(d===TD?'tdy':'')};
 const goS=(s,d)=>esc(JSON.stringify({v:'store',c:s.c,w:monOf(d)}));
 const fab=`<div class="fab">${MOB?'':'<button class="fb-today" title="把表格捲到資料截止日">📍 跳至今日</button>'}<button class="fb-top">↑ 回到頂部</button></div>`;
 if(MOB){return h+'<div class="ml">'+L.map(s=>{const V=Object.fromEntries(vIn(s,mo,st.m)),pad=(new Date(days[0]+'T00:00').getDay()+6)%7;
  return `<div class="mc mcal"><div class="mt"><b>${ln(esc(s.n),{v:'store',c:s.c})}</b><span class="tag t-one">${s.lv}級</span></div><div class="ms">${so(s.o)}・${esc(s.m)}　巡補 ${xc(s)} 天・查核 ${kc(s)?kc(s)+' 次':'<b class="red">未查</b>'}</div><div class="cal">`+
  '一二三四五六日'.split('').map(x=>`<b>${x}</b>`).join('')+'<span></span>'.repeat(pad)+days.map(d=>`<span class="${cls(d)} ${V[d]?'has':''}" ${V[d]?`data-go='${goS(s,d)}'`:''}><em>${+d.slice(8)}</em>${V[d]?mCell(V[d],true):''}</span>`).join('')+'</div>'+
  (Object.keys(V).length?'<div class="ms">'+Object.entries(V).map(([d,L])=>`${md(d)} `+L.map(x=>esc(x[0])+x[1]).join('、')).join('　')+'</div>':'')+'</div>'}).join('')+'</div>'+fab}
 h+='<div class="tw mtab"><table><thead><tr><th class="sl sl1">店名</th><th class="sl sl2">營業所</th><th class="sl sl3">等級</th><th class="sl sl4">負責人</th>'+days.map((d,i)=>`<th class="dc ${cls(d)}" data-i="${i}">${+d.slice(8)}<br><small>${d===TD?'截止':wd(d)}</small></th>`).join('')+`<th class="n sr sr2">${mm}月巡補</th><th class="n sr sr1">${mm}月查核</th></tr></thead><tbody>`;
 h+=L.map(s=>{const V=Object.fromEntries(vIn(s,mo,st.m));return `<tr><td class="sl sl1">${ln('<b>'+esc(s.n)+'</b>',{v:'store',c:s.c})}</td><td class="sl sl2">${so(s.o)}</td><td class="sl sl3">${s.lv}</td><td class="sl sl4">${esc(s.m)}</td>`+
  days.map((d,i)=>`<td class="dc ${cls(d)} ${V[d]?'has':''}" data-i="${i}" ${V[d]?`data-go='${goS(s,d)}' title="${md(d)} ${esc(V[d].map(x=>x[0]+' '+x[1]).join('、'))}"`:''}>${V[d]?mCell(V[d]):''}</td>`).join('')+`<td class="n sr sr2">${xc(s)}</td><td class="n sr sr1 ${kc(s)?'':'red'}">${kc(s)||'未查'}</td></tr>`}).join('');
 return h+'</tbody></table></div>'+fab}
// 月總覽畫好之後：吸頂工具列、左右凍結欄陰影、十字準星
function mInit(){
 const top=$('.top');document.documentElement.style.setProperty('--toph',(top?top.offsetHeight:0)+'px');
 const fl=$('.mfl'),bar=$('.mbar');
 const tg=fl&&(fl.querySelector('.msel')||fl).closest('.fl')||fl;if(tg&&bar&&'IntersectionObserver' in window){const io=new IntersectionObserver(es=>es.forEach(e=>bar.classList.toggle('show',e.intersectionRatio<1&&e.boundingClientRect.top<(top?top.offsetHeight:0)+4)),{threshold:[0,1],rootMargin:`-${top?top.offsetHeight:0}px 0px 0px 0px`});io.observe(tg)}
 const tw=$('.mtab');if(!tw)return;
 const sh=()=>{tw.classList.toggle('scl',tw.scrollLeft>2);tw.classList.toggle('scr',tw.scrollLeft+tw.clientWidth<tw.scrollWidth-2)};tw.addEventListener('scroll',sh,{passive:true});sh();
 let hc=null;const tb=tw.querySelector('table');
 tw.addEventListener('mouseover',e=>{const c=e.target.closest('td.dc,th.dc');const i=c?c.dataset.i:null;if(i===hc)return;
  if(hc!=null)tb.querySelectorAll(`[data-i="${hc}"]`).forEach(x=>x.classList.remove('hc'));hc=i;if(i!=null)tb.querySelectorAll(`[data-i="${i}"]`).forEach(x=>x.classList.add('hc'))});
 tw.addEventListener('mouseleave',()=>{if(hc!=null)tb.querySelectorAll(`[data-i="${hc}"]`).forEach(x=>x.classList.remove('hc'));hc=null});
}
function mToday(){const tw=$('.mtab'),c=tw&&tw.querySelector('th.tdy');if(!c){window.scrollTo({top:0});return}
 const lw=[...tw.querySelectorAll('thead th.sl')].reduce((t,x)=>t+x.offsetWidth,0),rw=[...tw.querySelectorAll('thead th.sr')].reduce((t,x)=>t+x.offsetWidth,0);
 tw.scrollTo({left:c.offsetLeft-lw-(tw.clientWidth-lw-rw-c.offsetWidth)/2,behavior:'smooth'});
 const r=tw.getBoundingClientRect(),th=parseInt(getComputedStyle(document.documentElement).getPropertyValue('--toph'))||0;if(r.top<th||r.top>innerHeight*.6)window.scrollTo({top:scrollY+r.top-th-60,behavior:'smooth'})}
function vRules(){return '<h2>規則與假設</h2><div class="note"><ul>'+M.rules.map(r=>`<li>${r}</li>`).join('')+'</ul></div>'+
 ((M.versions||[]).length?'<h3 id="vlog">版本紀錄</h3><div class="tw vlog"><table><thead><tr><th class="c1">序號</th><th>日期</th><th>改了什麼</th></tr></thead><tbody>'+M.versions.map(v=>`<tr><td class="c1"><b>${esc(v.s)}</b></td><td>${esc(v.d)}</td><td class="vn">${esc(v.n)}</td></tr>`).join('')+'</tbody></table></div>':'')}
function render(){const st=dec(location.hash);CUR=st;W=WM[st.w];track(location.hash||enc(st));
 const V={home:vHome,month:vMonth,list:vList,store:vStore,photos:vPhotos,notes:vNotes,rules:vRules}[st.v]||vHome;$('main').innerHTML=V(st);
 document.querySelectorAll('.nav button').forEach(b=>b.classList.toggle('on',b.dataset.v===st.v&&(st.v==='month'||((b.dataset.st||'')===(st.st||'')&&(!b.dataset.lv||b.dataset.lv===(st.lv||'A'))))));
 document.querySelectorAll('.wsel button').forEach(b=>b.classList.toggle('on',b.dataset.w===st.w));
 const wb=$('.wsel');if(wb)wb.parentElement.style.display=st.v==='month'?'none':'';
 $('.back').disabled=STK.length<2;
 $('.crumb').innerHTML=STK.map((h,i)=>i===STK.length-1?`<b>${esc(label(dec(h)))}</b>`:`<a data-i="${i}">${esc(label(dec(h)))}</a>`).join('<i>›</i>');
 window.scrollTo(0,0);if(st.v==='month')mInit()}
document.addEventListener('click',e=>{
 const im=e.target.closest('.pc img');if(im){openZoom(im);return}
 if(e.target.closest('.fb-top')){window.scrollTo({top:0,behavior:'smooth'});const tw=$('.mtab');if(tw)tw.scrollTo({top:0});return}
 if(e.target.closest('.fb-today')){mToday();return}
 const a=e.target.closest('.crumb a');if(a){const i=+a.dataset.i;history.go(i-(STK.length-1));return}
 const ws=e.target.closest('.wsel button');if(ws){go({...CUR,w:ws.dataset.w,d:''});return}
 const nv=e.target.closest('.nav button');if(nv){go({v:nv.dataset.v,lv:nv.dataset.lv||'',st:nv.dataset.st||''});return}
 const g=e.target.closest('[data-go]');if(g){e.stopPropagation();go(JSON.parse(g.dataset.go))}});
document.addEventListener('change',e=>{const s=e.target.closest('select[data-st]');if(s)go({...JSON.parse(s.dataset.st),[s.dataset.k||'m']:s.value})});
$('.back').onclick=()=>{if(STK.length>1)history.back()};
$('.brand').onclick=()=>go({v:'home'});
if($('.vp'))$('.vp').onclick=()=>go({v:'rules'});
document.addEventListener('keydown',e=>{const z=$('#zoom');if(z&&e.key==='ArrowRight')zStep(1);else if(z&&e.key==='ArrowLeft')zStep(-1);else if(e.key==='Escape'){if(z)z.remove();else if(STK.length>1)history.back()}});
window.addEventListener('hashchange',render);
if(!location.hash){STK=[];history.replaceState(null,'',enc(CUR))}render();
"""

NORDIC_CSS += """
#zoom{flex-direction:column}#zoom button{position:absolute;border:0;background:rgba(255,255,255,.15);color:#fff;width:48px;height:48px;border-radius:50%;font-size:1.6rem;cursor:pointer}
#zoom .zx{top:14px;right:14px;font-size:1.1rem}#zoom .zp{left:12px;top:50%}#zoom .zn{right:12px;top:50%}
#zoom .zc{position:absolute;bottom:14px;left:0;right:0;text-align:center;color:#ddd;font-size:.85rem;padding:0 60px}
.vsw{border:2px solid var(--ink);background:var(--yel);color:var(--ink);border-radius:64px;padding:6px 14px;font-weight:800;font-size:.85rem;text-decoration:none;white-space:nowrap}
.mtip{display:none;background:var(--yel);padding:10px 16px;font-weight:700;align-items:center;gap:10px}.mtip a{color:var(--ink)}
@media (max-width:767px){body:not(.mob) .mtip{display:flex}}
/* ===== 手機版 ===== */
body.mob{font-size:16px;padding-bottom:72px}
body.mob main{padding:14px 14px 30px}
body.mob h2{font-size:1.4rem}body.mob h2 .wl{display:block;font-size:.9rem;margin-top:2px}
body.mob h3{font-size:1.1rem;margin:22px 0 10px}
body.mob .lead{font-size:.85rem}
body.mob .bar1{padding:10px 14px;gap:8px}body.mob .bar1 .meta{width:100%;order:9;font-size:.75rem}
body.mob .bar2{padding:6px 14px 8px;flex-wrap:nowrap}
body.mob .nav{position:fixed;left:0;right:0;bottom:0;z-index:60;background:#fff;border-top:1px solid var(--line);display:grid;grid-template-columns:repeat(6,1fr);gap:0;padding-bottom:env(safe-area-inset-bottom,0)}
body.mob .nav button{border:0;border-radius:0;min-height:58px;font-size:.78rem;padding:6px 2px;line-height:1.2;background:#fff}
body.mob .nav button.on{background:#fff;color:var(--blue);box-shadow:inset 0 3px 0 var(--blue)}
body.mob .nav button i{display:block;font-style:normal;font-size:1.25rem}
body.mob .wsel,body.mob .fl{flex-wrap:nowrap;overflow-x:auto;-webkit-overflow-scrolling:touch;scrollbar-width:none;padding-bottom:2px}
body.mob .wsel::-webkit-scrollbar,body.mob .fl::-webkit-scrollbar{display:none}
body.mob .wsel button,body.mob .pill{min-height:44px;white-space:nowrap;flex:none}
body.mob .fl .lb,body.mob .wsel .lb{flex:none;min-width:auto;white-space:nowrap}
body.mob .back{min-height:44px;flex:none}
body.mob .crumb{flex-wrap:nowrap;overflow-x:auto;white-space:nowrap;scrollbar-width:none}
body.mob .kpis{grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}body.mob .kpi{padding:14px}body.mob .kpi .v{font-size:1.7rem}
body.mob .kpi:first-child{grid-column:1/-1}
body.mob .days{grid-template-columns:repeat(7,minmax(0,1fr))!important;gap:4px}
body.mob .day{padding:8px 2px;text-align:center;border-radius:10px}body.mob .day .w{font-size:.62rem}body.mob .day .n{font-size:1.05rem}
body.mob .sc{grid-template-columns:1fr}body.mob .wk{grid-template-columns:repeat(7,minmax(0,1fr));gap:4px}body.mob .wk div{padding:6px 2px;font-size:.62rem}
body.mob .ph{grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}body.mob .pc img{height:170px}
body.mob .ln{min-height:32px;display:inline-flex;align-items:center}
.mo,.ml{display:grid;gap:10px}
.moc,.mc{background:var(--gray);border-radius:14px;padding:12px 14px}.moc.tot{background:#e8eef6}
.moc .mh{display:flex;justify-content:space-between;align-items:center;font-size:1.02rem}.moc .mp{font-weight:800;color:var(--blue)}
.pbar.w{width:100%;margin:8px 0}
.mr{display:flex;flex-wrap:wrap;gap:4px 8px;align-items:center;font-size:.9rem;padding:2px 0}.mr .k{background:#fff;border-radius:6px;padding:0 6px;font-size:.75rem;font-weight:800}.mr .d{margin-left:auto;color:var(--mu)}
.mc{cursor:pointer}.mc:active{background:#e6e6e6}.mc .mt{display:flex;justify-content:space-between;gap:8px;align-items:center;font-size:1.02rem}
.mc .ms{color:var(--mu);font-size:.85rem;margin-top:2px}.mc .md{display:flex;gap:4px;margin-top:8px}.mc .md .dot{width:30px;height:30px;line-height:30px}
.mc .mn{margin-top:8px;background:#fffbe0;border-radius:8px;padding:6px 8px;font-size:.85rem}
.wsel{display:flex;gap:6px;flex-wrap:wrap;align-items:center}.wsel .lb{font-size:.8rem;font-weight:800;color:var(--mu)}
.wsel button{border:2px solid var(--blue);background:#fff;color:var(--blue);border-radius:64px;padding:6px 14px;font-weight:800;font-size:.85rem}
.wsel button.on{background:var(--blue);color:#fff}.wsel button .now{background:var(--yel);color:var(--ink);border-radius:99px;font-size:.7rem;padding:1px 6px;margin-left:6px}
.wl{font-size:1rem;font-weight:700;color:var(--blue);vertical-align:middle}
.sub2{margin:14px 2px 0;color:var(--mu);font-size:.9rem}
.ntc{max-width:260px;overflow:hidden;text-overflow:ellipsis;color:var(--mu)}
.ntl{display:grid;gap:10px}.nt{background:#fffbe0;border-left:5px solid var(--yel);border-radius:12px;padding:10px 14px}
.nt .nh{font-size:.82rem;color:var(--mu);margin-bottom:4px}.nt .nb{font-size:.95rem}
.pc.old{opacity:.6}.pc .pn{margin-top:6px;background:#fffbe0;border-radius:8px;padding:6px 8px;font-size:.8rem}
.day small{font-size:.75rem;color:#aaa;font-weight:400}
.days{grid-template-columns:repeat(7,minmax(0,1fr))!important}
/* ===== 月總覽 v1.3 ===== */
.k-督,.k-巡,.k-查,.k-到{display:inline-block;font-style:normal;font-weight:800;font-size:.78rem;line-height:1.5;min-width:1.5em;text-align:center;border-radius:5px;margin:0 1px}
.k-督{background:#d7263d;color:#fff}.k-巡{background:var(--blue);color:#fff}.k-查{background:var(--yel);color:var(--ink)}.k-到{background:#ddd;color:#333}
.lgd{display:flex;flex-wrap:wrap;gap:6px 16px;align-items:center;margin:4px 0 12px;font-size:.85rem}.lgd span{display:inline-flex;gap:6px;align-items:center}.lgd .lgn{color:var(--mu)}
.msel{border:2px solid var(--ink);border-radius:64px;padding:6px 12px;font-weight:700;font-size:.9rem;background:#fff;max-width:100%}
.mtab td.dc,.mtab th.dc{padding:3px 2px;text-align:center;min-width:52px;vertical-align:top}
.mtab th.dc small{font-weight:400}.mtab .we{background:#f4f4f4}.mtab th.we{background:#f4f4f4}.mtab .fu{opacity:.45}
.mtab td.has{cursor:pointer}.mtab td.has:hover{background:#fffbe0}
.ac{display:block;white-space:nowrap;line-height:1.25;margin:1px 0}.ac small{display:block;font-size:.66rem;color:var(--mu)}
.cal{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:3px;margin-top:8px}
.cal b{font-size:.7rem;text-align:center;color:var(--mu)}
.cal span{background:#fff;border-radius:6px;min-height:42px;padding:2px;text-align:center;font-size:.7rem}
.cal span.we{background:#f0f0f0}.cal span.fu{opacity:.45}.cal span.has{box-shadow:inset 0 0 0 2px var(--blue);cursor:pointer}
.cal em{display:block;font-style:normal;color:var(--mu);font-size:.65rem}.cal .ac{display:inline}.cal .k-督,.cal .k-巡,.cal .k-查,.cal .k-到{font-size:.62rem;min-width:1.2em;margin:0}
body.mob .msel{min-height:44px}
/* ===== 月總覽表格優化 #017 ===== */
.mtab{max-height:calc(100vh - var(--toph,140px) - 124px);overflow:auto;position:relative}
.mtab table{border-collapse:separate;border-spacing:0;width:max-content;min-width:100%}
.mtab th,.mtab td{border-bottom:1px solid var(--line)}
.mtab thead th{position:sticky;top:0;z-index:3;background:#fff;box-shadow:0 2px 4px rgba(0,0,0,.08)}
.mtab .sl,.mtab .sr{position:sticky;z-index:2;background:#fff}
.mtab thead th.sl,.mtab thead th.sr{z-index:6}
.mtab .sl1{left:0;min-width:150px;max-width:150px;overflow:hidden;text-overflow:ellipsis}.mtab .sl2{left:150px;min-width:60px}.mtab .sl3{left:210px;min-width:40px;text-align:center}.mtab .sl4{left:250px;min-width:72px;border-right:2px solid var(--line)}
.mtab .sr1{right:0;min-width:66px}.mtab .sr2{right:66px;min-width:66px;border-left:2px solid var(--line)}
.mtab.scl .sl4{box-shadow:8px 0 8px -6px rgba(0,0,0,.35)}.mtab.scl thead th.sl4{box-shadow:8px 2px 8px -6px rgba(0,0,0,.35)}
.mtab.scr .sr2{box-shadow:-8px 0 8px -6px rgba(0,0,0,.35)}.mtab.scr thead th.sr2{box-shadow:-8px 2px 8px -6px rgba(0,0,0,.35)}
.mtab tbody tr:nth-child(even) td{background:#fafafa}
.mtab td.we,.mtab th.we{background:#f0f0f0!important}.mtab tbody tr:nth-child(even) td.we{background:#eaeaea!important}
.mtab th.tdy{background:var(--blue)!important;color:#fff}.mtab th.tdy small{color:#fff}.mtab .tdy{border-left:2px solid var(--blue);border-right:2px solid var(--blue)}
.mtab tbody tr:hover td{background:#e9f1fb!important}.mtab .hc{background:#e9f1fb!important}.mtab thead th.hc{background:#cfe0f5!important}.mtab tbody td.dc:hover{background:#cfe0f5!important}
.mbar{display:none;position:fixed;left:0;right:0;top:var(--toph,0);z-index:35;background:#fff;border-bottom:1px solid var(--line);box-shadow:0 3px 8px rgba(0,0,0,.08);padding:8px 32px;gap:10px;align-items:center;white-space:nowrap;overflow-x:auto}
.mbar.show{display:flex}.mbar select{border:2px solid var(--ink);border-radius:64px;padding:4px 10px;font-weight:700;font-size:.85rem;background:#fff;min-height:36px}
.mbar .mlg{font-size:.8rem;color:var(--mu);display:inline-flex;gap:4px;align-items:center}.mbar .mbc{margin-left:auto;font-weight:800}
.fab{position:fixed;right:22px;bottom:16px;z-index:50;display:flex;gap:8px}
.fab button{min-height:44px;border:2px solid var(--ink);background:var(--yel);color:var(--ink);border-radius:64px;padding:8px 16px;font-weight:800;font-size:.88rem;box-shadow:0 4px 10px rgba(0,0,0,.15);cursor:pointer}
.fab .fb-top{background:#fff}
body.mob .fab{bottom:84px;right:14px}body.mob .mbar{padding:6px 10px}body.mob .mbar select{min-height:44px}body.mob .mbar .mlg,body.mob .mbar b{display:none}
.cal span.tdy{outline:3px solid var(--blue);outline-offset:-1px}
@media (min-width:1301px){body:not(.mob) .kpis{grid-template-columns:repeat(6,minmax(0,1fr))}}.kpi.ck{background:#e3f4ea}.kpi.ck .v{color:#0a7a3e}
.red,.red .ln{color:#d7263d!important;font-weight:800}
.og th.gs,.og td.gs{border-left:4px solid var(--ink)}
.og tr.grp th{font-size:.82rem;color:#fff;text-align:center;padding:8px 6px;border-bottom:0}
.og th.gA{background:var(--blue)}.og th.gB{background:#f29400}.og th.gC{background:#0a7a3e}
.og th.a{background:#e8f0fa;color:var(--blue)}.og th.b{background:#fff3e0;color:#a85d00}.og th.k{background:#e3f4ea;color:#0a7a3e}
.og td.a{background:#f7faff}.og td.b{background:#fffaf2}.og td.k{background:#f5fbf7}.og tr.tot td.a,.og tr.tot td.b,.og tr.tot td.k{background:var(--gray)}
.pbar.pb i{background:#f29400}.pbar.pk i{background:#0a7a3e}
.mr.ma,.mr.mb,.mr.mk{border-left:5px solid;padding-left:8px;margin:4px 0;border-radius:4px;background:#fff}.mr.ma{border-color:var(--blue)}.mr.mb{border-color:#f29400}.mr.mk{border-color:#0a7a3e}
.mr.ma .k{background:var(--blue);color:#fff}.mr.mb .k{background:#f29400;color:#fff}.mr.mk .k{background:#0a7a3e;color:#fff}
.vlog td.vn{white-space:normal;min-width:260px}.vp{cursor:pointer}
"""


def extract_notes(p, d0, d1):
    """巡補回報 Excel 的「備註」欄（訪員寫的產品備註），回傳 [{code, day, man, text}]"""
    R = rows_of(p)
    h0 = [str(x or '').strip() for x in R[0]]; h1 = [str(x or '').strip() for x in R[1]]
    ncol = next((i for i, x in enumerate(h1) if x == '備註'), None)
    if ncol is None:
        ncol = next((i for i, x in enumerate(h0) if x == '備註'), None)
    if ncol is None:
        return []
    h0 = [('打卡時間' if (x == '回報時間' and '打卡時間' not in h0) else x) for x in h0]  # 有的匯出欄名是「回報時間」
    ci = {k: h0.index(k) for k in ('店家代碼', '業務員', '打卡時間')}
    out = []
    for r in R[2:]:
        t = str(r[ncol] or '').strip() if ncol < len(r) else ''
        day = d(r[ci['打卡時間']])
        if t and day and d0 <= day <= d1:
            out.append(dict(code=r[ci['店家代碼']], day=day, man=pname(r[ci['業務員']]), text=t))
    return out


def render_nordic(A, B, photos, notes, offices, outdir, m1, asof_ts, rng, cov):
    iso = lambda x: x.isoformat()
    asof = d(asof_ts)
    m_end = (m1.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
    stores = []
    for s in A + B:
        stores.append(dict(c=s['code'], n=s['name'], lv=s['lv'], o=s['ofc'], m=s['man'], a=s['addr'],
                           p={iso(x): sorted(s['mop'][x]) for x in s['mo']},
                           v={iso(x): [[m, ''.join(k for k in ACT_ORDER if k in cs_)] for m, cs_ in sorted(pp.items())]
                              for x, pp in sorted(s.get('act', {}).items())}))
    ph = collections.defaultdict(list)
    for x in sorted(photos, key=lambda x: (x['day'], x['file'])):
        ph[x['code']].append(dict(d=iso(x['day']), f=x['file'], m=x['man']))
    nt = collections.defaultdict(list)
    for x in sorted(notes, key=lambda x: x['day']):
        nt[x['code']].append(dict(d=iso(x['day']), m=x['man'], t=x['text']))
    # 週別：週一～週日，只取本月內的日期
    weeks = []
    k = m1 - dt.timedelta(days=m1.weekday())
    while k <= asof:
        s0, e0 = max(k, m1), min(k + dt.timedelta(days=6), m_end)
        cur = s0 <= asof <= k + dt.timedelta(days=6)
        weeks.append(dict(k=iso(k), s=iso(s0), e=iso(e0), cur=cur,
                          label=f"{s0:%m/%d}（{'一二三四五六日'[s0.weekday()]}）～{e0:%m/%d}（{'一二三四五六日'[e0.weekday()]}）",
                          short=f"{s0:%m/%d}～{e0:%m/%d}"))
        k += dt.timedelta(days=7)
    rules = [
        f"資料來源：業務王「工作管理」匯出（{esc(rng[0][:10])}～{esc(asof_ts[:16])}）、「客戶資料」匯出、「全聯社」巡補回報 Excel（A級，含照片與備註）。",
        "週別：週一～週日為一週，上方「週別」可切換；12/1 是週二，第一週為 12/01～12/06。",
        "門市範圍：店家型態＝全聯社、營業中、客戶等級 S；店家等級「連鎖超市A」＝A級、「連鎖超市B」＝B級（大全聯不列入）。營業所、負責人取客戶資料的「營業所/課」「執行人員」。",
        f"到店認定：工作管理「工作流程」含「{FLOW_KEY}」且任務狀態＝完成，日期以打卡時間為準；同一店同一天多人打卡只算 1 次。",
        "A級：每週（週一～週日）至少 1 次，看所選週。",
        "B級：每月 2 次且不可密集，累計到所選週的週日（或資料截止日）。間隔天數本身不算密集（隔 1 天也可以）；<b>當月所有巡補都在同一週，之後整月沒再巡補＝密集</b>；月份未結束時只標「密集風險（待觀察）」，月底後定案。達成＝≥2 次且分布在 ≥2 週。「尚缺」＝只到 1 次＋未到。",
        "訪員備註：巡補回報 Excel 的「備註」欄（訪員寫的缺貨、下單、在途等事項），依門市／日期顯示；同店同日相同內容只留一則。",
        f"照片：只用巡補回報 Excel 內嵌的「啤酒」冰箱陳列欄照片，未逐張下載原圖；同店同日相同照片只留一張。已有照片的日期／營業所：{esc(cov)}。",
        "月總覽：工作管理中店家型態＝全聯社、任務狀態＝完成的所有任務，依打卡日期顯示；工作流程含「督導」（【全聯/美廉】督導跟訪）＝督、含「巡補回報」＝巡、含「查核」＝查（巡補任務裡附帶的查核也顯示，例「巡查」），三者都沒有（只有到站打卡＋必填訪店紀錄等）＝到；同一人同一天多筆合併（如「巡查」「督巡查」），同一天 2 位以上訪員都列出。月總覽只是顯示，不影響 A/B 達成計算（同店同日仍算 1 次）。",
        "<b>查核</b>：每家店每月至少 1 次查核，連鎖超市A、B 都一樣；F 級沒有規定（F 級門市不在本報表範圍，不計入應查核）。判定＝工作管理「工作流程」含「查核」（「全聯社」查核）且任務狀態＝完成，<b>巡補任務裡附帶的查核項目也算</b>；同店同日多人只算 1 次；累計到所選週的週日（或資料截止日）。",
        "操作：底線數字、卡片、表格列都能點；上方麵包屑可跳回任一步，「← 返回上一步」、Esc 或瀏覽器上一頁都能回到上一步。",
    ]
    meta = dict(asof=asof_ts[:16], asofd=iso(asof), mend=iso(m_end), offices=offices, rules=rules, weeks=weeks,
                versions=[dict(s='#%03d' % v['seq'], d=v['date'], n=v['note']) for v in reversed(VERLIST)])
    data = json.dumps(dict(stores=stores, photos=ph, notes=nt, meta=meta), ensure_ascii=False).replace('</', '<\\/')
    gen = dt.datetime.now().strftime('%Y/%m/%d %H:%M')
    with open(os.path.join(outdir, 'data.js'), 'w', encoding='utf-8') as f:
        f.write('window.PXDATA=' + data + ';\n')
    with open(os.path.join(outdir, 'app.js'), 'w', encoding='utf-8') as f:
        f.write(NORDIC_JS)
    with open(os.path.join(outdir, 'app.css'), 'w', encoding='utf-8') as f:
        f.write(NORDIC_CSS)
    stamp = dt.datetime.now().strftime('%Y%m%d%H%M')   # 讓瀏覽器抓新版
    wbtn = ''.join(f'<button data-w="{w["k"]}">{w["short"]}{"<span class=now>本週</span>" if w["cur"] else ""}</button>' for w in weeks)

    def shell(mob):
        if mob:
            nav = [('home', '🏠', '週總覽', '', ''), ('month', '📅', '月總覽', '', ''), ('list', '🔴', '未到A級', 'A', '未到'), ('list', '🅱️', 'B級', 'B', ''), ('notes', '📝', '備註', '', ''), ('photos', '📷', '照片', '', '')]
            navh = ''.join(f'<button data-v="{v}" data-lv="{lv}" data-st="{st}"><i>{ic}</i>{t}</button>' for v, ic, t, lv, st in nav)
            sw = '<a class="vsw" href="index.html" onclick="this.href=\'index.html\'+location.hash">💻 電腦版</a>'
            rules = '<button class="pill" data-go=\'{"v":"rules"}\'>規則</button>'
        else:
            nav = [('home', '週總覽', '', ''), ('month', '月總覽', '', ''), ('list', '未到A級點', 'A', '未到'), ('notes', '訪員備註', '', ''), ('photos', '冰箱照', '', ''), ('rules', '規則與假設', '', '')]
            navh = ''.join(f'<button data-v="{v}" data-lv="{lv}" data-st="{st}">{t}</button>' for v, t, lv, st in nav)
            sw = '<a class="vsw" href="m.html" onclick="this.href=\'m.html\'+location.hash">📱 手機版</a>'
            rules = ''
        tip = '' if mob else '<div class="mtip">📱 用手機看嗎？<a href="m.html" onclick="this.href=\'m.html\'+location.hash">切換手機版</a></div>'
        return (f'<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">'
                f'<meta name="robots" content="noindex, nofollow"><meta name="theme-color" content="#0058a3">'
                f'<title>全聯巡補週進度{"（手機版）" if mob else ""} {VER}</title><link rel="stylesheet" href="app.css?v={stamp}"></head><body{" class=mob" if mob else ""}>'
                f'{tip}<div class="top"><div class="bar1"><span class="brand">全聯巡補週進度</span><span class="vp">{VER}</span>'
                f'<span class="meta">{VER}｜{esc(VERLIST[-1]["date"]) if VERLIST else gen}　·　資料截至 {esc(asof_ts[:16])}</span><span class="sp"></span>{rules}{sw}<div class="nav">{navh}</div></div>'
                f'<div class="bar2"><div class="wsel"><span class="lb">週別</span>{wbtn}</div></div>'
                '<div class="bar2"><button class="back">← 返回</button><div class="crumb"></div></div></div>'
                f'<main></main><script src="data.js?v={stamp}"></script><script src="app.js?v={stamp}"></script></body></html>')
    for name, mob in (('index.html', False), ('m.html', True)):
        with open(os.path.join(outdir, name), 'w', encoding='utf-8') as f:
            f.write(shell(mob))
    # 本機交付檔（單一 HTML，內嵌 CSS／資料／程式；照片仍引用同資料夾的 照片/）：日期＋檔名＋序號
    if VERLIST:
        seq = '%03d' % VERLIST[-1]['seq']; ymd = dt.date.today().strftime('%Y%m%d')
        js = 'window.PXDATA=' + data + ';\n' + NORDIC_JS.replace('</', '<\\/')
        for nm, mob in ((f'{ymd}_全聯巡補週進度_{seq}.html', False), (f'{ymd}_全聯巡補週進度_手機版_{seq}.html', True)):
            h = shell(mob).replace(f'<link rel="stylesheet" href="app.css?v={stamp}">', f'<style>{NORDIC_CSS}</style>')
            h = h.replace(f'<script src="data.js?v={stamp}"></script><script src="app.js?v={stamp}"></script>', f'<script>{js}</script>')
            h = h.replace('href="m.html"', f'href="{ymd}_全聯巡補週進度_手機版_{seq}.html"').replace("'m.html'", f"'{ymd}_全聯巡補週進度_手機版_{seq}.html'")
            h = h.replace('href="index.html"', f'href="{ymd}_全聯巡補週進度_{seq}.html"').replace("'index.html'", f"'{ymd}_全聯巡補週進度_{seq}.html'")
            with open(os.path.join(outdir, nm), 'w', encoding='utf-8') as f:
                f.write(h)
    fn = os.path.join(outdir, 'index.html')
    return fn, weeks


def main():
    global VER
    opts = {a[2:].split('=', 1)[0]: a.split('=', 1)[1] for a in sys.argv[1:] if a.startswith('--') and '=' in a}
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    style = opts.get('style', 'nordic')    # nordic（預設）＝北歐量販風＋點選連動（v0.2 起）；classic＝比照打卡異常檢核（v0.1）
    # 版本序號（北部營業處編排喜好）：讀 版本紀錄.json，給 --note 就新增一版（最大序號 +1），沒給就沿用最新一版重產
    vpath = os.path.join(os.path.dirname(os.path.abspath(__file__)), '版本紀錄.json')
    VERS = json.load(open(vpath, encoding='utf-8')) if os.path.exists(vpath) else []
    if opts.get('note'):
        VERS.append(dict(seq=max([v['seq'] for v in VERS] or [0]) + 1, date=dt.datetime.now().strftime('%Y/%m/%d %H:%M'), note=opts['note']))
        with open(vpath, 'w', encoding='utf-8') as f:
            f.write('[\n' + ',\n'.join('  ' + json.dumps(v, ensure_ascii=False) for v in VERS) + '\n]\n')
    global VERLIST
    VERLIST = VERS
    VER = '#%03d' % VERS[-1]['seq'] if VERS else opts.get('ver', VER)
    wm, cu, mon, outdir = args[0:4]
    xls = args[4:]
    mon = dt.date.fromisoformat(mon); fri = mon + dt.timedelta(days=4); sun = mon + dt.timedelta(days=6)
    m1 = mon.replace(day=1)
    os.makedirs(outdir, exist_ok=True)
    stores = load_stores(cu)
    vis, rng = load_visits(wm)
    asof = d(rng[1]); asof_ts = rng[1]
    acts, flows = load_acts(wm)
    for s in stores.values():
        s['act'] = {x: v for x, v in acts.get(s['code'], {}).items() if m1 <= x <= asof}
    ab = {c for c, s in stores.items()}
    ck_all = {c for c, s in stores.items() if any('查' in cs_ for x, pp in s['act'].items() for cs_ in pp.values())}
    ck_only = {c for c, x in CK_ONLY if c in ab and m1 <= x <= asof}
    print(json.dumps(dict(ck_need=len(ab), ck_all=len(ck_all), ck_only=len(ck_only)), ensure_ascii=False))
    if opts.get('flows'):
        for (k, c), n in sorted(flows.items(), key=lambda x: -x[1]):
            print('FLOW', c, n, k)
    wdays = [mon + dt.timedelta(days=i) for i in range(5)]

    A = [s for s in stores.values() if s['lv'] == 'A']
    B = [s for s in stores.values() if s['lv'] == 'B']
    for s in A:
        dd = vis.get(s['code'], {})
        s['wk'] = sorted(x for x in dd if mon <= x <= sun)
        s['wkp'] = {x: sorted(dd[x]) for x in s['wk']}
        s['mo'] = sorted(x for x in dd if m1 <= x <= asof)
        s['mop'] = {x: sorted(dd[x]) for x in s['mo']}
    for s in B:
        dd = vis.get(s['code'], {})
        s['mo'] = sorted(x for x in dd if m1 <= x <= asof)
        s['eff'] = eff_count(s['mo'])
        s['mop'] = {x: sorted(dd[x]) for x in s['mo']}
        s['st'] = b_status(s['mo'], asof)
    key = lambda s: (oidx(s['ofc']), s['ofc'], s['man'], s['name'])
    A.sort(key=key); B.sort(key=key)

    # 照片
    seen = set(); photos = []; notes = []
    p0, p1 = (m1, asof) if style == 'nordic' else (mon, fri)
    for p in xls:
        try:
            photos += extract_photos(p, outdir, p0, p1, seen)
            notes += extract_notes(p, p0, p1)
        except Exception as e:
            print('照片／備註讀取失敗', p, e)
    acodes0 = {s['code'] for s in A}
    nseen = set(); nn = []
    for x in notes:
        k = (x['code'], x['day'], x['text'])
        if x['code'] in acodes0 and k not in nseen:
            nseen.add(k); nn.append(x)
    notes = nn
    acodes = {s['code'] for s in A}
    photos = [x for x in photos if x['code'] in acodes]
    ph_by = collections.defaultdict(list)
    for x in photos:
        ph_by[(x['code'], x['day'])].append(x)
    srcs = collections.defaultdict(set)  # 有照片檔的 (日期, 營業所)
    for x in photos:
        srcs[x['day']].add(x['ofc'])

    # 統計
    a_done = sum(1 for s in A if s['wk']); a_miss = len(A) - a_done
    b_ok = sum(1 for s in B if s['st'] == '達成'); b_de = sum(1 for s in B if s['st'] == '密集'); b_risk = sum(1 for s in B if s['st'] == '密集風險')
    b_one = sum(1 for s in B if s['st'] == '1次'); b_zero = sum(1 for s in B if s['st'] == '未到')
    multi = sum(1 for s in A for x in s['wk'] if len(s['wkp'][x]) > 1)
    offices = sorted({s['ofc'] for s in stores.values()}, key=lambda o: (oidx(o), o))
    pct = lambda a, b: f"{a / b * 100:.1f}%" if b else '—'

    cov = '；'.join(f'{x:%m/%d}：' + '、'.join(o.replace('營業所', '') for o in sorted(srcs[x], key=oidx)) for x in sorted(srcs)) or '無'
    if style == 'nordic':
        fn, weeks = render_nordic(A, B, photos, notes, offices, outdir, m1, asof_ts, rng, cov)
        print(json.dumps(dict(file=fn, weeks=[w['label'] for w in weeks], A=len(A), a_done=a_done, a_miss=a_miss, B=len(B), b_ok=b_ok, b_de=b_de,
                              b_one=b_one, b_zero=b_zero, b_risk=b_risk, photos=len(photos), notes=len(notes),
                              photo_mb=round(sum(os.path.getsize(os.path.join(outdir, x['file'])) for x in photos) / 2**20, 1)), ensure_ascii=False))
        return

    def tag(t):
        c = {'達成': 't-ok', '已到': 't-ok', '未到': 't-no', '密集': 't-de', '密集風險': 't-de', '1次': 't-one'}[t]
        return f'<span class="tag {c}">{t}</span>'

    H = []
    w = H.append
    gen = dt.datetime.now().strftime('%Y/%m/%d %H:%M')
    wk = f"{mon:%m/%d}(一)～{fri:%m/%d}(五)"
    w(f'<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
      f'<title>全聯A/B級巡補週進度 {mon:%m%d}-{fri:%m%d} {VER}</title><style>{CSS}</style></head><body>')
    w(f'<div class="hdr"><h1>全聯A/B級巡補週進度</h1><span class="ver">{VER}｜{gen}</span>'
      f'<span class="hsub">週次 {wk}｜資料截至 {esc(asof_ts[:16])}</span><span class="sp"></span></div>')
    # Top5
    w('<div class="kpis">')
    w(f'<div class="kpi {"g" if a_miss == 0 else ""}"><div class="t">① A級本週達成率</div><b>{pct(a_done, len(A))}</b><span>{a_done} / {len(A)} 家已到</span></div>')
    w(f'<div class="kpi r"><div class="t">② 本週未到 A 級點</div><b>{a_miss} 家</b><span>週五前需補到</span></div>')
    w(f'<div class="kpi"><div class="t">③ B級12月達成（2次不密集）</div><b>{b_ok} / {len(B)}</b><span>達成率 {pct(b_ok, len(B))}</span></div>')
    w(f'<div class="kpi w"><div class="t">④ B級密集異常</div><b>{b_de} 家</b><span>密集風險（待觀察）{b_risk} 家・月底定案</span></div>')
    w(f'<div class="kpi r"><div class="t">⑤ B級尚缺</div><b>{b_one + b_zero} 家</b><span>只到 1 次 {b_one}・未到 {b_zero}</span></div>')
    w('</div>')

    w('<div class="tabs" id="tabs">' + ''.join(
        f'<button data-p="{k}" class="{"on" if i == 0 else ""}">{t}</button>' for i, (k, t) in enumerate(
            [('p1', '營業所彙總'), ('p2', f'未到A級點（{a_miss}）'), ('p3', 'A級明細'), ('p4', 'B級12月進度'),
             ('p5', f'A級啤酒冰箱照（{len(photos)}張）'), ('p6', '規則與假設')])) + '</div>')
    w('<div class="ofs" id="ofs"><button class="on" data-o="">全部營業所</button>' +
      ''.join(f'<button data-o="{esc(o)}">{esc(o.replace("營業所", ""))}</button>' for o in offices) + '</div>')

    # p1 彙總
    w('<div class="card pg" id="p1"><div class="sec">營業所彙總</div><div class="tw"><table><thead><tr><th>營業所</th>'
      '<th class="n">A級家數</th><th class="n">本週已到</th><th class="n">未到</th><th>A級達成率</th>'
      '<th class="n">B級家數</th><th class="n">達成</th><th class="n">密集</th><th class="n">密集風險</th><th class="n">1次</th><th class="n">未到</th><th>B級達成率</th></tr></thead><tbody>')
    for o in offices:
        a = [s for s in A if s['ofc'] == o]; b = [s for s in B if s['ofc'] == o]
        ad = sum(1 for s in a if s['wk']); bo = sum(1 for s in b if s['st'] == '達成')
        cnt = lambda t: sum(1 for s in b if s['st'] == t)
        r = ad / len(a) if a else 0; rb = bo / len(b) if b else 0
        w(f'<tr data-o="{esc(o)}"><td>{esc(o)}</td><td class="n">{len(a)}</td><td class="n">{ad}</td><td class="n">{len(a) - ad}</td>'
          f'<td><span class="bar"><i style="width:{r * 100:.0f}%"></i></span> {pct(ad, len(a))}</td>'
          f'<td class="n">{len(b)}</td><td class="n">{bo}</td><td class="n">{cnt("密集")}</td><td class="n">{cnt("密集風險")}</td><td class="n">{cnt("1次")}</td><td class="n">{cnt("未到")}</td>'
          f'<td><span class="bar"><i style="width:{rb * 100:.0f}%"></i></span> {pct(bo, len(b))}</td></tr>')
    w(f'<tr class="tot"><td>合計</td><td class="n">{len(A)}</td><td class="n">{a_done}</td><td class="n">{a_miss}</td><td>{pct(a_done, len(A))}</td>'
      f'<td class="n">{len(B)}</td><td class="n">{b_ok}</td><td class="n">{b_de}</td><td class="n">{b_one}</td><td class="n">{b_zero}</td><td>{pct(b_ok, len(B))}</td></tr>')
    w('</tbody></table></div></div>')

    # p2 未到A
    w(f'<div class="card pg hidden" id="p2"><div class="sec">本週（{wk}）尚未到的 A 級點</div><div class="tw"><table><thead><tr>'
      '<th>營業所</th><th>負責人</th><th>店家代碼</th><th>店名</th><th>地址</th><th>12月最近一次</th><th class="n">12月次數</th></tr></thead><tbody>')
    for s in A:
        if s['wk']: continue
        last = s['mo'][-1].strftime('%m/%d') if s['mo'] else '—'
        w(f'<tr data-o="{esc(s["ofc"])}"><td>{esc(s["ofc"])}</td><td>{esc(s["man"])}</td><td>{esc(s["code"])}</td><td>{esc(s["name"])}</td>'
          f'<td>{esc(s["addr"])}</td><td>{last}</td><td class="n">{len(s["mo"])}</td></tr>')
    w('</tbody></table></div></div>')

    # p3 A 明細
    w('<div class="card pg hidden" id="p3"><div class="sec">A級明細（本週每日到店；同日多人只算 1 次）</div><div class="tw"><table><thead><tr>'
      '<th>營業所</th><th>負責人</th><th>店名</th><th>狀態</th>' + ''.join(f'<th>{x:%m/%d}</th>' for x in wdays) +
      '<th>巡補人員</th><th class="n">照片</th></tr></thead><tbody>')
    for s in A:
        cells = ''.join(f'<td><span class="dot {"d1" if x in s["wkp"] else "d0"}">{"✔" if x in s["wkp"] else "·"}</span></td>' for x in wdays)
        ppl = '、'.join(sorted({p for x in s['wk'] for p in s['wkp'][x]}))
        npx = sum(len(ph_by.get((s['code'], x), [])) for x in s['wk'])
        w(f'<tr data-o="{esc(s["ofc"])}"><td>{esc(s["ofc"])}</td><td>{esc(s["man"])}</td><td>{esc(s["name"])}</td><td>{tag("已到" if s["wk"] else "未到")}</td>'
          f'{cells}<td>{esc(ppl)}</td><td class="n">{npx or ""}</td></tr>')
    w('</tbody></table></div></div>')

    # p4 B
    w(f'<div class="card pg hidden" id="p4"><div class="sec">B級 12 月進度（{m1:%m/%d}～{asof:%m/%d}；需分布在 ≥2 週，同一週跑完＝密集）</div><div class="tw"><table><thead><tr>'
      '<th>營業所</th><th>負責人</th><th>店名</th><th>狀態</th><th class="n">到店天數</th><th class="n">巡補週數</th><th>到店日期（人員）</th></tr></thead><tbody>')
    order = {'未到': 0, '1次': 1, '密集': 2, '密集風險': 2, '達成': 3}
    for s in sorted(B, key=lambda s: (oidx(s['ofc']), s['ofc'], order[s['st']], s['man'], s['name'])):
        ds = '　'.join(f'{x:%m/%d}（{"、".join(s["mop"][x])}）' for x in s['mo'])
        w(f'<tr data-o="{esc(s["ofc"])}"><td>{esc(s["ofc"])}</td><td>{esc(s["man"])}</td><td>{esc(s["name"])}</td><td>{tag(s["st"])}</td>'
          f'<td class="n">{len(s["mo"])}</td><td class="n">{s["eff"]}</td><td>{esc(ds)}</td></tr>')
    w('</tbody></table></div></div>')

    # p5 照片
    w(f'<div class="card pg hidden" id="p5"><div class="sec">A級啤酒冰箱照（取自業務王「全聯社」巡補回報 Excel 內嵌照片，未逐張下載原圖）</div>')
    cov = '；'.join(f'{x:%m/%d}：' + '、'.join(o.replace('營業所', '') for o in sorted(srcs[x], key=oidx)) for x in sorted(srcs)) or '無'
    w(f'<p class="mu">本次有照片檔的日期／營業所：{esc(cov)}。其餘日期／營業所尚無巡補回報 Excel，照片待補。</p>')
    for day in wdays:
        items = [(s, ph_by[(s['code'], day)]) for s in A if (s['code'], day) in ph_by]
        if not items: continue
        w(f'<div class="sec" style="margin-top:.8rem">{day:%m/%d}（{"一二三四五六日"[day.weekday()]}）</div><div class="ph">')
        for s, ps in items:
            imgs = ''.join(f'<img loading="lazy" src="{esc(x["file"])}" alt="">' for x in ps)
            w(f'<div class="pc" data-o="{esc(s["ofc"])}"><div class="im">{imgs}</div><div class="cap"><b>{esc(s["name"])}</b>　{esc(s["ofc"].replace("營業所", "所"))}・{esc("、".join(sorted({x["man"] for x in ps})))}</div></div>')
        w('</div>')
    w('</div>')

    # p6 規則
    w(f'''<div class="card pg hidden" id="p6"><div class="sec">規則與假設</div><ul class="note">
<li>資料來源：業務王「工作管理」匯出（區間 {esc(rng[0][:10])}～{esc(asof_ts[:16])}）、「客戶資料」匯出。</li>
<li>門市範圍：客戶資料中店家型態＝全聯社、營業中、客戶等級 S；店家等級「連鎖超市A」＝A級、「連鎖超市B」＝B級（大全聯量販不列入）。營業所、負責人取客戶資料的「營業所/課」「執行人員」。</li>
<li>到店認定：工作管理「工作流程」含「{FLOW_KEY}」且任務狀態＝完成，日期以打卡時間為準；同一店同一天多人打卡只算 1 次。</li>
<li>A級：每週（週一～週日）至少 1 次；本報表週次 {wk}，資料截至 {esc(asof_ts[:16])}，之後的到店尚未反映。</li>
<li>B級：每月 2 次且不可密集。間隔天數本身不算密集（隔 1 天也可以）；<b>當月所有巡補都在同一週（週一～週日），之後整月沒再巡補＝密集</b>；月份未結束時標「密集風險」，月底後定案。達成＝≥2 次且分布在 ≥2 週。</li>
<li>照片：只用巡補回報 Excel 內嵌的「啤酒」冰箱陳列欄照片，依門市／日期整理；同店同日相同照片只留一張。</li>
</ul></div>''')

    w('''<script>
let P='p1',O='';const $=s=>[...document.querySelectorAll(s)];
function ap(){$('.pg').forEach(e=>e.classList.toggle('hidden',e.id!==P));$('[data-o]').forEach(e=>{if(e.tagName==='BUTTON')return;e.classList.toggle('hidden',!!O&&e.dataset.o!==O)})}
$('#tabs button').forEach(b=>b.onclick=()=>{$('#tabs button').forEach(x=>x.classList.remove('on'));b.classList.add('on');P=b.dataset.p;ap()});
$('#ofs button').forEach(b=>b.onclick=()=>{$('#ofs button').forEach(x=>x.classList.remove('on'));b.classList.add('on');O=b.dataset.o;ap()});
document.addEventListener('click',e=>{if(e.target.matches('.pc img')){const z=document.createElement('div');z.id='zoom';z.innerHTML='<img src="'+e.target.src+'">';z.onclick=()=>z.remove();document.body.appendChild(z)}});
</script></body></html>''')
    fn = os.path.join(outdir, f'全聯AB級巡補週進度_{mon:%m%d}-{fri:%m%d}_{VER}.html')
    with open(fn, 'w', encoding='utf-8') as f:
        f.write(''.join(H))
    summary = dict(file=fn, A=len(A), a_done=a_done, a_miss=a_miss, B=len(B), b_ok=b_ok, b_de=b_de, b_one=b_one,
                   b_zero=b_zero, photos=len(photos), multi=multi, asof=asof_ts, cov=cov,
                   miss=[(s['ofc'], s['man'], s['name']) for s in A if not s['wk']])
    with open(os.path.join(outdir, 'summary.json'), 'w', encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=1)
    print(json.dumps({k: v for k, v in summary.items() if k != 'miss'}, ensure_ascii=False))
    print('未到A', len(summary['miss']))


if __name__ == '__main__':
    main()
