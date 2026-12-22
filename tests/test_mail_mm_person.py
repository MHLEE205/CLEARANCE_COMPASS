# -*- coding: utf-8 -*-
"""📧 メール画面 (MailPortal) = MM_PERSON 版の試験 — v4.12 (D-32 · D-33 · R17)
✦ Powered by LEENAI Automation System

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んで index.html を開き、
Graph (SharePoint リスト MM_PERSON · 本人のメールボックス) は 架空の値 (TEST · example.test) だけを返す 偽物にして 次を確かめる。
  ① 2 区域 「急ぎ」(P1) · 「重要」(P2) · 数 · 古い順 · 情報 · 要約 の字 0 · Prio が P1/P2 以外 · 担当変更中 · 返信済 · 参考 · 他人 = 出ない
  ② 行の 済 · 急ぎではない · 担当違い (理由 3 つ) = PATCH 1 回 · MM_PERSON の items/{id}/fields · 決まった欄だけ · If-Match あり
  ③ 選んで 「済にする」 (複数) = 1 件 1 PATCH
  ④ 自分の項目だけ — 管理者の全員表示 · 他の人の表示 = 書くボタン 0 · 管理者画面 = 担当者別 急ぎ/重要 の数 · ログ表なし
  ⑤ プレビュー = 本文 GET 1 回 · ボタン 済 · 急ぎではない · 担当違い (フラグなし) · プレビューの 済
  ⑥ #mpRoot · プレビュー · 担当違いの欄 = #app の中で見える (D-19)
  ⑦ 412 → 読み直し → まだ 未処理 なら もう 1 回 · もう 済 (他で変更) なら止めて知らせる
  ⑧ 画面の字に ハングル 0 · ✦ がファイルにある
  ⑩ 戻す → State 未処理 (急ぎではない だったものは NotUrgent 2 欄を空に) · 一覧に戻る
  ⑪ 急ぎではない = State 済 + NotUrgentAt/NotUrgentBy (それ以外の欄 0)
  ⑫ 要求の記録に MAIL_TASKS* · MAIL_REASSIGN_LOG · /me/messages への PATCH/POST/DELETE · PUT (clearance_status.json) = 0

使い方:  python tests/test_mail_mm_person.py [index.html]
必要: Python Playwright · Chromium · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ
"""
import datetime
import json
import os
import pathlib
import re
import sys
import urllib.parse
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
INDEX = pathlib.Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else HERE.parent / 'index.html'
COMMON_DIR = os.environ.get('LEENAI_COMMON_DIR')

SITE = 'TESTSITE'
LP = 'LIST-MMP'          # MM_PERSON
LT = 'LIST-OLD-T'        # MAIL_TASKS (読まれてはいけない)
LA = 'LIST-OLD-A'
LL = 'LIST-OLD-L'
STAFF = [
    {'code': 'TEST01', 'name_ja': 'テスト一', 'email': 't01@example.test', 'active': True, 'portal_admin': False},
    {'code': 'TEST02', 'name_ja': 'テスト二', 'email': 't02@example.test', 'active': True, 'portal_admin': False},
    {'code': 'TEST03', 'name_ja': 'テスト三', 'email': 't03@example.test', 'active': True, 'portal_admin': False},
    {'code': 'TEST09', 'name_ja': 'テスト管理', 'email': 't09@example.test', 'active': True, 'portal_admin': True},
]
UTC = datetime.timezone.utc


def iso(dt):
    return dt.astimezone(UTC).strftime('%Y-%m-%dT%H:%M:%SZ')


def items():
    now = datetime.datetime.now(UTC)
    h = lambda n: iso(now - datetime.timedelta(hours=n))

    def it(i, staff, prio, state, at, **kw):
        f = {'Imid': f'<m{i}@example.test>', 'Staff': staff, 'Prio': prio, 'State': state, 'At': at,
             'Subj': f'テスト件名 {i}', 'FromName': f'Example Sender {i}', 'FromDomain': 'example.test',
             'Summary': f'テスト要点 {i}', 'Pol': 'TESTPOL', 'InvoiceNo': f'TEST-{i:02d}', 'PartyType': 'x', 'Role': 'x',
             'Why': 'x', 'Conv': 'x', 'Rule': 'x', 'Eng': 'x'}
        f.update(kw)
        return str(i), f

    rows = [
        it(1, 'TEST01', 'P1', '未処理', h(30)),
        it(2, 'TEST01', 'P1', '未処理', h(40)),     # 急ぎ の一番古い
        it(3, 'TEST01', 'P1', '未処理', h(20)),
        it(4, 'TEST01', 'P2', '未処理', h(10)),
        it(5, 'TEST01', 'P2', '未処理', h(50)),     # 重要 の一番古い
        it(6, 'TEST01', 'P3', '未処理', h(5)),      # P1/P2 以外 = 出ない
        it(7, 'TEST01', 'P1', '未処理', h(6), ReassignTo='TEST02', ReassignReason='担当違い', ReassignBy='TEST01', ReassignAt=h(1)),
        it(8, 'TEST01', 'P1', '返信済', h(7)),
        it(9, 'TEST01', 'P2', '参考', h(8)),
        it(10, 'TEST01', 'P1', '済', h(9), StateAt=iso(now - datetime.timedelta(minutes=5)), StateBy='TEST01',
           NotUrgentAt=iso(now - datetime.timedelta(minutes=5)), NotUrgentBy='TEST01'),
        it(11, 'TEST02', 'P1', '未処理', h(3)),     # 他の人
        it(12, 'TEST01', 'P1', '済', h(60), StateAt=h(49), StateBy='TEST01'),   # 2 日前 = 今日完了 に出ない
        it(13, 'TEST03', 'P2', '未処理', h(2)),
    ]
    return {k: {'f': v, 'etag': f'"e{k},1"', 'ver': 1} for k, v in rows}


class FakeGraph:
    def __init__(self):
        self.items = items()
        self.log = []            # (method, path?query, if-match, body)
        self.conflict = {}       # id → 'ver' (版だけ変わる) / dict (欄も変わる)

    def bump(self, iid):
        it = self.items[iid]
        it['ver'] += 1
        it['etag'] = f'"e{iid},{it["ver"]}"'

    def match(self, f, flt):
        for part in flt.split(' and '):
            m = re.fullmatch(r"fields/(\w+) (eq|ge) '(.*)'", part.strip())
            if not m:
                raise ValueError('filter ' + part)
            k, op, v = m.group(1), m.group(2), m.group(3).replace("''", "'")
            cur = f.get(k) or ''
            if op == 'eq' and cur != v:
                return False
            if op == 'ge' and not (cur >= v):
                return False
        return True

    def item_json(self, iid):
        it = self.items[iid]
        return {'id': iid, '@odata.etag': it['etag'], 'fields': dict(it['f'])}

    def handle(self, method, url, headers, body):
        u = urllib.parse.urlparse(url)
        p = urllib.parse.unquote(u.path)
        qs = urllib.parse.parse_qs(u.query)
        self.log.append({'m': method, 'p': p, 'q': urllib.parse.unquote(u.query), 'im': headers.get('if-match'), 'body': body})
        J = lambda d, st=200: (st, json.dumps(d))
        if p.endswith('/sites/leenear.sharepoint.com:/sites/leenearsite1'):
            return J({'id': SITE})
        if p.endswith(f'/sites/{SITE}/lists'):
            return J({'value': [{'id': LT, 'displayName': 'MAIL_TASKS'}, {'id': LA, 'displayName': 'MAIL_TASKS_ARCHIVE'},
                                {'id': LL, 'displayName': 'MAIL_REASSIGN_LOG'}, {'id': LP, 'displayName': 'MM_PERSON'}]})
        m = re.search(rf'/sites/{SITE}/lists/([^/]+)/items(?:/([^/]+))?(/fields)?$', p)
        if m:
            lid, iid, fl = m.group(1), m.group(2), m.group(3)
            if lid != LP:
                return J({'error': 'old list'}, 404)
            if method == 'GET' and not iid:
                flt = (qs.get('$filter') or [''])[0]
                return J({'value': [self.item_json(k) for k, v in self.items.items() if self.match(v['f'], flt)]})
            if method == 'GET' and iid:
                return J(self.item_json(iid))
            if method == 'PATCH' and iid and fl:
                c = self.conflict.pop(iid, None)
                if c is not None:
                    self.bump(iid)
                    if isinstance(c, dict):
                        self.items[iid]['f'].update(c)
                im = headers.get('if-match')
                if im and im != self.items[iid]['etag']:
                    return J({'error': 'precondition'}, 412)
                upd = json.loads(body or '{}')
                for k, v in upd.items():
                    if v is None:
                        self.items[iid]['f'].pop(k, None)
                    else:
                        self.items[iid]['f'][k] = v
                self.bump(iid)
                return J(dict(self.items[iid]['f']))
            return J({'error': 'no'}, 405)
        if p.endswith('/me/messages') and method == 'GET':
            flt = (qs.get('$filter') or [''])[0]
            mm = re.search(r"internetMessageId eq '(.*)'", flt)
            imid = mm.group(1) if mm else ''
            return J({'value': [{'id': 'MSG-' + str(abs(hash(imid)) % 10000), 'webLink': 'https://example.test/ol',
                                 'subject': 'テスト本文の件名', 'from': {'emailAddress': {'name': 'Example Sender', 'address': 's@example.test'}},
                                 'toRecipients': [{'emailAddress': {'name': 'T', 'address': 't01@example.test'}}], 'ccRecipients': [],
                                 'receivedDateTime': iso(datetime.datetime.now(UTC)),
                                 'body': {'contentType': 'html', 'content': '<p>テスト本文</p>'}, 'hasAttachments': False, 'attachments': []}]})
        return J({'error': 'not found'}, 404)


SETUP = r"""
async ([staff,email])=>{
  document.getElementById('ln-splash')&&(document.getElementById('ln-splash').style.display='none');
  document.getElementById('app').style.display='';
  LEENAI.auth=Object.assign({},LEENAI.auth||{},{token:async()=>'TEST',status:{graphExtra:'ok'}});
  LEENAI.master=Object.assign({},LEENAI.master||{},{get:async(k)=>k==='staff'?staff:[]});
  Object.defineProperty(LEENAI,'user',{configurable:true,get:()=>({email:email,name:'TEST'})});   // 共通の user は getter だけ
  window.__toasts=[];
  LEENAI.toast=function(m,k){window.__toasts.push([String(m),k||'']);};
  switchTab('mail');
  for(let i=0;i<200;i++){ if(MailPortal._S.updatedAt&&!MailPortal._S.busy) break; await new Promise(r=>setTimeout(r,50)); }
  return !!MailPortal._S.updatedAt;
}
"""

STATE = r"""
()=>{
  const S=MailPortal._S, R=document.getElementById('mpRoot'), P=document.getElementById('mpPanel');
  const vis=e=>!!(e&&e.offsetParent!==null&&e.getBoundingClientRect().height>0);
  return {
    view:S.view, tab:S.tab, hidden:S.hidden,
    open:S.open.map(x=>x.id), done:S.done.map(x=>x.id), pending:S.pending.map(x=>x.id),
    heads:[...P.querySelectorAll('.mp-ghead')].map(e=>e.textContent),
    rows:[...P.querySelectorAll('.mp-row[data-pv="O"]')].map(e=>e.getAttribute('data-id')),
    chips:[...P.querySelectorAll('.mp-chip')].map(e=>e.textContent),
    tabs:[...P.querySelectorAll('.mp-tab')].map(e=>e.textContent),
    acts:[...R.querySelectorAll('[data-act]')].map(e=>e.getAttribute('data-act')),
    text:R.innerText, admin:document.getElementById('mpAdmin').innerText,
    pvShown:vis(document.getElementById('mpPv')),
    pvBtns:[...document.querySelectorAll('#mpPvHead .mp-pv-btns button')].map(e=>e.textContent),
    inApp:['mpRoot','mpPv','mpPanel'].every(id=>document.getElementById('app').contains(document.getElementById(id))),
    rs:(()=>{const e=R.querySelector('.mp-rs');return e?{inApp:document.getElementById('app').contains(e),vis:vis(e),reasons:[...e.querySelectorAll('[data-act="reason"]')].map(b=>b.textContent)}:null;})(),
    toasts:window.__toasts.slice(), busy:S.busy
  };
}
"""


def main():
    results = []

    def check(name, ok, detail=''):
        results.append(bool(ok))
        print(('PASS ' if ok else 'FAIL ') + name + ('' if ok else '  ← ' + str(detail)[:400]))

    html_text = INDEX.read_text(encoding='utf-8')
    with sync_playwright() as p:
        br = p.chromium.launch()

        def open_as(email):
            g = FakeGraph()
            pg = br.new_page(viewport={'width': 1400, 'height': 900})
            errors = []
            pg.on('pageerror', lambda e: errors.append(str(e)))

            def route(r):
                u = r.request.url
                if '/LEENAI_COMMON/' in u:
                    if COMMON_DIR:
                        f = pathlib.Path(COMMON_DIR) / u.rsplit('/', 1)[-1].split('?')[0]
                        return r.fulfill(path=str(f), content_type='text/css' if f.suffix == '.css' else 'application/javascript')
                    return r.continue_()
                if u.startswith('https://graph.microsoft.com/'):
                    st, body = g.handle(r.request.method, u, r.request.headers, r.request.post_data)
                    return r.fulfill(status=st, body=body, content_type='application/json')
                if u.startswith('file:') or u.startswith('data:'):
                    return r.continue_()
                g.log.append({'m': r.request.method, 'p': 'OTHER ' + u.split('?')[0], 'q': '', 'im': None, 'body': None})
                return r.abort()

            pg.route('**/*', route)
            pg.goto(INDEX.as_uri())
            pg.wait_for_function('window.LEENAI && window.MailPortal && typeof switchTab==="function"')
            ok = pg.evaluate(SETUP, [STAFF, email])
            return pg, g, errors, ok

        def st(pg):
            return pg.evaluate(STATE)

        def act(pg, sel, n_toast=None):
            n = len(pg.evaluate('window.__toasts')) if n_toast is None else n_toast
            pg.click(sel)
            pg.wait_for_function(f'window.__toasts.length>{n}', timeout=10000)
            pg.wait_for_timeout(150)
            pg.wait_for_function('!MailPortal._S.busy')
            pg.wait_for_timeout(100)

        def writes(g, since=0):
            return [x for x in g.log[since:] if x['m'] != 'GET']

        # ── 本人 (一般職員) ──
        pg, g, errors, ok = open_as('t01@example.test')
        check('0 読み込み', ok and not errors, errors)
        s = st(pg)
        check('① 未処理 = P1/P2 · 担当変更中 · 返信済 · 参考 · 他人 · P3 は出ない', sorted(s['open'], key=int) == ['1', '2', '3', '4', '5'], s['open'])
        check('① 2 区域 「急ぎ 3」「重要 2」 · 古い順', [h.split(' —')[0] for h in s['heads']] == ['急ぎ 3', '重要 2'] and s['rows'] == ['2', '1', '3', '5', '4'], (s['heads'], s['rows']))
        check('① 絞り込み すべて / 急ぎ / 重要', s['chips'] == ['すべて 5', '急ぎ 3', '重要 2'], s['chips'])
        check('① Prio が P1/P2 以外 = 1 件 (表示しない)', s['hidden'] == 1, s['hidden'])
        check('① 今日完了 = 今日 自分で 済 にしたもの だけ · 担当変更中 = 1', s['done'] == ['10'] and s['pending'] == ['7'], (s['done'], s['pending']))
        check('① タブ = 未処理 · 今日完了 (未判定 なし)', [t.split(' ')[0] for t in s['tabs']] == ['未処理', '今日完了'] and '未判定' not in s['text'], s['tabs'])
        check('① 情報 · 要約 · フラグ の字 0', not re.search('情報|要約|フラグ|担当する', s['text']), s['text'][:200])
        check('④ 行の ボタン = 済 · 急ぎではない · 担当違い (各 5) · flag/take なし',
              s['acts'].count('rowdone') == 5 and s['acts'].count('rownu') == 5 and s['acts'].count('rsopen') == 5
              and not {'flag', 'flagsel', 'take'} & set(s['acts']), s['acts'])
        row1 = pg.inner_text('.mp-row[data-id="1"]')
        check('④ 行 = 送信者 · ドメイン · 件名 · 要点 · POL/IV', all(w in row1 for w in ['Example Sender 1', 'example.test', 'テスト件名 1', 'テスト要点 1', 'TESTPOL', 'IV TEST-01']), row1)
        check('⑥ #mpRoot · #mpPv · #mpPanel = #app の中', s['inApp'])
        check('⑧ 画面の字に ハングル 0', not re.search('[\uac00-\ud7a3\u3130-\u318f]', s['text']), '')
        check('⑧ ✦ Powered by LEENAI Automation System がファイルにある', '✦ Powered by LEENAI Automation System' in html_text)
        check('⑫ 読み込みで MM_PERSON 以外の リスト · 書き込み 0',
              not writes(g) and not any(f'/lists/{x}/' in e['p'] for e in g.log for x in (LT, LA, LL)), writes(g))

        # ② 済 (行)
        k = len(g.log)
        act(pg, '.mp-row[data-id="1"] [data-act="rowdone"]')
        w = writes(g, k)
        b = json.loads(w[0]['body']) if w else {}
        check('② 済 = PATCH 1 回 · MM_PERSON items/1/fields · If-Match · State/StateAt/StateBy だけ',
              len(w) == 1 and w[0]['m'] == 'PATCH' and w[0]['p'].endswith(f'/lists/{LP}/items/1/fields') and w[0]['im']
              and set(b) == {'State', 'StateAt', 'StateBy'} and b['State'] == '済' and b['StateBy'] == 'TEST01', w)
        s = st(pg)
        check('② 済 のあと 一覧から消え 今日完了 に出る', '1' not in s['open'] and '1' in s['done'], (s['open'], s['done']))

        # ⑪ 急ぎではない (行)
        k = len(g.log)
        act(pg, '.mp-row[data-id="3"] [data-act="rownu"]')
        w = writes(g, k)
        b = json.loads(w[0]['body']) if w else {}
        check('⑪ 急ぎではない = PATCH 1 回 · State 済 + NotUrgentAt/NotUrgentBy だけ',
              len(w) == 1 and w[0]['p'].endswith(f'/lists/{LP}/items/3/fields') and w[0]['im']
              and set(b) == {'State', 'StateAt', 'StateBy', 'NotUrgentAt', 'NotUrgentBy'} and b['State'] == '済' and b['NotUrgentBy'] == 'TEST01', w)
        check('⑪ 急ぎではない のあと 一覧から消える', '3' not in st(pg)['open'])

        # ② 担当違い (理由 3 つ · #app の中)
        pg.click('.mp-row[data-id="4"] [data-act="rsopen"]')
        s = st(pg)
        check('② 担当違い の欄 = #app の中で見える · 理由 3 つ', s['rs'] and s['rs']['inApp'] and s['rs']['vis'] and s['rs']['reasons'] == ['担当違い', '一時代理', 'その他'], s['rs'])
        opts = pg.eval_on_selector('.mp-rs select', 'e=>[...e.options].map(o=>o.value)')
        check('② 移す先 = 自分 · 管理者 以外', opts == ['TEST02', 'TEST03'], opts)
        pg.select_option('.mp-rs select', 'TEST03')
        pg.click('.mp-rs [data-act="reason"][data-v="その他"]')
        k = len(g.log)
        act(pg, '.mp-rs [data-act="rsdo"]')
        w = writes(g, k)
        b = json.loads(w[0]['body']) if w else {}
        check('② 担当違い = PATCH 1 回 · Reassign* 4 欄だけ (Staff · State · DELETE · ログ 0)',
              len(w) == 1 and w[0]['m'] == 'PATCH' and w[0]['p'].endswith(f'/lists/{LP}/items/4/fields') and w[0]['im']
              and set(b) == {'ReassignTo', 'ReassignReason', 'ReassignBy', 'ReassignAt'} and b['ReassignTo'] == 'TEST03'
              and b['ReassignReason'] == 'その他' and b['ReassignBy'] == 'TEST01', w)
        s = st(pg)
        check('② 担当違い のあと 一覧から消え 「担当変更 処理中」 に出る', '4' not in s['open'] and '4' in s['pending'], (s['open'], s['pending']))

        # ③ 選んで 済にする (複数)
        pg.check('.mp-row[data-id="2"] [data-act="sel"]')
        pg.check('.mp-row[data-id="5"] [data-act="sel"]')
        pg.click('[data-act="askdone"]')
        k = len(g.log)
        act(pg, '[data-act="dodone"]')
        w = writes(g, k)
        check('③ 2 件 選んで 済にする = PATCH 2 回 (State 済)',
              len(w) == 2 and all(json.loads(x['body'])['State'] == '済' and x['im'] for x in w)
              and sorted(x['p'].split('/items/')[1] for x in w) == ['2/fields', '5/fields'], w)
        s = st(pg)
        check('③ 一覧が空 · 今日完了 5 件', s['open'] == [] and sorted(s['done'], key=int) == ['1', '2', '3', '5', '10'], (s['open'], s['done']))

        # ⑩ 戻す (急ぎではない だったもの = NotUrgent を空に)
        pg.click('[data-act="tab"][data-v="done"]')
        s = st(pg)
        check('⑩ 今日完了 タブ = 担当変更 処理中 の行 (ボタンなし)', '担当変更 処理中 2件' in s['text'] and '情報' not in s['text'] and '要約' not in s['text'], s['text'][-300:])
        k = len(g.log)
        act(pg, '[data-act="restore"][data-id="3"]')
        w = writes(g, k)
        b = json.loads(w[0]['body']) if w else {}
        check('⑩ 戻す (急ぎではない) = State 未処理 + NotUrgentAt/By = null',
              len(w) == 1 and w[0]['im'] and b.get('State') == '未処理' and b.get('StateBy') == 'TEST01'
              and 'NotUrgentAt' in b and b['NotUrgentAt'] is None and b['NotUrgentBy'] is None and set(b) == {'State', 'StateAt', 'StateBy', 'NotUrgentAt', 'NotUrgentBy'}, w)
        k = len(g.log)
        act(pg, '[data-act="restore"][data-id="1"]')
        w = writes(g, k)
        b = json.loads(w[0]['body']) if w else {}
        check('⑩ 戻す (ふつう) = State/StateAt/StateBy だけ', len(w) == 1 and set(b) == {'State', 'StateAt', 'StateBy'} and b['State'] == '未処理', w)
        s = st(pg)
        check('⑩ 戻したものが 未処理 に戻る', '1' in s['open'] and '3' in s['open'], s['open'])

        # ⑦ 412 — 版だけ変わった → 読み直して もう 1 回
        pg.click('[data-act="tab"][data-v="open"]')
        g.conflict['1'] = 'ver'
        k = len(g.log)
        act(pg, '.mp-row[data-id="1"] [data-act="rowdone"]')
        seq = [(x['m'], x['p'].split('/items/')[-1]) for x in g.log[k:] if '/items/1' in x['p']]
        check('⑦ 412 (まだ 未処理) → GET → PATCH もう 1 回 → 済', seq[:3] == [('PATCH', '1/fields'), ('GET', '1'), ('PATCH', '1/fields')] and g.items['1']['f']['State'] == '済', seq)
        # ⑦ 412 — MM が先に 返信済 にした → 止める · 知らせる
        g.conflict['3'] = {'State': '返信済'}
        k = len(g.log)
        act(pg, '.mp-row[data-id="3"] [data-act="rowdone"]')
        seq = [(x['m'], x['p'].split('/items/')[-1]) for x in g.log[k:] if '/items/3' in x['p']]
        t = pg.evaluate('window.__toasts')[-1]
        check('⑦ 412 (もう 返信済) → GET → 止まる (2 回目の PATCH 0) · 知らせる',
              seq[:2] == [('PATCH', '3/fields'), ('GET', '3')] and seq.count(('PATCH', '3/fields')) == 1
              and g.items['3']['f']['State'] == '返信済' and '先に変更' in t[0] and t[1] == 'danger', (seq, t))

        # ⑤ プレビュー
        g.items['5']['f']['State'] = '未処理'
        pg.eval_on_selector('#mpRefresh', 'e=>e.click()')   # 上に貼り付く帯の下に隠れることがあるので DOM で押す
        pg.wait_for_timeout(300)
        pg.wait_for_function('!MailPortal._S.busy')
        k = len(g.log)
        pg.click('.mp-row[data-id="5"] .mp-subj')
        pg.wait_for_function('document.querySelectorAll("#mpPvHead .mp-pv-btns button").length>0 && document.getElementById("mpPvFrame").getAttribute("srcdoc")')
        s = st(pg)
        gets = [x for x in g.log[k:] if '/me/messages' in x['p']]
        check('⑤ プレビュー = #app の中で見える · 本文 GET 1 回 · 書き込み 0', s['pvShown'] and len(gets) == 1 and gets[0]['m'] == 'GET' and not writes(g, k), gets)
        check('⑤ プレビューのボタン = 済 · 急ぎではない · 担当違い (フラグなし)',
              s['pvBtns'][:3] == ['済', '急ぎではない', '担当違い'] and not any('フラグ' in x for x in s['pvBtns']), s['pvBtns'])
        k = len(g.log)
        act(pg, '#mpPvHead [data-act="pvdone"]')
        w = writes(g, k)
        check('⑤ プレビューの 済 = PATCH 1 回 · State 済', len(w) == 1 and w[0]['p'].endswith('/items/5/fields') and json.loads(w[0]['body'])['State'] == '済', w)

        # ⑫ 全体の要求記録
        allw = writes(g)
        check('⑫ 書き込み = MM_PERSON の PATCH だけ (POST · PUT · DELETE 0)', all(x['m'] == 'PATCH' and f'/lists/{LP}/items/' in x['p'] for x in allw), allw)
        check('⑫ MAIL_TASKS* · MAIL_REASSIGN_LOG の リスト 要求 0', not any(f'/lists/{x}' in e['p'] for e in g.log for x in (LT, LA, LL)))
        check('⑫ /me/messages への GET 以外 0', not any('/me/' in e['p'] and e['m'] != 'GET' for e in g.log))
        check('⑫ clearance_status.json PUT 0', not any(e['m'] == 'PUT' for e in g.log))
        check('0 ページのエラー 0', not errors, errors)
        pg.close()

        # ── 管理者 (全員表示 = 閲覧のみ) ──
        pg, g, errors, ok = open_as('t09@example.test')
        s = st(pg)
        check('④ 管理者 全員表示 = 他の人の項目も見える', s['view'] == 'ALL' and '11' in s['open'] and '13' in s['open'], s['open'])
        check('④ 管理者 全員表示 = 書くボタン 0 · 閲覧のみ と表示',
              not {'rowdone', 'rownu', 'rsopen', 'sel', 'selall', 'askdone', 'restore'} & set(s['acts']) and '閲覧のみ' in s['text'], s['acts'])
        pg.select_option('#mpView', 'TEST01')
        pg.wait_for_timeout(300)
        pg.wait_for_function('!MailPortal._S.busy && MailPortal._S.view==="TEST01"')
        pg.wait_for_timeout(200)
        s = st(pg)
        check('④ 管理者が 他の人 (TEST01) を表示 = 一覧は見える · 書くボタン 0',
              len(s['open']) == 5 and not {'rowdone', 'rownu', 'rsopen', 'sel', 'restore'} & set(s['acts']), (s['open'], s['acts']))
        pg.select_option('#mpView', 'ALL')
        pg.wait_for_timeout(300)
        pg.wait_for_function('!MailPortal._S.busy')
        pg.eval_on_selector('#mpAdminBtn', 'e=>e.click()')
        pg.wait_for_timeout(300)
        pg.wait_for_function('!MailPortal._S.busy && MailPortal._S.adminMode')
        pg.wait_for_timeout(200)
        s = st(pg)
        hdr = pg.eval_on_selector_all('#mpAdmin th', 'es=>es.map(e=>e.textContent)')
        check('④ 管理者画面 = 担当者別 急ぎ · 重要 · 合計 · 最も古い', hdr == ['担当者', '急ぎ', '重要', '合計', '最も古い'], hdr)
        rows_admin = pg.eval_on_selector_all('#mpAdmin tr.click', 'es=>es.map(e=>[...e.children].map(c=>c.textContent))')
        check('④ 管理者画面 の数 (TEST01 急ぎ 3 · 重要 2 / TEST02 急ぎ 1 / TEST03 重要 1)',
              sorted(r[:4] for r in rows_admin) == sorted([['テスト一', '3', '2', '5'], ['テスト二', '1', '0', '1'], ['テスト三', '0', '1', '1']]), rows_admin)
        check('④ 管理者画面 = ログ表 · 情報 · 要約 · 未判定 の字 0', not re.search('ログ|情報|要約|未判定', s['admin']), s['admin'][:300])
        check('⑫ 管理者でも 書き込み 0 · 古いリスト 0',
              not writes(g) and not any(f'/lists/{x}' in e['p'] for e in g.log for x in (LT, LA, LL)), writes(g))
        check('0 ページのエラー 0 (管理者)', not errors, errors)
        pg.close()
        br.close()

    n_ok = sum(results)
    print(f'結果 {n_ok}/{len(results)} PASS')
    return 0 if n_ok == len(results) else 1


if __name__ == '__main__':
    sys.exit(main())
