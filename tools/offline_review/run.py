"""定期離線覆核（不呼叫 LLM）。步驟見同資料夾 README.md。

python -m tools.offline_review.run prepare --work DIR   # 產生 candidates.csv、audit.csv
python -m tools.offline_review.run build   --work DIR   # 依填好的決定產生 review_inbox/*_已確認.xlsx
python -m pipeline.review_import                        # 寫回 news_daily
python -m tools.offline_review.run tidy                 # 還原匯入時被刷新的 13F／Form 4 對照欄（與 git HEAD 比較）
python -m tools.offline_review.run check                # 全量檢查
"""
import argparse
import glob
import subprocess
from pathlib import Path
import openpyxl
import pandas as pd
from pipeline.records import csv_frame, excel_bytes
from pipeline.repository import LocalRepository, read_json
from pipeline.review_import import load_rules
from .classify import classify, guard, mentions

LEVELS = list('12345')
HEADER = ['序號', 'news_id', '日期', '人工版本', '最終決定', '新事件代碼', '目前事件代碼', '目前Level', '公司',
          '標題（點擊開原文）', '更正公司', '更正Ticker', '覆核註記', '覆核人']
KEY = ['Title', 'Title_ZH', 'Company']


def load():
    frames = [pd.read_csv(f, dtype=str, keep_default_na=False, encoding='utf-8-sig').assign(_day=Path(f).stem)
              for f in sorted(glob.glob('news_daily/*.csv'))]
    return pd.concat(frames, ignore_index=True).fillna('')


def pending(data):
    rows = data[data['已人工覆核'] != 'True'].copy()
    hits = [classify(r) for r in rows.to_dict('records')]
    rows['rule'], rows['why'] = [h[0] for h in hits], [h[1] for h in hits]
    rows['llm'] = [c if s == 'OK' and l in LEVELS else '' for c, s, l in zip(rows.Event_Code, rows['LLM狀態'], rows.Level)]
    return rows


def prepare(work):
    rows = pending(load())
    print('未覆核', len(rows), rows._day.min(), rows._day.max())
    unique = rows.sort_values('llm', ascending=False).drop_duplicates(KEY)
    hit = (unique.llm != '') | (unique.rule != '')
    cand = unique[hit].copy()
    cand['建議代碼'] = [a or b for a, b in zip(cand.llm, cand.rule)]
    audit = unique[~hit]
    audit = audit[[guard(r) and mentions(f"{r['Title']} {r['Title_ZH']}", r['Company'], r['Ticker'])
                   for r in audit.to_dict('records')]].copy()
    audit['建議代碼'] = ''
    for name, frame in (('candidates', cand), ('audit', audit)):
        frame = frame.sort_values(['建議代碼', 'Company', 'Title']).reset_index(drop=True)
        for c in ('決定', '更正公司', '更正Ticker', '理由'):
            frame[c] = ''
        frame.insert(0, 'id', range(len(frame)))
        frame[['id', '決定', '建議代碼', 'llm', 'rule', 'Ticker', *KEY, '中文摘要', 'URL', '更正公司', '更正Ticker', '理由']] \
            .to_csv(Path(work) / f'{name}.csv', index=False, encoding='utf-8-sig')
        print(name, len(frame))


def decisions(work, rules):
    out = {}
    for name in ('audit', 'candidates'):
        frame = pd.read_csv(Path(work) / f'{name}.csv', dtype=str, keep_default_na=False, encoding='utf-8-sig')
        for r in frame.to_dict('records'):
            code = r['決定'].strip() or r['建議代碼']  # 空白：candidates 採建議代碼，audit 排除
            if code == 'X' or not code:
                code = ''
            elif code not in rules or rules[code]['Level'] not in LEVELS:
                raise SystemExit(f"{name} id {r['id']}：代碼 {code} 不在規則表或 Level 為 0")
            out[tuple(r[k] for k in KEY)] = (code, r['更正公司'], r['更正Ticker'], '逐筆檢視｜' + (r['理由'] or (
                '標題檢視：' + code if code else '標題檢視：非該公司風險事件')))
    return out


def build(work, reviewer, chunk):
    rules = load_rules(Path('Parameter_Event.xlsx').read_bytes())
    data = load()
    rows = pending(data)
    decided = decisions(work, rules)
    old = data[data['已人工覆核'] == 'True'].drop_duplicates(KEY, keep='last')
    old = {tuple(k): c for k, c in zip(old[KEY].values.tolist(), old.Event_Code)}
    known = data[(data.Ticker != '') & (data.Company != '')].groupby('Company').Ticker.agg(lambda t: (t.mode()[0], (t == t.mode()[0]).mean(), len(t)))
    known = {c: t for c, (t, share, n) in known.items() if n >= 20 and share >= 0.95}
    clash = rows.duplicated(['_day', 'news_id'], keep=False)
    if clash.any():
        print('同日 news_id 重複，無法匯入，已略過', int(clash.sum()))
        rows = rows[~clash]
    table = []
    for r in rows.to_dict('records'):
        key, current = tuple(r[k] for k in KEY), r['Event_Code']
        company = ticker = ''
        if key in decided:
            code, company, ticker, note = decided[key]
        elif r['rule'] or r['llm']:
            raise SystemExit(f"有新的候選不在 candidates.csv，請重跑 prepare：{r['Title'][:60]}")
        elif rules.get(old.get(key), {}).get('Level') in LEVELS:
            code, note = old[key], '規則覆核｜沿用同題新聞先前覆核結果'
        else:
            code = ''
            note = '規則覆核｜已判定無關（NOT_RELEVANT）' if r['分類狀態'] == '無關新聞' else '規則覆核｜' + r['why']
        if code and not ticker and not r['Ticker']:
            ticker = known.get(company or r['Company'], '')
        target = code or 'NOT_RELEVANT'
        if target == current:
            action, new = '維持', ''
        else:
            action, new = ('修改', code) if code else ('排除', '')
        table.append([r['news_id'], r['_day'], r['人工版本'], action, new, current, r['Level'], r['Company'],
                      r['Title'] or r['Title_ZH'], company, ticker, note, reviewer, target])
    table.sort(key=lambda x: x[1])
    days = sorted({x[1] for x in table})
    print(pd.Series([x[3] for x in table]).value_counts().to_dict())
    groups, group = [], []
    for day in days:  # 整天不拆檔
        size = sum(x[1] == day for x in table)
        if group and sum(x[1] in group for x in table) + size > chunk:
            groups.append(group)
            group = []
        group.append(day)
    groups.append(group)
    for g in groups:
        part = [x for x in table if x[1] in g]
        book = openpyxl.Workbook(write_only=True)
        sheet = book.create_sheet('覆核')
        sheet.append(HEADER)
        for i, x in enumerate(part, 1):
            sheet.append([i, *[openpyxl.cell.cell.ILLEGAL_CHARACTERS_RE.sub('', str(v)) or None for v in x[:-1]]])
        name = f'review_inbox/review_{g[0]}_{g[-1]}_{len(part)}_已確認.xlsx'
        book.save(name)
        print(name)
    pd.DataFrame([[*x, rules[x[-1]]['Level']] for x in table if x[-1] != 'NOT_RELEVANT'],
                 columns=['news_id', '日期', '人工版本', '決定', '新代碼', '原代碼', '原Level', '公司', '標題', '更正公司',
                          '更正Ticker', '覆核註記', '覆核人', '事件代碼', 'Level']) \
        .to_csv(Path(work) / 'kept.csv', index=False, encoding='utf-8-sig')


DERIVED = ['13F 機構動向', 'Form4 內部人動向', '13F參考季度', '13F最近申報日', '13F資料狀態', 'Form4分析開始',
           'Form4分析結束', 'Form4資料狀態', '機構內部人來源版本', '機構內部人同步時間']


def changed_days():
    """工作目錄與 HEAD 不同的每日檔：(路徑, HEAD 版本, 目前版本)。"""
    names = subprocess.run(['git', 'diff', '--name-only', 'HEAD', '--', 'news_daily/*.csv'], capture_output=True, text=True, check=True).stdout.split()
    for name in names:
        yield name, csv_frame(subprocess.run(['git', 'show', 'HEAD:' + name], capture_output=True, check=True).stdout), csv_frame(Path(name).read_bytes())


def tidy():
    """匯入程式在有更正 Ticker 的日子會刷新整天的對照欄；只有 Ticker 真的改變的列才應更新。"""
    runs = read_json(LocalRepository('.').read('news_runs/index.json'), {'runs': []})['runs']
    for name, old, new in changed_days():
        same = new.Ticker.astype(str) == old.Ticker.astype(str)
        cols = [c for c in DERIVED if c in old]
        if (new.loc[same, cols].astype(str) != old.loc[same, cols].astype(str)).any(axis=None):
            new.loc[same, cols] = old.loc[same, cols]
            Path(name).write_bytes(new.to_csv(index=False).encode('utf-8-sig'))
            Path(name[:-4] + '.xlsx').write_bytes(excel_bytes(new, runs))
            print('已還原', name)


def check():
    altered = 0
    for _, old, new in changed_days():
        if list(old.news_id) != list(new.news_id):
            raise SystemExit('列數或順序改變，請停止並回報')
        done = old['已人工覆核'].astype(str) == 'True'
        altered += int((new.loc[done, list(old.columns)].astype(str) != old.loc[done].astype(str)).any(axis=1).sum())
    print('先前已覆核列被改動', altered, '（必須為 0）')
    d = load()
    done = d[d['已人工覆核'] == 'True']
    print('總筆數', len(d), '未覆核', len(d) - len(done), '狀態空白', int((done['分類狀態'] == '').sum()),
          '版本空白', int((done['人工版本'] == '').sum()), '代碼空白', int((done.Event_Code == '').sum()),
          '同一則新聞代碼不一致', int((done.groupby(['news_id', 'Title', 'Title_ZH']).Event_Code.nunique() > 1).sum()),
          '同題不同代碼', int((done.groupby(KEY).Event_Code.nunique() > 1).sum()))


if __name__ == '__main__':
    p = argparse.ArgumentParser()
    p.add_argument('step', choices=['prepare', 'build', 'tidy', 'check'])
    p.add_argument('--work', default='/tmp/offline_review')
    p.add_argument('--reviewer', default='RMSecfb')
    p.add_argument('--chunk', type=int, default=18000)
    a = p.parse_args()
    Path(a.work).mkdir(parents=True, exist_ok=True)
    prepare(a.work) if a.step == 'prepare' else build(a.work, a.reviewer, a.chunk) if a.step == 'build' else tidy() if a.step == 'tidy' else check()
