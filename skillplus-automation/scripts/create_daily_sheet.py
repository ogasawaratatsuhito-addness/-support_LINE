"""
日別シート完全作成スクリプト v6
userIdマスタを最優先ソースとして全データを統合する。
顧客DBのA列(userId)は不正確なため使わない。
"""
import os
import sys
import json
from datetime import datetime, timedelta

import gspread
from google.oauth2.service_account import Credentials

SPREADSHEET_ID = '1OHcwXSTrCrHknv1CB_yrxGdqhtAQGTtTCLKsmWvqDW8'
SCOPES = ['https://www.googleapis.com/auth/spreadsheets']
CREDS_PATH = os.path.join(os.path.dirname(__file__), '..', 'skill-plus-jsonキー.json')
if not os.path.exists(CREDS_PATH):
    CREDS_PATH = '/Users/tatsu828/Desktop/アドネス業務用/アドネス実務用フォルダ/解約率_低下施策/src/credentials.json'

DAILY_HEADER = [
    '担当者', '引き継ぎ', 'プロダクト', 'userId', '時間',
    '本名', 'LINE名', '問い合わせ', '意図/緊急度',
    'AI案', '返信入力', '済み', 'メモ'
]
STAFF_LIST = ['小笠原', '中嶋', '玉城', '高山', '原田', '土屋', '内田', '川口', '鞘野', '中野', '駒井']

D_STAFF, D_HANDOFF, D_PLAN, D_UID, D_TS = 0, 1, 2, 3, 4
D_NAME, D_LINE_NAME, D_MSG = 5, 6, 7
D_INTENT, D_AI, D_HUMAN = 8, 9, 10
D_REPLIED, D_NOTES = 11, 12

import sys as _sys
from datetime import datetime as _dt
TODAY_NAME = _sys.argv[1] if len(_sys.argv) > 1 and '/' in _sys.argv[1] else _dt.now().strftime('%Y/%m/%d')


def get_client():
    return gspread.authorize(
        Credentials.from_service_account_file(CREDS_PATH, scopes=SCOPES))


def pad(row):
    while len(row) < 13:
        row.append('')
    return row


def row_fingerprint(row):
    """行の一意性を決めるフィンガープリント（名前+タイムスタンプ+メッセージ全文）
    名前ベースで判定（userIdだとソースによって有無が異なり重複する）"""
    row = pad(row)
    ts = str(row[D_TS]).strip()
    name = str(row[D_NAME]).strip() or str(row[D_LINE_NAME]).strip()
    name = name.replace(' ', '').replace('　', '').replace('\t', '')
    msg = str(row[D_MSG]).strip()
    return f'{name}|{ts}|{msg}'


# ===================================================================
# Step 1: userIdマスタ + 顧客DBを読み込む
# ===================================================================
def load_master(ss):
    """userIdマスタから userId→{本名, LINE名, 登録ID, Lステップ} を構築"""
    master = {}
    unresolved = []
    try:
        ws = ss.worksheet('userIdマスタ')
        data = ws.get_all_values()
        for row in data[1:]:
            if len(row) < 7:
                continue
            uid = str(row[0]).strip()
            name = str(row[1]).strip()
            line_name = str(row[2]).strip()
            plan = str(row[3]).strip()
            reg_id = str(row[4]).strip()
            lstep = str(row[5]).strip()
            status = str(row[6]).strip()

            if uid:
                master[uid] = {
                    'name': name, 'lineName': line_name, 'plan': plan,
                    'reg': reg_id, 'lstep': lstep, 'status': status
                }
            if '未解決' in status or '要確認' in status:
                unresolved.append(f'{line_name or uid[:12]}({plan})')

        print(f'  userIdマスタ: {len(master)} 件')
        resolved = sum(1 for v in master.values() if '照合済み' in v['status'] or '手動確定' in v['status'])
        print(f'  照合済み: {resolved} / 未解決: {len(master) - resolved}')
    except Exception as e:
        print(f'  userIdマスタ: なし ({e})')

    return master, unresolved


def load_customer_db(ss):
    """顧客DBから補助情報を取得（A列のuserIdは使わない）"""
    name_to_reg = {}
    line_to_info = {}

    for plan, sheet_name in [('SPS','顧客DB_SPS'),('STD','顧客DB_STD'),
                              ('ELT','顧客DB_ELT'),('PRM','顧客DB_PRM')]:
        try:
            ws = ss.worksheet(sheet_name)
            data = ws.get_all_values()
            for row in data[1:]:
                if len(row) < 5:
                    continue
                reg = str(row[1]).strip()    # B列=登録ID（正しい）
                name = str(row[3]).strip()   # D列=顧客名（正しい）
                ln = str(row[4]).strip()     # E列=LINE名
                if name and reg:
                    name_to_reg[f'{name}|{plan}'] = reg
                    name_to_reg[name] = reg
                if ln:
                    line_to_info[ln] = {'name': name, 'reg': reg, 'plan': plan}
            print(f'  {sheet_name}: {len(data)-1} 件')
        except Exception as e:
            print(f'  {sheet_name}: エラー ({e})')

    print(f'  顧客DB補助: {len(name_to_reg)} 件')
    return name_to_reg, line_to_info


# ===================================================================
# Step 2: 生Webhookログから userId を確実に取得する
# ===================================================================
def load_webhook_uid_map(ss):
    """生Webhookログから タイムスタンプ付近のuserId を取得"""
    uid_by_name_ts = {}
    try:
        ws = ss.worksheet('生Webhookログ')
        last = ws.row_count
        if ws.get_all_values().__len__() <= 1:
            return uid_by_name_ts
        data = ws.get_all_values()
        for row in data[1:]:
            if len(row) < 7:
                continue
            ts = str(row[0]).strip()
            body = str(row[4])
            uid = str(row[5]).strip()
            plan = str(row[6]).strip()
            if not uid or not uid.startswith('U'):
                continue
            try:
                parsed = json.loads(body)
                events = parsed.get('events', [parsed])
                for ev in events:
                    if not isinstance(ev, dict):
                        continue
                    src = ev.get('source', {})
                    ev_uid = src.get('userId', '')
                    if ev_uid:
                        msg_obj = ev.get('message', {})
                        text = msg_obj.get('text', '') if msg_obj else ''
                        if text:
                            uid_by_name_ts[f'{ev_uid}|{text[:30]}'] = ev_uid
            except Exception:
                pass
            uid_by_name_ts[uid] = uid
        print(f'  生Webhookログ: {len(data)-1} 行スキャン')
    except Exception as e:
        print(f'  生Webhookログ: スキップ ({e})')
    return uid_by_name_ts


# ===================================================================
# Step 3: データソースから行を収集
# ===================================================================
def read_daily_sheet(ss, sheet_name, repair_checks=False):
    """日別シートの全行を読み込む
    repair_checks=True の場合、バグで汚染されたチェック状態を返信内容から復元"""
    try:
        ws = ss.worksheet(sheet_name)
        data = ws.get_all_values()
        if len(data) <= 1:
            return []
        rows = []
        for row in data[1:]:
            row = pad(row)
            if not str(row[D_MSG]).strip():
                continue
            lstep = str(row[D_LSTEP]).strip()
            if lstep and not lstep.startswith('http'):
                row[D_LSTEP] = ''

            if repair_checks:
                has_human = bool(str(row[D_HUMAN]).strip())
                has_ai = bool(str(row[D_AI]).strip())
                if not has_human and not has_ai:
                    row[D_REPLIED] = False
                elif has_ai and not has_human:
                    row[D_REPLIED] = False

            rows.append(row)
        return rows
    except gspread.exceptions.WorksheetNotFound:
        return []


def read_support_today(ss, today_name):
    """サポート対応シートから当日分を読み込む"""
    try:
        ws = ss.worksheet('サポート対応')
        data = ws.get_all_values()
        if len(data) <= 1:
            return []

        today_slash = today_name
        today_dash = today_name.replace('/', '-')

        rows = []
        for row in data[1:]:
            if len(row) < 12:
                continue
            ts = str(row[1]).strip()
            if not (ts.startswith(today_slash) or ts.startswith(today_dash)):
                continue
            uid = str(row[12]).strip() if len(row) > 12 else ''

            intent = str(row[5]).strip()
            urg = str(row[7]).strip() if len(row) > 7 else ''
            action = str(row[8]).strip() if len(row) > 8 else ''
            intent_display = intent
            if urg == '高':
                intent_display = f'🔴 {intent}'
            if action:
                intent_display += f'\n→ {action}'

            daily_row = pad([
                '', '', str(row[0]).strip(), uid, ts,
                str(row[2]).strip(), str(row[3]).strip(), '',
                str(row[4]).strip(), intent_display,
                str(row[6]).strip() if len(row) > 6 else '', '',
                False, False, str(row[11]).strip() if len(row) > 11 else ''
            ])
            rows.append(daily_row)
        return rows
    except Exception as e:
        print(f'  サポート対応シート: エラー ({e})')
        return []


def read_unreplied_from_past(ss, today_name, days=3):
    """過去N日の日別シートから未返信行を収集"""
    rows = []
    now = datetime.now()
    for d in range(1, days + 1):
        dt = now - timedelta(days=d)
        name = dt.strftime('%Y/%m/%d')
        if name == today_name:
            continue
        sheet_rows = read_daily_sheet(ss, name)
        if not sheet_rows:
            print(f'  {name}: なし')
            continue
        unreplied = []
        for row in sheet_rows:
            if str(row[D_REPLIED]).upper() == 'TRUE':
                continue
            orig = str(row[D_NOTES]).strip()
            row[D_NOTES] = f'[引継] {orig}' if orig and '[引継]' not in orig else (orig or '[引継]')
            row[D_REPLIED] = False
            unreplied.append(row)
        print(f'  {name}: 未返信 {len(unreplied)} 件')
        rows.extend(unreplied)
    return rows


# ===================================================================
# Step 4: マスタ優先で本名・LINE名・Lステップリンクを設定
# ===================================================================
def enrich_all(rows, master, name_to_reg, line_to_info):
    """userIdマスタを最優先にして全行の情報を補完
    - マスタで本名が解決できない場合 → 本名に '⚠要確認' を表示
    - userIdがない行 → LINE名でマスタを逆引きしてuserIdを補完
    """
    master_hit = 0
    db_hit = 0
    unresolved = 0

    # LINE名→userId の逆引き辞書を構築
    line_to_uid = {}
    for uid, m in master.items():
        if m['lineName']:
            line_to_uid[m['lineName']] = uid
            line_to_uid[m['lineName'].lower()] = uid

    for row in rows:
        uid = str(row[D_UID]).strip()
        cur_name = str(row[D_NAME]).strip()
        cur_line = str(row[D_LINE_NAME]).strip()

        # userIdがない行 → LINE名からマスタ逆引き
        if (not uid or not uid.startswith('U')) and cur_line:
            found_uid = line_to_uid.get(cur_line) or line_to_uid.get(cur_line.lower())
            if found_uid:
                uid = found_uid
                row[D_UID] = uid
        if (not uid or not uid.startswith('U')) and cur_name:
            found_uid = line_to_uid.get(cur_name) or line_to_uid.get(cur_name.lower())
            if found_uid:
                uid = found_uid
                row[D_UID] = uid

        if not uid or not uid.startswith('U'):
            if cur_name and cur_name != cur_line:
                pass
            else:
                row[D_NAME] = f'⚠要確認({cur_line or "不明"})'
                unresolved += 1
            continue

        # ① マスタから解決（最優先）
        if uid in master:
            m = master[uid]
            if m['plan']:
                row[D_PLAN] = m['plan']
            if m['name']:
                row[D_NAME] = m['name']
                if m['lineName']:
                    row[D_LINE_NAME] = m['lineName']
                elif not cur_line:
                    row[D_LINE_NAME] = cur_name
            elif '未解決' in m.get('status', ''):
                row[D_NAME] = f'⚠要確認({m["lineName"] or cur_line})'
                if not cur_line and m['lineName']:
                    row[D_LINE_NAME] = m['lineName']
                unresolved += 1
            else:
                if m['lineName']:
                    row[D_LINE_NAME] = m['lineName']
            if m['lstep']:
                row[D_LSTEP] = m['lstep']
            elif m['reg']:
                row[D_LSTEP] = f"https://manager.linestep.net/line/visual?member={m['reg']}"
            master_hit += 1
            continue

        # ② マスタにないuserIdは顧客DB補助
        name = str(row[D_NAME]).strip()
        ln = str(row[D_LINE_NAME]).strip()
        reg = name_to_reg.get(name, '') or name_to_reg.get(ln, '')
        if not reg and ln in line_to_info:
            info = line_to_info[ln]
            reg = info['reg']
            if not name or name == ln:
                row[D_NAME] = info['name']
        if reg:
            row[D_LSTEP] = f'https://manager.linestep.net/line/visual?member={reg}'
            db_hit += 1

    # 同一userIdの情報を全行に伝播
    uid_info = {}
    for row in rows:
        uid = str(row[D_UID]).strip()
        if uid and uid.startswith('U'):
            name = str(row[D_NAME]).strip()
            ln = str(row[D_LINE_NAME]).strip()
            lstep = str(row[D_LSTEP]).strip()
            if name and '⚠' not in name:
                uid_info[uid] = {'name': name, 'line': ln, 'lstep': lstep}

    for row in rows:
        uid = str(row[D_UID]).strip()
        if uid in uid_info:
            info = uid_info[uid]
            cur_name = str(row[D_NAME]).strip()
            if (not cur_name or '⚠' in cur_name) and info['name']:
                row[D_NAME] = info['name']
            if not str(row[D_LINE_NAME]).strip() and info['line']:
                row[D_LINE_NAME] = info['line']
            if not str(row[D_LSTEP]).startswith('http') and info['lstep']:
                row[D_LSTEP] = info['lstep']

    uid_count = sum(1 for r in rows if str(r[D_UID]).strip().startswith('U'))
    link_count = sum(1 for r in rows if str(r[D_LSTEP]).strip().startswith('http'))
    print(f'  マスタ解決: {master_hit} / 顧客DB補助: {db_hit} / ⚠要確認: {unresolved}')
    print(f'  userId: {uid_count}/{len(rows)} 件')
    print(f'  Lステップリンク: {link_count}/{len(rows)} 件')


# ===================================================================
# Step 5: 重複排除
# ===================================================================
def merge_unique(existing, carry, support):
    """既存シート優先で統合。完全一致（userId+時刻+メッセージ全文）のみ重複"""
    seen = set()
    result = []
    stats = {'既存': 0, '引継': 0, 'サポート': 0, '除外': 0}

    for label, rows in [('既存', existing), ('引継', carry), ('サポート', support)]:
        for row in rows:
            fp = row_fingerprint(row)
            if fp in seen:
                stats['除外'] += 1
                continue
            seen.add(fp)
            result.append(row)
            stats[label] += 1

    print(f'  採用: 既存{stats["既存"]} + 引継{stats["引継"]} + サポート{stats["サポート"]} = {len(result)}')
    if stats['除外']:
        print(f'  重複除外: {stats["除外"]} 件')
    return result


# ===================================================================
# Step 6: ソート
# ===================================================================
def sort_rows(rows):
    carry, today = [], []
    for row in rows:
        if '[引継]' in str(row[D_NOTES]) or '前日引継' in str(row[D_NOTES]):
            carry.append(row)
        else:
            today.append(row)

    def ts_key(row):
        ts = str(row[D_TS]).strip()
        for fmt in ['%Y/%m/%d %H:%M:%S', '%Y-%m-%d %H:%M:%S', '%Y/%m/%d %H:%M']:
            try:
                return datetime.strptime(ts, fmt)
            except ValueError:
                continue
        return datetime.max

    carry.sort(key=ts_key)
    today.sort(key=ts_key)
    return carry + today


# ===================================================================
# Step 7: シート書き込みと書式設定
# ===================================================================
def _to_bool(val):
    if isinstance(val, bool):
        return val
    if isinstance(val, str):
        return val.strip().upper() == 'TRUE'
    return bool(val)


def write_sheet(ss, ws, rows):
    for row in rows:
        row[D_REPLIED] = _to_bool(row[D_REPLIED])

    ws.update(range_name='A1', values=[DAILY_HEADER], value_input_option='USER_ENTERED')
    ws.format('A1:M1', {
        'textFormat': {'bold': True, 'foregroundColorStyle': {'rgbColor': {'red': 1, 'green': 1, 'blue': 1}}},
        'backgroundColor': {'red': 0.1, 'green': 0.14, 'blue': 0.49}
    })
    ws.freeze(rows=1)
    if rows:
        ws.update(range_name='A2', values=rows, value_input_option='USER_ENTERED')


def apply_all_formatting(ss, ws, rows):
    sid = ws.id
    n = len(rows)
    if n == 0:
        return

    col_w = {0:70,1:70,2:35,3:10,4:65,5:85,6:85,7:250,8:110,9:250,10:250,11:45,12:100}
    reqs = []
    for c, w in col_w.items():
        reqs.append({'updateDimensionProperties': {
            'range': {'sheetId': sid, 'dimension': 'COLUMNS', 'startIndex': c, 'endIndex': c+1},
            'properties': {'pixelSize': w}, 'fields': 'pixelSize'}})

    reqs.append({'updateDimensionProperties': {
        'range': {'sheetId': sid, 'dimension': 'COLUMNS', 'startIndex': 3, 'endIndex': 4},
        'properties': {'hiddenByUser': True}, 'fields': 'hiddenByUser'}})

    reqs.append({'updateDimensionProperties': {
        'range': {'sheetId': sid, 'dimension': 'ROWS', 'startIndex': 1, 'endIndex': 1+n},
        'properties': {'pixelSize': 72}, 'fields': 'pixelSize'}})

    for col in [12, 13]:
        reqs.append({'setDataValidation': {
            'range': {'sheetId': sid, 'startRowIndex': 1, 'endRowIndex': 1+n,
                      'startColumnIndex': col, 'endColumnIndex': col+1},
            'rule': {'condition': {'type': 'BOOLEAN'}, 'showCustomUi': True}}})

    for col in [0, 1]:
        reqs.append({'setDataValidation': {
            'range': {'sheetId': sid, 'startRowIndex': 1, 'endRowIndex': 1+max(n, 100),
                      'startColumnIndex': col, 'endColumnIndex': col+1},
            'rule': {'condition': {'type': 'ONE_OF_LIST',
                     'values': [{'userEnteredValue': s} for s in STAFF_LIST]},
                     'showCustomUi': True, 'strict': False}}})

    reqs.append({'repeatCell': {
        'range': {'sheetId': sid, 'startRowIndex': 1, 'endRowIndex': 1+n,
                  'startColumnIndex': 8, 'endColumnIndex': 12},
        'cell': {'userEnteredFormat': {'wrapStrategy': 'CLIP'}},
        'fields': 'userEnteredFormat.wrapStrategy'}})

    reqs.append({'addConditionalFormatRule': {'rule': {
        'ranges': [{'sheetId': sid, 'startRowIndex': 1, 'endRowIndex': 1+max(n,500),
                    'startColumnIndex': 0, 'endColumnIndex': 13}],
        'booleanRule': {
            'condition': {'type': 'CUSTOM_FORMULA', 'values': [{'userEnteredValue': '=$N2=TRUE'}]},
            'format': {'backgroundColor': {'red': 0.9, 'green': 0.9, 'blue': 0.9},
                       'textFormat': {'foregroundColorStyle': {'rgbColor': {'red':0.6,'green':0.6,'blue':0.6}}}}}},
        'index': 0}})

    reqs.append({'updateSheetProperties': {
        'properties': {'sheetId': sid, 'tabColorStyle': {'rgbColor': {'red':0.26,'green':0.52,'blue':0.96}}},
        'fields': 'tabColorStyle'}})

    plan_colors = {'PRM':{'red':1,'green':0.88,'blue':0.7},'STD':{'red':0.73,'green':0.87,'blue':0.98},
                   'ELT':{'red':0.78,'green':0.9,'blue':0.79},'SPS':{'red':1,'green':0.8,'blue':0.82}}
    for i, row in enumerate(rows):
        p = str(row[D_PLAN]).strip().upper()
        if p in plan_colors:
            reqs.append({'repeatCell': {
                'range': {'sheetId': sid, 'startRowIndex': i+1, 'endRowIndex': i+2,
                          'startColumnIndex': 2, 'endColumnIndex': 3},
                'cell': {'userEnteredFormat': {'backgroundColor': plan_colors[p], 'textFormat': {'bold': True}}},
                'fields': 'userEnteredFormat.backgroundColor,userEnteredFormat.textFormat.bold'}})

    for i, row in enumerate(rows):
        url = str(row[D_LSTEP]).strip()
        if url and url.startswith('http'):
            reqs.append({'updateCells': {
                'rows': [{'values': [{'userEnteredValue': {'stringValue': 'トーク'},
                    'textFormatRuns': [{'startIndex': 0, 'format': {
                        'link': {'uri': url},
                        'foregroundColorStyle': {'rgbColor': {'red':0.067,'green':0.333,'blue':0.8}}}}]}]}],
                'fields': 'userEnteredValue,textFormatRuns',
                'range': {'sheetId': sid, 'startRowIndex': i+1, 'endRowIndex': i+2,
                          'startColumnIndex': 7, 'endColumnIndex': 8}}})

    for i in range(0, len(reqs), 100):
        ss.batch_update({'requests': reqs[i:i+100]})


# ===================================================================
# メイン
# ===================================================================
def main():
    print(f'=== 日別シート完全作成 v6: {TODAY_NAME} ===')
    client = get_client()
    ss = client.open_by_key(SPREADSHEET_ID)
    print(f'接続OK: {ss.title}\n')

    print('--- 1. userIdマスタ ---')
    master, unresolved = load_master(ss)

    print('\n--- 2. 顧客DB（補助） ---')
    name_to_reg, line_to_info = load_customer_db(ss)

    print('\n--- 3. 過去の未返信 ---')
    carry = read_unreplied_from_past(ss, TODAY_NAME, days=3)

    fresh = '--fresh' in sys.argv
    print('\n--- 4. 既存の当日シート ---')
    if fresh:
        existing = []
        print('  --fresh: 既存シートを無視してクリーン再構築')
    else:
        existing = read_daily_sheet(ss, TODAY_NAME)
        print(f'  {len(existing)} 件')

    print('\n--- 5. サポート対応シート（当日分） ---')
    support = read_support_today(ss, TODAY_NAME)
    print(f'  {len(support)} 件')

    print('\n--- 6. 全ソースの名前を統一（enrich） ---')
    enrich_all(existing, master, name_to_reg, line_to_info)
    enrich_all(carry, master, name_to_reg, line_to_info)
    enrich_all(support, master, name_to_reg, line_to_info)

    print('\n--- 7. 統合・重複除外 ---')
    merged = merge_unique(existing, carry, support)

    print('\n--- 8. ソート ---')
    sorted_rows = sort_rows(merged)
    c = sum(1 for r in sorted_rows if '[引継]' in str(r[D_NOTES]))
    print(f'  引継{c} + 当日{len(sorted_rows)-c} = {len(sorted_rows)} 件')

    print('\n--- 9. シート作成 ---')
    try:
        old = ss.worksheet(TODAY_NAME)
        ss.del_worksheet(old)
        print('  既存シート削除')
    except gspread.exceptions.WorksheetNotFound:
        pass

    ws = ss.add_worksheet(title=TODAY_NAME, rows=max(len(sorted_rows)+10, 500), cols=13)
    write_sheet(ss, ws, sorted_rows)
    print(f'  {len(sorted_rows)} 件書き込み完了')

    print('\n--- 10. 書式設定 ---')
    apply_all_formatting(ss, ws, sorted_rows)
    print('  完了')

    # 未解決ユーザーがいれば通知
    if unresolved:
        print(f'\n⚠ マスタ未解決 {len(unresolved)} 件 → 「マスタ要確認」シートを確認してください')

    print(f'\n=== 完了: {TODAY_NAME} ({len(sorted_rows)} 件) ===')


if __name__ == '__main__':
    main()
