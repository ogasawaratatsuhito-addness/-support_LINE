"""
userId→本名マスタ構築スクリプト

生Webhookログ + 日別シートから userId+LINE名+プラン を収集し、
情報集約シート（全入金合算シート）の本名・顧客DBの登録IDと照合して
マスタ（userIdマスタ）を構築する。

同名LINE名の処理:
  - 一意のLINE名 → 自動でマスタ登録
  - 同一LINE名 + 異なるプラン → プランで自動振り分け
  - 同一LINE名 + 同一プラン → 「マスタ要確認」シートに出力
"""
import os
import re
import json
import time
from datetime import datetime, timedelta
from collections import defaultdict

import gspread
from google.oauth2.service_account import Credentials


def _retry(fn, max_retries=3, base_wait=60):
    """API rate limit (429) 対応リトライラッパー"""
    for attempt in range(max_retries + 1):
        try:
            return fn()
        except gspread.exceptions.APIError as e:
            if e.response.status_code == 429 and attempt < max_retries:
                wait = base_wait * (attempt + 1)
                print(f'    ⏳ API制限 → {wait}秒待機してリトライ ({attempt+1}/{max_retries})')
                time.sleep(wait)
            else:
                raise

# ── 定数 ──
SUPPORT_SS_ID = '1OHcwXSTrCrHknv1CB_yrxGdqhtAQGTtTCLKsmWvqDW8'
AGGREGATION_SS_ID = '1VXyz4GEDfrFQPmZFR31Hdyv5YiHXE2jAjKOYn4PkbdQ'
SCOPES = ['https://www.googleapis.com/auth/spreadsheets']
CREDS_PATH = os.path.join(os.path.dirname(__file__), '..', 'skill-plus-jsonキー.json')

MASTER_SHEET_NAME = 'userIdマスタ'
CONFIRM_SHEET_NAME = 'マスタ要確認'
MASTER_HEADER = [
    'userId', '本名', 'LINE名', 'プラン', '登録ID',
    'Lステップリンク', 'ステータス', '契約日', '最終問い合わせ日'
]

AGG_LINE_COL = 72       # BU列 (0-indexed)
AGG_NAME_COL = 1        # B列
AGG_CONTRACT_COL = 4    # E列

DAILY_SCAN_DAYS = 30


def _norm(name):
    """名前の正規化: 全角/半角スペース・タブを除去して比較可能にする"""
    return name.replace(' ', '').replace('　', '').replace('\t', '').strip()


_EMOJI_RE = re.compile(
    '[\U00010000-\U0010ffff]'   # 補助面（大半の絵文字）
    '|[\u2600-\u27BF]'          # Misc Symbols
    '|[\uFE00-\uFE0F]'          # Variation Selectors
    '|[\u200D]'                  # ZWJ
    '|[\u20E3]'                  # Enclosing Keycap
    '|[\uE000-\uF8FF]',         # Private Use Area
    re.UNICODE)


def _strip_emoji(text):
    """絵文字・文字化けを除去して照合用文字列を作る
    例: 'Hide.S🐉' → 'Hide.S'
        'Hide.S?'  → 'Hide.S'
        '🐼MI🐈'  → 'MI'
    """
    cleaned = _EMOJI_RE.sub('', text)
    cleaned = cleaned.rstrip('?？')
    cleaned = cleaned.strip()
    return cleaned


def get_client():
    return gspread.authorize(
        Credentials.from_service_account_file(CREDS_PATH, scopes=SCOPES))


# ===================================================================
# Step 1: userId + LINE名 + プラン を収集
# ===================================================================
def collect_uid_line_plan(ss):
    """生Webhookログ + 日別シートから userId+LINE名+プラン+本名 を収集"""
    uid_map = {}

    # ── 1a: 生Webhookログ ──
    print('  [生Webhookログ]')
    try:
        ws = ss.worksheet('生Webhookログ')
        data = ws.get_all_values()
        wh_count = 0
        for row in data[1:]:
            if len(row) < 7:
                continue
            ts = str(row[0]).strip()
            uid = str(row[5]).strip()
            plan = str(row[6]).strip().upper()
            line_name = str(row[7]).strip() if len(row) > 7 else ''

            if not uid or not uid.startswith('U'):
                continue

            # H列が空 → POSTボディからdisplayName抽出を試行
            if not line_name:
                body = str(row[4])
                try:
                    parsed = json.loads(body)
                    for ev in parsed.get('events', [parsed]):
                        if isinstance(ev, dict):
                            dn = ev.get('source', {}).get('displayName', '')
                            if dn:
                                line_name = dn
                                break
                except Exception:
                    pass

            _merge_uid(uid_map, uid, line_name, plan, ts, is_webhook=True)
            wh_count += 1
        print(f'    {wh_count} 件 → ユニーク userId: {len(uid_map)}')
    except Exception as e:
        print(f'    エラー: {e}')

    # ── 1b: 日別シート（過去N日分）→ LINE名 + 本名(F列)も収集 ──
    print(f'  [日別シート（過去{DAILY_SCAN_DAYS}日）]')
    now = datetime.now()
    daily_hit = 0
    name_from_daily = 0
    for d in range(0, DAILY_SCAN_DAYS):
        dt = now - timedelta(days=d)
        sheet_name = dt.strftime('%Y/%m/%d')
        try:
            ws = ss.worksheet(sheet_name)
            data = ws.get_all_values()
            for row in data[1:]:
                if len(row) < 7:
                    continue
                uid = str(row[3]).strip()        # D列
                real_name = str(row[5]).strip()  # F列 = 本名
                line_name = str(row[6]).strip()  # G列 = LINE名
                plan = str(row[2]).strip().upper()  # C列
                ts = str(row[4]).strip()         # E列

                if not uid or not uid.startswith('U'):
                    continue

                # 本名がLINE名と同一 → GASが解決できず echo しただけなので無視
                valid_name = ''
                if (real_name and real_name != uid
                        and not real_name.startswith('U')
                        and real_name != line_name):
                    valid_name = real_name

                _merge_uid(uid_map, uid, line_name, plan, ts, valid_name)
                daily_hit += 1
                if valid_name:
                    name_from_daily += 1
        except gspread.exceptions.WorksheetNotFound:
            continue
        except Exception as e:
            print(f'    {sheet_name}: エラー ({e})')

    print(f'    日別シートから {daily_hit} 件追加 → 合計 userId: {len(uid_map)}')
    print(f'    本名を直接取得: {name_from_daily} 件')
    return uid_map


def _merge_uid(uid_map, uid, line_name, plan, ts, real_name='', is_webhook=False):
    """uid_mapにデータをマージする。
    is_webhook=True: 生Webhookログ由来（プランが確定情報）
    is_webhook=False: 日別シート由来（プランは参考値、webhook_planを上書きしない）"""
    if uid not in uid_map:
        uid_map[uid] = {
            'line_names': set(), 'plans': set(), 'last_ts': '',
            'known_names': set(), 'webhook_plan': '', 'webhook_ts': ''
        }
    if line_name:
        uid_map[uid]['line_names'].add(line_name)
    if plan:
        uid_map[uid]['plans'].add(plan)
    if ts and ts > uid_map[uid]['last_ts']:
        uid_map[uid]['last_ts'] = ts
    # webhook_plan は生Webhookログからのみ更新（確定情報）
    if is_webhook and plan and ts and ts > uid_map[uid]['webhook_ts']:
        uid_map[uid]['webhook_plan'] = plan
        uid_map[uid]['webhook_ts'] = ts
    if real_name and real_name != uid and not real_name.startswith('U'):
        uid_map[uid]['known_names'].add(real_name)


# ===================================================================
# Step 2: 情報集約シート → LINE名→本名
# ===================================================================
def load_aggregation_name_map(client):
    """全入金合算シート（成約のみ）から LINE名→本名候補 を構築"""
    print('  [情報集約シート → 全入金合算シート]')
    agg_ss = client.open_by_key(AGGREGATION_SS_ID)
    ws = agg_ss.worksheet('全入金合算シート')
    header = ws.row_values(1)
    data = ws.get_all_values()

    # ヘッダーから結果列・ステータス列を検出
    result_col = _find_col(header, ['結果', '成約結果', '判定'])
    status_col = _find_col(header, ['対応マーク', 'タグ', 'ステータス'])
    line_col = _find_col(header, ['LINE名', 'LINE表示名', 'line名'])
    if line_col is None:
        line_col = AGG_LINE_COL

    print(f'    本名列: {AGG_NAME_COL+1}(B), LINE名列: {line_col+1}, '
          f'契約日列: {AGG_CONTRACT_COL+1}(E), '
          f'結果列: {result_col+1 if result_col is not None else "未検出"}')

    candidates_by_line = defaultdict(list)
    skip_no_result = 0

    for row in data[1:]:
        if len(row) <= max(AGG_NAME_COL, line_col):
            continue

        if result_col is not None and len(row) > result_col:
            result = str(row[result_col]).strip()
            if result != '成約':
                skip_no_result += 1
                continue

        real_name = str(row[AGG_NAME_COL]).strip()
        line_name = str(row[line_col]).strip()
        contract_date = str(row[AGG_CONTRACT_COL]).strip() if len(row) > AGG_CONTRACT_COL else ''

        status = '現受講生'
        if status_col is not None and len(row) > status_col:
            tag = str(row[status_col]).strip()
            if '退会' in tag:
                status = '退会'

        if not line_name or not real_name:
            continue

        candidates_by_line[line_name].append({
            'name': real_name, 'date': contract_date, 'status': status
        })

    # 一意 vs 重複（本名が異なるもの）に振り分け
    # スペース違いの同一人物を統合（「田中 千春」と「田中千春」は同一）
    unique = {}
    duplicates = {}
    for ln, cands in candidates_by_line.items():
        distinct_normed = list({_norm(c['name']) for c in cands})
        if len(distinct_normed) == 1:
            best = max(cands, key=lambda c: len(c.get('date', '')))
            unique[ln] = best
        else:
            deduped = []
            seen_normed = set()
            for c in cands:
                normed = _norm(c['name'])
                if normed not in seen_normed:
                    seen_normed.add(normed)
                    deduped.append(c)
            duplicates[ln] = deduped

    # 絵文字除去版の辞書を構築（文字化け対策）
    stripped_unique = {}
    for ln, entry in unique.items():
        key = _strip_emoji(ln)
        if key and key not in stripped_unique:
            stripped_unique[key] = entry

    print(f'    成約以外スキップ: {skip_no_result} 件')
    print(f'    一意のLINE名→本名: {len(unique)} 件')
    print(f'    絵文字除去版: {len(stripped_unique)} 件')
    if duplicates:
        print(f'    同名LINE名（複数本名）: {len(duplicates)} 件')
        for ln, cands in list(duplicates.items())[:10]:
            names = [c['name'] for c in cands]
            print(f'      "{ln}" → {", ".join(names)}')

    return unique, duplicates, stripped_unique


def _find_col(header, keywords):
    for i, h in enumerate(header):
        h_str = str(h).strip()
        for kw in keywords:
            if kw == h_str or kw in h_str:
                return i
    return None


# ===================================================================
# Step 3: 顧客DB → 本名→登録ID
# ===================================================================
def load_customer_db(ss):
    """顧客DBから 本名→登録ID, LINE名→[DB情報] を構築
    ※ A列(userId) は不正確なので使わない"""
    print('  [顧客DB]')
    name_plan_to_reg = {}
    line_to_db = defaultdict(list)

    for plan, sheet_name in [('SPS', '顧客DB_SPS'), ('STD', '顧客DB_STD'),
                              ('ELT', '顧客DB_ELT'), ('PRM', '顧客DB_PRM')]:
        try:
            ws = ss.worksheet(sheet_name)
            data = ws.get_all_values()
            for row in data[1:]:
                if len(row) < 5:
                    continue
                reg_id = str(row[1]).strip()    # B列=登録ID
                name = str(row[3]).strip()       # D列=顧客名
                line_name = str(row[4]).strip()  # E列=LINE名

                if not name:
                    continue

                entry = {'name': name, 'reg': reg_id, 'plan': plan, 'line_name': line_name}
                name_plan_to_reg[f'{name}|{plan}'] = entry
                name_plan_to_reg[f'{_norm(name)}|{plan}'] = entry
                if name not in name_plan_to_reg:
                    name_plan_to_reg[name] = entry
                normed = _norm(name)
                if normed not in name_plan_to_reg:
                    name_plan_to_reg[normed] = entry

                if line_name:
                    line_to_db[line_name].append(entry)

            print(f'    {sheet_name}: {len(data)-1} 件')
        except Exception as e:
            print(f'    {sheet_name}: エラー ({e})')

    print(f'    本名|プラン→登録ID: {len(name_plan_to_reg)} 件')
    return name_plan_to_reg, line_to_db


# ===================================================================
# Step 4: マスタ構築（照合ロジック）
# ===================================================================
def build_master(uid_map, unique_names, dup_names, name_plan_to_reg, line_to_db,
                 manual_overrides=None, stripped_unique=None):
    """全データを統合してマスタを構築"""
    manual_overrides = manual_overrides or {}
    master = []
    need_confirm = []
    stats = {'agg': 0, 'daily': 0, 'db': 0, 'manual': 0}

    for uid, info in sorted(uid_map.items()):
        line_names = sorted(info['line_names'])
        plans = sorted(info['plans'])
        last_ts = info['last_ts']
        known_names = sorted(info.get('known_names', set()))

        primary_line = line_names[-1] if line_names else ''
        # Webhookのプラン = どのサポートLINEから来たかの確定情報 → 最優先
        primary_plan = info.get('webhook_plan', '') or (plans[0] if plans else '')

        # ⓪ 手動確定データがあれば最優先
        if uid in manual_overrides:
            real_name = manual_overrides[uid]
            reg_id = _resolve_reg_id(real_name, primary_plan, name_plan_to_reg)
            if not reg_id and primary_line:
                reg_id = _resolve_reg_by_line(primary_line, primary_plan, line_to_db)
            lstep = f'https://manager.linestep.net/line/visual?member={reg_id}' if reg_id else ''
            resolve_status = '手動確定' if reg_id else '手動確定（登録IDなし）'
            master.append(_master_row(
                uid, real_name, primary_line, primary_plan, reg_id, lstep,
                resolve_status, '', last_ts))
            stats['manual'] += 1
            continue

        # ① LINE名→本名 照合（情報集約シート・顧客DB・絵文字除去版）
        real_name, contract_date, status = '', '', ''
        sent_to_confirm = False
        confirm_count_before = len(need_confirm)
        if primary_line:
            real_name, contract_date, status = _resolve_name(
                primary_line, primary_plan, unique_names, dup_names,
                name_plan_to_reg, line_to_db, uid, last_ts, need_confirm,
                stripped_unique)
            sent_to_confirm = len(need_confirm) > confirm_count_before
            if real_name:
                stats['agg'] += 1

        # ②③ は「要確認」に入っていない場合のみ実行
        # （同名候補がある→要確認 なのにフォールバックで別人にマッチするのを防止）
        if not real_name and not sent_to_confirm:
            # ② 日別シートの本名をフォールバック
            if known_names:
                distinct = list({_norm(n) for n in known_names})
                if len(distinct) == 1:
                    real_name = known_names[0]
                    stats['daily'] += 1

            # ③ 顧客DBのLINE名で追加検索（大文字小文字無視）
            if not real_name and primary_line:
                real_name = _fuzzy_line_search(primary_line, primary_plan, line_to_db)
                if real_name:
                    stats['db'] += 1

        # 本名→登録ID 照合
        reg_id = _resolve_reg_id(real_name, primary_plan, name_plan_to_reg)
        if not reg_id and primary_line:
            reg_id = _resolve_reg_by_line(primary_line, primary_plan, line_to_db)

        lstep = f'https://manager.linestep.net/line/visual?member={reg_id}' if reg_id else ''

        if not real_name and not primary_line:
            resolve_status = '未解決（LINE名なし）'
        elif not real_name:
            resolve_status = '未解決（本名不明）'
        elif not reg_id:
            resolve_status = '照合済み（登録IDなし）'
        else:
            resolve_status = '照合済み'

        if status == '退会':
            resolve_status += '・退会'

        master.append(_master_row(
            uid, real_name, primary_line, primary_plan, reg_id, lstep,
            resolve_status, contract_date, last_ts))

    print(f'  解決経路: 手動{stats["manual"]} + 情報集約{stats["agg"]} + 日別シート{stats["daily"]} + 顧客DB{stats["db"]}')
    return master, need_confirm


def _resolve_name(line_name, plan, unique_names, dup_names,
                  name_plan_to_reg, line_to_db, uid, last_ts, need_confirm,
                  stripped_unique=None):
    """LINE名から本名を解決する"""
    stripped_unique = stripped_unique or {}

    # 一意のLINE名 → 即決
    if line_name in unique_names:
        entry = unique_names[line_name]
        return entry['name'], entry.get('date', ''), entry.get('status', '')

    # 同名LINE名 → プラン＋顧客DBで振り分け
    if line_name in dup_names:
        candidates = dup_names[line_name]
        if plan:
            # ① 情報集約シートの候補をプランで絞り込み
            plan_matched = [c for c in candidates
                            if f"{c['name']}|{plan}" in name_plan_to_reg
                            or f"{_norm(c['name'])}|{plan}" in name_plan_to_reg]
            if len(plan_matched) == 1:
                return plan_matched[0]['name'], plan_matched[0].get('date', ''), plan_matched[0].get('status', '')

            # ② それでも複数 → 顧客DBでLINE名+プランで絞り込み
            db_matches = _search_db_by_line(line_name, plan, line_to_db)
            if db_matches:
                distinct = list({_norm(m['name']) for m in db_matches})
                if len(distinct) == 1:
                    return db_matches[0]['name'], '', ''

                # ③ 複数→アップセル済み（上位プランにもいる人）を除外
                active_only = _filter_upsold(db_matches, plan, line_to_db)
                if active_only:
                    active_distinct = list({_norm(m['name']) for m in active_only})
                    if len(active_distinct) == 1:
                        return active_only[0]['name'], '', ''

        need_confirm.append({
            'userId': uid, 'line_name': line_name, 'plan': plan,
            'candidates': candidates, 'last_contact': last_ts
        })
        return '', '', ''

    # 絵文字除去で再照合（"Hide.S🐉" vs "Hide.S?" のような文字化け対策）
    stripped = _strip_emoji(line_name)
    if stripped and stripped in stripped_unique:
        entry = stripped_unique[stripped]
        return entry['name'], entry.get('date', ''), entry.get('status', '')

    # 情報集約シートになし → 顧客DBのLINE名で検索（絵文字除去版も含む）
    db_match = _search_db_by_line(line_name, plan, line_to_db)
    if db_match:
        if len(db_match) == 1:
            return db_match[0]['name'], '', ''
        distinct = list({_norm(m['name']) for m in db_match})
        if len(distinct) == 1:
            return db_match[0]['name'], '', ''
        need_confirm.append({
            'userId': uid, 'line_name': line_name, 'plan': plan,
            'candidates': [{'name': m['name']} for m in db_match],
            'last_contact': last_ts
        })

    return '', '', ''


def _search_db_by_line(line_name, plan, line_to_db):
    """顧客DBから LINE名で検索
    planが指定されている場合はそのプランのDBのみ検索（Webhook確定情報）"""

    def _filter(entries):
        if plan:
            return [e for e in entries if e['plan'] == plan]
        return entries

    # 完全一致
    if line_name in line_to_db:
        filtered = _filter(line_to_db[line_name])
        if filtered:
            return filtered

    # 大文字小文字無視
    ln_lower = line_name.lower()
    for db_ln, entries in line_to_db.items():
        if db_ln.lower() == ln_lower:
            filtered = _filter(entries)
            if filtered:
                return filtered

    # 絵文字除去で再照合
    stripped = _strip_emoji(line_name)
    if not stripped or len(stripped) < 2:
        return []

    matches = []
    for db_ln, entries in line_to_db.items():
        if _strip_emoji(db_ln) == stripped:
            matches.extend(_filter(entries) if plan else entries)
    return matches


PLAN_HIERARCHY = {'SPS': 0, 'STD': 1, 'ELT': 2, 'PRM': 3}


def _filter_upsold(db_matches, current_plan, line_to_db):
    """同じLINE名の候補からアップセル済み（上位プランにもいる人）を除外
    例: STDで「naoko」が2人 → 渡邉直子はPRMにもいる(アップセル) → 竹末直子だけ残す"""
    current_rank = PLAN_HIERARCHY.get(current_plan, 0)
    active = []
    for m in db_matches:
        name_norm = _norm(m['name'])
        in_higher_plan = False
        for other_ln, entries in line_to_db.items():
            for e in entries:
                if (_norm(e['name']) == name_norm
                        and e['plan'] != current_plan
                        and PLAN_HIERARCHY.get(e['plan'], 0) > current_rank):
                    in_higher_plan = True
                    break
            if in_higher_plan:
                break
        if not in_higher_plan:
            active.append(m)
    return active


def _fuzzy_line_search(line_name, plan, line_to_db):
    """LINE名の大文字小文字・全角半角を無視して顧客DBを検索
    planが指定されている場合はそのプランのDBのみ"""
    ln_lower = line_name.lower()
    matches = []
    for db_ln, entries in line_to_db.items():
        if db_ln.lower() == ln_lower:
            if plan:
                matches.extend(e for e in entries if e['plan'] == plan)
            else:
                matches.extend(entries)

    if not matches:
        return ''
    distinct = list({_norm(m['name']) for m in matches})
    if len(distinct) == 1:
        return matches[0]['name']
    return ''


def _resolve_reg_by_line(line_name, plan, line_to_db):
    """LINE名から直接、顧客DBの登録IDを引く（本名経由しない）
    planが指定されている場合はそのプランのDBのみ"""
    ln_lower = line_name.lower()
    for db_ln, entries in line_to_db.items():
        if db_ln.lower() == ln_lower:
            if plan:
                for e in entries:
                    if e['plan'] == plan and e['reg']:
                        return e['reg']
            else:
                for e in entries:
                    if e['reg']:
                        return e['reg']
    return ''


def _resolve_reg_id(real_name, plan, name_plan_to_reg):
    """本名+プランから登録IDを取得（スペース違いも許容）"""
    if not real_name:
        return ''
    key = f'{real_name}|{plan}' if plan else real_name
    normed_key = f'{_norm(real_name)}|{plan}' if plan else _norm(real_name)
    entry = (name_plan_to_reg.get(key)
             or name_plan_to_reg.get(normed_key)
             or name_plan_to_reg.get(real_name)
             or name_plan_to_reg.get(_norm(real_name)))
    return entry['reg'] if entry else ''


def _master_row(uid, name, line_name, plan, reg_id, lstep, status, contract, last_ts):
    return [uid, name, line_name, plan,
            reg_id, lstep, status, contract, last_ts]


# ===================================================================
# Step 5: 手動確定データの読み込み
# ===================================================================
def load_manual_overrides(ss):
    """既存の「userIdマスタ」と「マスタ要確認」から手動で入力された本名を収集"""
    overrides = {}

    # ① userIdマスタの「手動確定」ステータスの行を保持
    try:
        ws = ss.worksheet(MASTER_SHEET_NAME)
        data = ws.get_all_values()
        for row in data[1:]:
            if len(row) < 7:
                continue
            uid = str(row[0]).strip()
            name = str(row[1]).strip()
            status = str(row[6]).strip()
            if uid and name and '手動確定' in status:
                overrides[uid] = name
    except gspread.exceptions.WorksheetNotFound:
        pass

    # ② マスタ要確認のF列「確定本名」を読み込み
    try:
        ws = ss.worksheet(CONFIRM_SHEET_NAME)
        data = ws.get_all_values()
        for row in data[1:]:
            if len(row) < 6:
                continue
            uid = str(row[0]).strip()
            confirmed = str(row[5]).strip()
            if uid and confirmed:
                overrides[uid] = confirmed
    except gspread.exceptions.WorksheetNotFound:
        pass

    if overrides:
        print(f'  手動確定データ: {len(overrides)} 件読み込み')
    return overrides


# ===================================================================
# Step 6: マスタをスプレッドシートに保存
# ===================================================================
def save_master(ss, master, need_confirm):
    """マスタ + 要確認リストをスプレッドシートに保存"""

    # ── マスタシート ──
    _recreate_sheet(ss, MASTER_SHEET_NAME, len(master) + 20, len(MASTER_HEADER))
    ws = ss.worksheet(MASTER_SHEET_NAME)

    ws.update(range_name='A1', values=[MASTER_HEADER], value_input_option='USER_ENTERED')
    ws.format('A1:I1', {
        'textFormat': {'bold': True,
                       'foregroundColorStyle': {'rgbColor': {'red': 1, 'green': 1, 'blue': 1}}},
        'backgroundColor': {'red': 0.1, 'green': 0.14, 'blue': 0.49}
    })
    ws.freeze(rows=1)

    if master:
        ws.update(range_name='A2', values=master, value_input_option='USER_ENTERED')

    _apply_master_formatting(ss, ws, master)
    print(f'  「{MASTER_SHEET_NAME}」: {len(master)} 件保存')

    print('  ⏳ API制限回避のため60秒待機...')
    time.sleep(60)

    # ── 要確認シート（確定本名列付き） ──
    confirm_header = ['userId', 'LINE名', 'プラン', '候補本名（複数）', '最終問い合わせ日', '★確定本名（ここに入力）']

    # 既存の確定本名を保持するために読み込む
    prev_confirmed = {}
    try:
        old_ws = _retry(lambda: ss.worksheet(CONFIRM_SHEET_NAME))
        old_data = _retry(lambda: old_ws.get_all_values())
        for row in old_data[1:]:
            if len(row) >= 6 and str(row[5]).strip():
                prev_confirmed[str(row[0]).strip()] = str(row[5]).strip()
    except gspread.exceptions.WorksheetNotFound:
        pass

    # 要確認がないエントリ（前回確定済み）は除外済みなのでフィルタ不要
    _recreate_sheet(ss, CONFIRM_SHEET_NAME, max(len(need_confirm) + 10, 20), len(confirm_header))
    cws = _retry(lambda: ss.worksheet(CONFIRM_SHEET_NAME))

    _retry(lambda: cws.update(range_name='A1', values=[confirm_header], value_input_option='USER_ENTERED'))
    _retry(lambda: cws.format('A1:F1', {
        'textFormat': {'bold': True},
        'backgroundColor': {'red': 1, 'green': 0.88, 'blue': 0.7}
    }))
    _retry(lambda: cws.format('F1', {
        'textFormat': {'bold': True, 'foregroundColorStyle': {'rgbColor': {'red': 0.8, 'green': 0, 'blue': 0}}},
        'backgroundColor': {'red': 1, 'green': 1, 'blue': 0.7}
    }))
    _retry(lambda: cws.freeze(rows=1))

    if need_confirm:
        rows = []
        for c in need_confirm:
            uid = c['userId']
            names = ' / '.join(x['name'] for x in c['candidates'])
            confirmed = prev_confirmed.get(uid, '')
            rows.append([uid, c['line_name'], c['plan'], names, c['last_contact'], confirmed])
        _retry(lambda: cws.update(range_name='A2', values=rows, value_input_option='USER_ENTERED'))
        print(f'  「{CONFIRM_SHEET_NAME}」: {len(need_confirm)} 件（うち確定済み: {sum(1 for r in rows if r[5])} 件）')
    else:
        print('  要確認: なし')


def _recreate_sheet(ss, name, rows, cols):
    def _do():
        try:
            old = ss.worksheet(name)
            ss.del_worksheet(old)
        except gspread.exceptions.WorksheetNotFound:
            pass
        ss.add_worksheet(title=name, rows=max(rows, 100), cols=cols)
    _retry(_do)


def _apply_master_formatting(ss, ws, master):
    sid = ws.id
    n = len(master)
    if n == 0:
        return

    col_widths = {0: 300, 1: 120, 2: 120, 3: 60, 4: 120, 5: 200, 6: 160, 7: 100, 8: 150}
    reqs = []
    for c, w in col_widths.items():
        reqs.append({'updateDimensionProperties': {
            'range': {'sheetId': sid, 'dimension': 'COLUMNS', 'startIndex': c, 'endIndex': c + 1},
            'properties': {'pixelSize': w}, 'fields': 'pixelSize'}})

    status_colors = {
        '手動確定': {'red': 0.7, 'green': 0.85, 'blue': 1.0},
        '照合済み': {'red': 0.78, 'green': 0.9, 'blue': 0.79},
        '照合済み（登録IDなし）': {'red': 1, 'green': 0.95, 'blue': 0.7},
        '未解決': {'red': 1, 'green': 0.8, 'blue': 0.82},
        '退会': {'red': 0.9, 'green': 0.9, 'blue': 0.9},
    }
    for i, row in enumerate(master):
        status = str(row[6])
        for key, color in status_colors.items():
            if key in status:
                reqs.append({'repeatCell': {
                    'range': {'sheetId': sid, 'startRowIndex': i + 1, 'endRowIndex': i + 2,
                              'startColumnIndex': 6, 'endColumnIndex': 7},
                    'cell': {'userEnteredFormat': {'backgroundColor': color}},
                    'fields': 'userEnteredFormat.backgroundColor'}})
                break

    for i in range(0, len(reqs), 100):
        chunk = reqs[i:i + 100]
        _retry(lambda c=chunk: ss.batch_update({'requests': c}))


# ===================================================================
# メイン
# ===================================================================
def main():
    print('=' * 50)
    print('  userId→本名マスタ構築')
    print('=' * 50)
    client = get_client()
    ss = client.open_by_key(SUPPORT_SS_ID)
    print(f'接続OK: {ss.title}\n')

    print('--- Step 1: 手動確定データの読み込み ---')
    manual_overrides = load_manual_overrides(ss)

    print('\n--- Step 2: userId + LINE名 + プラン 収集 ---')
    uid_map = collect_uid_line_plan(ss)

    print(f'\n--- Step 3: 情報集約シート → LINE名→本名 ---')
    unique_names, dup_names, stripped_unique = load_aggregation_name_map(client)

    print(f'\n--- Step 4: 顧客DB → 本名→登録ID ---')
    name_plan_to_reg, line_to_db = load_customer_db(ss)

    print(f'\n--- Step 5: マスタ構築 ---')
    master, need_confirm = build_master(
        uid_map, unique_names, dup_names, name_plan_to_reg, line_to_db,
        manual_overrides, stripped_unique)

    resolved = sum(1 for m in master if '照合済み' in str(m[6]) or '手動確定' in str(m[6]))
    unresolved = sum(1 for m in master if '未解決' in str(m[6]))
    manual = sum(1 for m in master if '手動確定' in str(m[6]))
    print(f'  照合済み: {resolved} 件（うち手動: {manual}）')
    print(f'  未解決: {unresolved} 件')
    print(f'  要確認: {len(need_confirm)} 件')
    print(f'  合計: {len(master)} 件')

    print(f'\n--- Step 6: スプレッドシートに保存 ---')
    save_master(ss, master, need_confirm)

    print(f'\n{"=" * 50}')
    print(f'  完了: {len(master)} 件のマスタを構築')
    print(f'{"=" * 50}')


if __name__ == '__main__':
    main()
