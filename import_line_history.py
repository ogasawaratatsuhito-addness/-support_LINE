#!/usr/bin/env python3
"""
LINE公式アカウントのチャット履歴CSVを顧客DBインポート用に変換する

入力: LINE OA Manager からダウンロードしたCSVファイル群（ZIPを解凍済み）
出力: Google Sheets にインポート可能なTSVファイル（LINE表示名 → 会話履歴）

使い方:
  python3 import_line_history.py /tmp/line_csv_extract --plan STD
"""

import csv
import os
import sys
import re
import argparse
from pathlib import Path
from collections import defaultdict


MAX_HISTORY_CHARS = 45000  # Google Sheets セル制限 (50000) に余裕を持たせる


def parse_csv_file(filepath):
    """
    LINE OA チャット履歴CSVを解析する。

    CSVフォーマット:
      行1: アカウント名,{name}
      行2: タイムゾーン,'+09:00
      行3: ダウンロード日時,{date}
      行4: 送信者タイプ,送信者名,送信日,送信時刻,内容  (ヘッダー)
      行5+: Account|User,名前,YYYY/MM/DD,HH:MM:SS,メッセージ
    """
    messages = []
    user_name = None

    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            reader = csv.reader(f)
            rows = list(reader)
    except UnicodeDecodeError:
        try:
            with open(filepath, 'r', encoding='cp932') as f:
                reader = csv.reader(f)
                rows = list(reader)
        except Exception:
            return None, []

    if len(rows) < 5:
        return None, []

    # データ行は4行目(インデックス3)がヘッダー、5行目(インデックス4)以降がデータ
    header_idx = None
    for i, row in enumerate(rows):
        if len(row) >= 4 and row[0] == '送信者タイプ':
            header_idx = i
            break

    if header_idx is None:
        return None, []

    for row in rows[header_idx + 1:]:
        if len(row) < 5:
            continue

        sender_type = row[0].strip()
        sender_name = row[1].strip()
        date_str = row[2].strip()
        time_str = row[3].strip()
        content = row[4].strip()

        if not sender_type or not date_str:
            continue

        if sender_type == 'User' and user_name is None:
            user_name = sender_name

        messages.append({
            'type': sender_type,
            'name': sender_name,
            'date': date_str,
            'time': time_str,
            'content': content
        })

    # ファイル名からユーザー名を取得（CSVにUserメッセージがない場合のフォールバック）
    if user_name is None:
        fname = Path(filepath).stem
        parts = fname.split('_', 3)
        if len(parts) >= 4:
            user_name = parts[3]

    return user_name, messages


def format_history(messages):
    """
    メッセージリストを顧客DB会話履歴フォーマットに変換する。

    フォーマット:
      【YYYY/MM/DD HH:MM】
      お客様: メッセージ
      サポート: 返信
      ---
      【YYYY/MM/DD HH:MM】
      お客様: 次のメッセージ
    """
    if not messages:
        return ''

    entries = []
    current_entry = None
    current_date = None
    last_type = None

    for msg in messages:
        time_short = msg['time'][:5] if len(msg['time']) >= 5 else msg['time']
        timestamp = msg['date'] + ' ' + time_short

        content = msg['content']
        if not content:
            continue

        # 長すぎるメッセージは省略
        if len(content) > 500:
            content = content[:500] + '…（省略）'

        if msg['type'] == 'User':
            # お客様のメッセージ → 新しいエントリを開始
            if current_entry is not None:
                entries.append(current_entry)

            current_entry = '【' + timestamp + '】\nお客様: ' + content
            current_date = msg['date']
            last_type = 'User'

        elif msg['type'] == 'Account':
            if current_entry is not None and last_type == 'User':
                # 直前がUserメッセージ → サポートの返信として追記
                current_entry += '\nサポート: ' + content
                last_type = 'Account'
            elif current_entry is not None and last_type == 'Account':
                # 連続するAccountメッセージ → 同じサポート返信に結合
                current_entry += '\n' + content
            else:
                # サポートからの一方的な送信（お客様メッセージなし）
                if current_entry is not None:
                    entries.append(current_entry)
                current_entry = '【' + timestamp + '】\nサポート: ' + content
                last_type = 'Account'

    if current_entry is not None:
        entries.append(current_entry)

    return '\n---\n'.join(entries)


def trim_history(history, max_chars=MAX_HISTORY_CHARS):
    """古いエントリから削除して文字数制限内に収める"""
    if len(history) <= max_chars:
        return history

    entries = history.split('\n---\n')
    while len('\n---\n'.join(entries)) > max_chars and len(entries) > 1:
        entries.pop(0)

    return '\n---\n'.join(entries)


def extract_user_name_from_filename(filepath):
    """ファイル名パターン: {n}_{startDate}_{endDate}_{userName}.csv"""
    fname = Path(filepath).stem
    parts = fname.split('_', 3)
    if len(parts) >= 4:
        return parts[3]
    return fname


def process_directory(input_dir, plan_name):
    """ディレクトリ内の全CSVを処理して結果をまとめる"""
    results = []
    csv_files = sorted(Path(input_dir).glob('*.csv'))
    total = len(csv_files)

    print(f'処理対象: {total} ファイル')

    skipped = 0
    empty = 0
    processed = 0

    for i, csv_path in enumerate(csv_files):
        if (i + 1) % 500 == 0 or i + 1 == total:
            print(f'  進捗: {i + 1}/{total}')

        user_name, messages = parse_csv_file(str(csv_path))

        if not messages:
            empty += 1
            continue

        # Userメッセージが1つもないファイル（自動送信のみ）はスキップ
        has_user_msg = any(m['type'] == 'User' for m in messages)
        if not has_user_msg:
            skipped += 1
            continue

        history = format_history(messages)
        if not history:
            empty += 1
            continue

        history = trim_history(history)

        # 最終メッセージの日時
        last_msg = messages[-1]
        last_contact = last_msg['date'] + ' ' + last_msg['time'][:5]

        results.append({
            'line_name': user_name or extract_user_name_from_filename(csv_path),
            'plan': plan_name,
            'history': history,
            'last_contact': last_contact,
            'message_count': len(messages),
            'file': csv_path.name
        })
        processed += 1

    print(f'\n完了:')
    print(f'  処理済み: {processed}')
    print(f'  スキップ（Userメッセージなし）: {skipped}')
    print(f'  空ファイル: {empty}')

    return results


def write_output(results, output_path):
    """TSVファイルとして出力（Googleスプレッドシートにコピペ可能）"""
    with open(output_path, 'w', encoding='utf-8', newline='') as f:
        writer = csv.writer(f, delimiter='\t')
        writer.writerow(['LINE表示名', 'プラン', '最終対応日', 'メッセージ数', '会話履歴'])

        # LINE表示名でソート
        results.sort(key=lambda x: x['line_name'])

        for r in results:
            # 会話履歴内の改行をそのまま保持（TSVなのでタブ区切り）
            writer.writerow([
                r['line_name'],
                r['plan'],
                r['last_contact'],
                r['message_count'],
                r['history']
            ])

    print(f'\n出力: {output_path}')
    print(f'  {len(results)} ユーザーの会話履歴を出力しました')


def main():
    parser = argparse.ArgumentParser(
        description='LINE公式アカウントのチャット履歴CSVを顧客DBインポート用に変換'
    )
    parser.add_argument('input_dir', help='解凍したCSVファイルが入ったディレクトリ')
    parser.add_argument('--plan', default='STD', help='プラン名（SPS/STD/ELT/PRM）')
    parser.add_argument('--output', default=None, help='出力TSVファイルパス')

    args = parser.parse_args()

    if not os.path.isdir(args.input_dir):
        print(f'エラー: ディレクトリが見つかりません: {args.input_dir}')
        sys.exit(1)

    if args.output is None:
        args.output = os.path.join(
            os.path.dirname(os.path.abspath(__file__)),
            f'line_history_{args.plan}.tsv'
        )

    print(f'=== LINE チャット履歴変換 ===')
    print(f'入力: {args.input_dir}')
    print(f'プラン: {args.plan}')
    print()

    results = process_directory(args.input_dir, args.plan)
    write_output(results, args.output)


if __name__ == '__main__':
    main()
