"""
毎朝の自動セットアップ（build_master → create_daily_sheet）

実行フロー:
  1. userIdマスタを再構築（build_master.py）
  2. 前日20:00以降のメッセージで日別シートを作成（create_daily_sheet.py）

スケジュール: launchd で毎朝 8:30 に自動実行
手動実行:     python3 scripts/daily_setup.py [--dry-run]
"""
import os
import sys
import subprocess
import time
from datetime import datetime, timedelta

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
AUTOMATION_DIR = os.path.dirname(SCRIPT_DIR)
LOG_DIR = os.path.join(AUTOMATION_DIR, 'logs')

os.makedirs(LOG_DIR, exist_ok=True)


def log(msg):
    ts = datetime.now().strftime('%H:%M:%S')
    line = f'[{ts}] {msg}'
    print(line, flush=True)


def run_script(name, args=None, timeout=600):
    """サブスクリプトを実行し、成否を返す"""
    cmd = [sys.executable, os.path.join(SCRIPT_DIR, name)] + (args or [])
    log(f'実行: {name} {" ".join(args or [])}')

    result = subprocess.run(
        cmd, cwd=AUTOMATION_DIR,
        capture_output=True, text=True, timeout=timeout
    )

    for line in result.stdout.strip().split('\n'):
        print(f'  {line}', flush=True)

    if result.returncode != 0:
        log(f'❌ {name} 失敗 (exit={result.returncode})')
        if result.stderr:
            for line in result.stderr.strip().split('\n')[-5:]:
                print(f'  STDERR: {line}', flush=True)
        return False

    log(f'✅ {name} 完了')
    return True


def main():
    dry_run = '--dry-run' in sys.argv

    now = datetime.now()
    today = now.strftime('%Y/%m/%d')
    yesterday_20 = (now - timedelta(days=1)).replace(hour=20, minute=0, second=0)
    cutoff = yesterday_20.strftime('%Y/%m/%d %H:%M')

    log('=' * 50)
    log(f'朝の自動セットアップ開始: {today}')
    log(f'カットオフ: {cutoff}')
    if dry_run:
        log('⚠ ドライラン: 実際のAPI呼び出しは行いません')
    log('=' * 50)

    # Step 1: userIdマスタ再構築
    log('')
    log('━━━ Step 1/2: userIdマスタ再構築 ━━━')
    if dry_run:
        log('(スキップ)')
    else:
        ok = run_script('build_master.py', timeout=600)
        if not ok:
            log('⚠ マスタ構築に失敗しましたが、日別シート作成は続行します')

        log('API制限回避のため30秒待機...')
        time.sleep(30)

    # Step 2: 日別シート作成
    log('')
    log('━━━ Step 2/2: 日別シート作成 ━━━')
    if dry_run:
        log(f'(スキップ) 実行予定: create_daily_sheet.py {today} --fresh --cutoff "{cutoff}"')
    else:
        ok = run_script('create_daily_sheet.py', [today, '--fresh', '--cutoff', cutoff], timeout=300)
        if not ok:
            log('❌ 日別シート作成に失敗しました')
            sys.exit(1)

    log('')
    log('=' * 50)
    log(f'✅ 朝の自動セットアップ完了: {today}')
    log('=' * 50)


if __name__ == '__main__':
    main()
