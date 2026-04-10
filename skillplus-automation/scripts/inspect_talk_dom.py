"""Lステップトーク画面のDOM構造を調査するスクリプト"""

import sys
import time
import json
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from playwright.sync_api import sync_playwright
from config.settings import DOWNLOAD_DIR

TALK_URL = "https://manager.linestep.net/line/visual?member=215917109"
STATE_FILE = Path(__file__).resolve().parent.parent / "data" / "browser_state.json"


def main():
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=False)
        ctx_kwargs = {
            "accept_downloads": True,
            "locale": "ja-JP",
            "ignore_https_errors": True,
        }
        if STATE_FILE.exists():
            ctx_kwargs["storage_state"] = str(STATE_FILE)
            print("Cookie復元済み")

        ctx = browser.new_context(**ctx_kwargs)
        page = ctx.new_page()
        page.goto(TALK_URL, wait_until="domcontentloaded")

        if "/account/login" in page.url:
            print("ログインが必要です。ブラウザでログインしてください。(最大180秒)")
            for i in range(60):
                time.sleep(3)
                if "/account/login" not in page.url:
                    print(f"ログイン検出: {page.url}")
                    page.goto(TALK_URL, wait_until="domcontentloaded")
                    break
                if i % 10 == 0 and i > 0:
                    print(f"  待機中... ({i*3}秒)")

        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass
        time.sleep(5)

        print(f"URL: {page.url}")
        print(f"Title: {page.title()}")

        data = page.evaluate(JS_INSPECT)

        print("\n=== 祖先チェーン（チャットエリア特定用） ===")
        for el in data["elements"]:
            r = f"x={el.get('rect',{}).get('x',0):.0f} w={el.get('rect',{}).get('width',0):.0f}" if 'rect' in el else ''
            print(f"  depth={el['depth']} <{el['tag']} class=\"{el['cls'][:80]}\" id=\"{el['id']}\" ch={el['children']}> {r}")

        print(f"\n=== 中央エリア構造 ({len(data['messages'])}件) ===")
        for msg in data["messages"][:50]:
            indent = "  " * (msg.get('depth', 0) + 1)
            print(f"{indent}<{msg['tag']} class=\"{msg['cls'][:60]}\" ch={msg['children']} x={msg['x']} y={msg['y']} w={msg['w']}>")
            if msg['text'] and msg['children'] <= 2:
                print(f"{indent}  txt: {msg['text'][:80]}")

        print(f"\n=== キーワードマッチ要素 ({len(data['allMsgs'])}件) ===")
        for m in data["allMsgs"][:30]:
            print(f"  <{m['tag']} class=\"{m['cls'][:60]}\" x={m['x']} w={m['w']}>")
            print(f"    parent: {m['parentCls'][:60]}")
            print(f"    text: {m['text'][:150]}")
            print()

        ctx.storage_state(path=str(STATE_FILE))
        print("\nCookie保存・完了")
        ctx.close()
        browser.close()


JS_INSPECT = """
(() => {
    const result = {elements: [], messages: [], allMsgs: []};

    // 中央チャットエリアを特定: スクショから「ご連絡ありがとう」「小笠原」を含む要素を探す
    const all = document.querySelectorAll('*');

    // Step 1: 「ご連絡ありがとう」を含むリーフ要素を見つけ、その祖先を辿ってチャットエリアを特定
    let chatContainer = null;
    for (const el of all) {
        const t = (el.textContent || '').trim();
        if (t.includes('ご連絡ありがとうございます') && el.children.length === 0) {
            // この要素の祖先を5-10レベル辿る
            let ancestor = el;
            const ancestors = [];
            for (let i = 0; i < 15; i++) {
                if (!ancestor.parentElement) break;
                ancestor = ancestor.parentElement;
                const cls = (typeof ancestor.className === 'string') ? ancestor.className : '';
                ancestors.push({
                    depth: i + 1,
                    tag: ancestor.tagName,
                    cls: cls.substring(0, 120),
                    id: ancestor.id || '',
                    children: ancestor.children.length,
                    rect: ancestor.getBoundingClientRect()
                });
            }
            result.elements = ancestors;
            break;
        }
    }

    // Step 2: ページのメインコンテンツ領域の構造をダンプ (depth 3まで)
    function dumpStructure(el, depth, maxDepth) {
        if (depth > maxDepth) return [];
        const items = [];
        for (const child of el.children) {
            const cls = (typeof child.className === 'string') ? child.className : '';
            const rect = child.getBoundingClientRect();
            // 画面中央付近（左パネルの右〜右パネルの左）の要素のみ
            if (rect.width > 100 && rect.x > 200 && rect.x < 800) {
                const t = (child.textContent || '').trim();
                items.push({
                    tag: child.tagName,
                    cls: cls.substring(0, 100),
                    id: child.id || '',
                    children: child.children.length,
                    x: Math.round(rect.x),
                    y: Math.round(rect.y),
                    w: Math.round(rect.width),
                    h: Math.round(rect.height),
                    text: t.substring(0, 60),
                    depth: depth
                });
                items.push(...dumpStructure(child, depth + 1, maxDepth));
            }
        }
        return items;
    }
    result.messages = dumpStructure(document.body, 0, 5);

    // Step 3: 「ポートフォリオ」「ご連絡」等を含む最小要素を列挙
    const keywords = ['ポートフォリオ', 'ご連絡ありがとう', '小笠原に確認', 'お待ちください',
                       'よろしくお願い', 'プロフィール完成'];
    for (const el of all) {
        const t = (el.textContent || '').trim();
        if (keywords.some(kw => t.includes(kw)) && el.children.length <= 2 && t.length < 300) {
            const cls = (typeof el.className === 'string') ? el.className : '';
            const rect = el.getBoundingClientRect();
            const pcls = el.parentElement ? ((typeof el.parentElement.className === 'string') ? el.parentElement.className : '') : '';
            result.allMsgs.push({
                tag: el.tagName,
                cls: cls.substring(0, 100),
                parentCls: pcls.substring(0, 100),
                text: t.substring(0, 200),
                x: Math.round(rect.x),
                y: Math.round(rect.y),
                w: Math.round(rect.width)
            });
        }
    }

    return result;
})()
"""


if __name__ == "__main__":
    main()
