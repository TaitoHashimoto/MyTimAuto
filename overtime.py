"""
MyTim 残業超過報告 自動化スクリプト
Edge 永続プロファイルで Teams を読み取り、残業申請メッセージを検出したら
MyTim の「標準労働時間超過報告」フォームを自動送信する。
14:00〜18:00（平日）の間に10分ごとに実行されることを想定。
"""
import re
import sys
import json
import html
import asyncio
import subprocess
import traceback
from datetime import datetime, date, timezone, timedelta
from pathlib import Path
from urllib.parse import urlparse
from playwright.async_api import async_playwright

from winutil import offscreen_args, move_browser_window_to_center

# 全ての日付・時刻はJST固定で扱う（PCのタイムゾーン設定に依存しないため）
# tzdataパッケージなしで動かすため timezone(timedelta) 形式を使う
JST = timezone(timedelta(hours=9), name="JST")


def now_jst() -> datetime:
    """現在時刻（JST）を返す。"""
    return datetime.now(JST)


def today_jst() -> date:
    """本日の日付（JST）を返す。"""
    return datetime.now(JST).date()


BASE_DIR = Path(__file__).parent
LOG_FILE = BASE_DIR / "overtime.log"
STORAGE_FILE = BASE_DIR / "storage.json"
SESSION_DIR = BASE_DIR / "session"
STATE_FILE = BASE_DIR / "overtime_state.json"

# 個人/組織固有の値は config.py から読み込む（config.example.py を参照）
try:
    from config import (
        MYTIM_URL,
        MYTIM_HOST,
        TEAMS_CHAT_ID,
        TEAMS_ANCHOR_MSG,
        MY_NAME,
        MY_EMAIL,
    )
except ImportError as _e:
    raise SystemExit(
        "config.py が見つかりません。"
        "config.example.py を config.py にコピーして値を設定してください。"
    ) from _e

# Teams チャットを「最新メッセージ位置」で開くためのURL。
# 旧 URL: /v2/#/l/message/{chatId}/{anchorMsgId} は古い anchor 位置で
#         停止してしまい、最新メッセージが本文に描画されない問題があった。
# 新 URL: /v2/#/conversations/{chatId} はチャットを最新位置で開く挙動。
# ※ TEAMS_ANCHOR_MSG はフォールバック用に残してある
TEAMS_URL = (
    f"https://teams.microsoft.com/v2/#/conversations/{TEAMS_CHAT_ID}"
    f"?ctx=chat"
)
# 旧URL（フォールバック用）
TEAMS_URL_LEGACY = (
    f"https://teams.microsoft.com/v2/#/l/message/{TEAMS_CHAT_ID}/{TEAMS_ANCHOR_MSG}"
    f"?context=%7B%22contextType%22%3A%22chat%22%7D"
)

# メッセージ検出パターン
MSG_BLOCK_PATTERN = re.compile(
    r"日付[：:].*?当月休暇実績時間[：:][\d.]+\s*h?",
    re.DOTALL,
)
HOURS_PATTERN = re.compile(r"残業予定時間[：:]\s*([\d.]+)\s*h?")
DATE_PATTERN = re.compile(r"日付[：:]\s*(\d{4})/(\d{1,2})/(\d{1,2})")


def clean_overtime_message(raw: str) -> str:
    """Teamsページ本文から7フィールドを抽出し200字以内に収める"""
    # \xa0（ノーブレークスペース）や改行を通常スペースに正規化
    s = raw.replace('\xa0', ' ').replace('\n', ' ').replace('\r', ' ')

    # テキスト値フィールド用: 次のフィールドラベルで停止
    NEXT = (
        r"(?=\s*(?:"
        r"日付[：:]|残業予定時間[：:]|残業実績時間[：:]|残業理由[：:]"
        r"|当月深夜勤務累計[：:]|当月残業実績累計[^：:]*[：:]|当月休暇実績時間[：:]"
        r"))"
    )
    patterns = [
        r"日付[：:]\s*\d{4}/\d{1,2}/\d{1,2}(?:[（(][^）)]+[）)])?",
        r"残業予定時間[：:]\s*[\d.]+\s*h?",
        r"残業実績時間[：:]\s*[\d.]+\s*h?",
        rf"残業理由[：:]\s*.*?{NEXT}",
        r"当月深夜勤務累計[：:]\s*[\d.]+\s*h?",
        rf"当月残業実績累計[^：:]*[：:]\s*.*?{NEXT}",
        r"当月休暇実績時間[：:]\s*[\d.]+\s*h?",
    ]
    lines = []
    for pat in patterns:
        m = re.search(pat, s)
        if m:
            lines.append(m.group(0).strip())
    return "\n".join(lines)[:200]


def message_is_today(message: str) -> bool:
    """メッセージの日付が今日かどうかチェック"""
    m = DATE_PATTERN.search(message)
    if not m:
        return False
    try:
        msg_date = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        return msg_date == today_jst()
    except ValueError:
        return False


def log(msg: str):
    timestamp = now_jst().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {msg}"
    # ファイルは UTF-8 で正確に保存
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")
    # 標準出力は OS エンコーディング（cp932 等）に対応できるように
    # 表示不能な文字を ? に置換してから print
    try:
        print(line)
    except UnicodeEncodeError:
        enc = (sys.stdout.encoding or "cp932")
        safe = line.encode(enc, errors="replace").decode(enc, errors="replace")
        print(safe)


def load_state() -> dict:
    if STATE_FILE.exists():
        with open(STATE_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {"last_report_date": "", "last_message_hash": ""}


def save_state(state: dict):
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def notify(title: str, msg: str):
    """通常通知（バルーンチップ）。6秒で消える。"""
    ps = f"""
Add-Type -AssemblyName System.Windows.Forms
$n = New-Object System.Windows.Forms.NotifyIcon
$n.Icon = [System.Drawing.SystemIcons]::Application
$n.Visible = $true
$n.BalloonTipTitle = "{title}"
$n.BalloonTipText = "{msg}"
$n.ShowBalloonTip(6000)
Start-Sleep -Seconds 7
$n.Visible = $false
$n.Dispose()
"""
    subprocess.Popen(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
        creationflags=0x08000000,
    )


def notify_urgent(title: str, msg: str):
    """重要通知（MessageBox）。ユーザーが「OK」を押すまで画面に残り続ける。
    Teamsセッション切れなどユーザーの即対応が必要な場面で使用する。
    """
    # シングルクオートで囲って PowerShell 側に渡す（変数展開を避ける）
    safe_title = title.replace("'", "''")
    safe_msg   = msg.replace("'", "''")
    ps = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        f"[System.Windows.Forms.MessageBox]::Show('{safe_msg}','{safe_title}',"
        "[System.Windows.Forms.MessageBoxButtons]::OK,"
        "[System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null"
    )
    subprocess.Popen(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
        creationflags=0x08000000,
    )


async def get_teams_message() -> str | None:
    """Edge永続プロファイルでTeamsチャットから残業申請メッセージを取得。
    送信者（MY_NAME）かつ本日日付のメッセージを対象とする。
    """
    log("Teamsメッセージを確認中 (Edge)...")

    if not SESSION_DIR.exists():
        log("[ERROR] sessionフォルダがありません。setup.pyを実行してください。")
        return None

    async with async_playwright() as p:
        # headless=False: headlessモード・最小化状態だとTeamsのチャット本文が描画されない
        # 対策: 画面外（負の座標）に配置 → ユーザーから見えないが
        # Edge自体は通常通りレンダリングするため Teams のチャットも正しく描画される
        ctx = await p.chromium.launch_persistent_context(
            str(SESSION_DIR),
            channel="msedge",
            headless=False,
            args=[
                "--disable-blink-features=AutomationControlled",
                # Edgeのアカウント検出/プロファイル切替プロンプトを無効化
                "--disable-features=msEdgeProfileSwitcher,AccountConsistencyService,IdentityConsistency,EdgeProfileSwitcherFREDialog",
                "--no-default-browser-check",
                "--no-first-run",
                "--disable-sync",
                # ユーザーから不可視（画面外）
                *offscreen_args(window_w=1920, window_h=1080),
            ],
        )
        page = await ctx.new_page()
        try:
            # Teams SPAは "load" イベントが発火しないことがあるので
            # wait_until="domcontentloaded" で navigate を完了させる
            # ERR_FAILED 等の一時エラーに備えて最大3回リトライ
            nav_ok = False
            for nav_attempt in range(3):
                try:
                    await page.goto(
                        TEAMS_URL,
                        timeout=60_000,
                        wait_until="domcontentloaded",
                    )
                    nav_ok = True
                    break
                except Exception as e:
                    log(f"Teamsナビゲーション試行{nav_attempt + 1}/3失敗: {str(e)[:120]}")
                    if nav_attempt < 2:
                        # Teamsホームを経由してリトライ
                        try:
                            await page.goto(
                                "https://teams.microsoft.com/v2/",
                                timeout=60_000,
                                wait_until="domcontentloaded",
                            )
                        except Exception:
                            pass
                        await page.wait_for_timeout(3_000)
            if not nav_ok:
                log("[ERROR] Teamsへのナビゲーションに3回失敗しました。")
                log("Edgeプロセスが残っている可能性があります。Task Managerで msedge.exe を全て終了してから再試行してください。")
                return None

            # ── URL確認・タブ切り替え処理 ──────────────────────────────────────
            await page.wait_for_timeout(2_000)
            log(f"ナビゲーション後URL: {page.url[:100]}")

            # v2/#/l/message URL がランチャー経由になった場合や別タブが開いた場合の対応
            if "dl/launcher" in page.url or "launcher.html" in page.url:
                # ランチャーURLパラメータから直接 Teams v2 URLを構築して再ナビゲート
                from urllib.parse import urlparse, parse_qs, unquote
                parsed_launcher = urlparse(page.url)
                lparams = parse_qs(parsed_launcher.query)
                if "url" in lparams:
                    web_path = unquote(lparams["url"][0])
                    direct_url = (
                        "https://teams.microsoft.com"
                        + web_path.replace("/_#/", "/v2/#/")
                    )
                    log(f"ランチャーをスキップ → {direct_url[:100]}")
                    await page.goto(direct_url, timeout=60_000)
                    await page.wait_for_load_state("domcontentloaded", timeout=30_000)
                    await page.wait_for_timeout(2_000)

            elif page.url in ("about:blank", TEAMS_URL):
                # 別タブにTeamsが開いた場合は切り替え
                for p in ctx.pages:
                    if ("teams.microsoft.com" in p.url
                            and "launcher" not in p.url
                            and p.url != "about:blank"):
                        page = p
                        log(f"別タブのTeamsに切り替え: {page.url[:80]}")
                        break

            # Teams SPA が描画されるまで待機（最大90秒）
            try:
                await page.wait_for_function(
                    "() => document.body.innerText.length > 200",
                    timeout=90_000,
                )
            except Exception:
                log("Teams描画タイムアウト")

            await page.wait_for_timeout(3_000)

            # セッション確認（URL で判定）
            if "login.microsoftonline" in page.url:
                log("Teamsセッション切れ。setup.pyを再実行してください。")
                notify("残業報告エラー ⚠", "Teamsのセッションが切れています\nsetup.pyを実行してください")
                return None

            # ── キャッシュ対策: いったんTeamsホームに遷移し、再度チャットへ遷移 ──
            # Teams SPAは永続セッションだとキャッシュが残ったままで最新メッセージを
            # 取得しないことがある。ホーム→対象チャットの二段階遷移で強制的に再取得させる
            log("Teamsを再ナビゲートして最新メッセージを取得します")
            try:
                await page.goto(
                    "https://teams.microsoft.com/v2/",
                    timeout=60_000,
                    wait_until="domcontentloaded",
                )
                await page.wait_for_timeout(4_000)
                await page.goto(
                    TEAMS_URL,
                    timeout=60_000,
                    wait_until="domcontentloaded",
                )
                await page.wait_for_function(
                    "() => document.body.innerText.length > 200",
                    timeout=60_000,
                )
            except Exception as e:
                log(f"再ナビゲート時のタイムアウト: {e}")

            # WebSocket同期と最新メッセージ受信を待つ（長めに待機）
            await page.wait_for_timeout(10_000)

            # ── サイドバーの対象チャットを直接クリックして最新メッセージを強制ロード ──
            # アンカー付きURLでナビゲートすると、その古いメッセージ付近で停止することがある。
            # サイドバーの該当チャット項目をクリックすると、Teamsは「最新位置で開く」動作を
            # 実行し、サーバから最新のメッセージ群を再取得して描画する。
            try:
                # サイドバー内で「[TAISHO]残業連絡」を含むチャット項目をクリック
                # Teams のサイドバーは a タグではなく div + click event で実装されているため、
                # テキスト一致でクリック対象を特定する
                clicked = await page.evaluate("""
                    () => {
                        const TARGET_CHAT_NAME = "[TAISHO]残業連絡";
                        // サイドバー内のチャット項目を絞り込み
                        const selectors = [
                            '[data-tid*="chat-list"] [role="treeitem"]',
                            '[data-tid*="chat-list-item"]',
                            'div[role="treeitem"]',
                            '[role="tree"] [role="treeitem"]',
                            'li[role="treeitem"]',
                        ];
                        for (const sel of selectors) {
                            const items = document.querySelectorAll(sel);
                            for (const item of items) {
                                const text = item.textContent || "";
                                if (text.includes(TARGET_CHAT_NAME)) {
                                    // クリックして最新位置でチャットを開き直させる
                                    try { item.click(); } catch(e) {}
                                    // また、子要素のリンク or ボタンもクリックを試みる
                                    const inner = item.querySelector('a, button, [role="link"], [role="button"]');
                                    if (inner) {
                                        try { inner.click(); } catch(e) {}
                                    }
                                    return { sel: sel, text: text.substring(0, 60) };
                                }
                            }
                        }
                        return null;
                    }
                """)
                if clicked:
                    log(f"サイドバーで対象チャットをクリック: sel={clicked['sel']}, text={clicked['text']}")
                    await page.wait_for_timeout(5_000)  # チャット再ロード待ち
                else:
                    log("サイドバーで対象チャット項目が見つかりませんでした（処理続行）")
            except Exception as e:
                log(f"サイドバークリック処理に失敗（処理続行）: {e}")

            # ── Teams再サインイン要求バナーの検知 ─────────────────────────────
            # Teamsはセッション切れ時、ページ上部に赤いバナーで再サインインを要求する。
            # この状態では古いキャッシュのみ表示され、サーバから最新メッセージが
            # 取れない。バナーは body.innerText に含まれないことがあるため、
            # ドキュメント全体（HTMLおよびDocumentElement）をスキャンする。
            reauth_required = await page.evaluate("""
                () => {
                    const keywords = [
                        "もう一度サインイン",
                        "再度サインイン",
                        "サインイン要求",
                        "セッションの有効期限",
                        "Sign in again",
                        "session has expired",
                    ];
                    // documentElement.innerText (body外も含む)
                    const allText = (document.documentElement.innerText || "") + " "
                                  + (document.documentElement.textContent || "");
                    for (const k of keywords) {
                        if (allText.includes(k)) return { found: true, keyword: k };
                    }
                    // outerHTMLでもチェック（aria-label等の属性もカバー）
                    const html = (document.documentElement.outerHTML || "").substring(0, 50000);
                    for (const k of keywords) {
                        if (html.includes(k)) return { found: true, keyword: k + " (in HTML)" };
                    }
                    return { found: false };
                }
            """)
            if reauth_required.get("found"):
                log(f"[ERROR] Teams再サインイン要求を検知: 「{reauth_required.get('keyword')}」")
                log("Teamsのセッション切れにより最新メッセージが取得できません。setup.pyを再実行してください。")
                notify(
                    "残業報告エラー ⚠ Teams再サインイン必要",
                    "Teamsのセッションが期限切れです\nsetup.pyを実行してサインインし直してください",
                )
                return None

            d = today_jst()
            today_str       = d.strftime("%Y/%m/%d")           # 2026/05/25（ゼロ埋め）
            today_str_short = f"{d.year}/{d.month}/{d.day}"    # 2026/5/25（ゼロなし）

            # まず「最新メッセージへジャンプ」ボタンが表示されていればクリック
            # Teams は古いメッセージから開いた場合、下部に「↓ 新しいメッセージ」を表示する
            jumped = await page.evaluate("""
                () => {
                    // チャットペイン内のボタンを探す（サイドバーの「新しいチャット」を除外）
                    const labels = [
                        '最新', 'latest', 'Jump', 'jump',
                        '新しいメッセージへ', 'newer messages', '↓', '新しい投稿',
                    ];
                    // メイン領域内のボタンに限定
                    const mainRoots = document.querySelectorAll(
                        '[role="main"], [data-tid="message-pane"], [id*="message-pane"], [class*="message-pane"]'
                    );
                    for (const root of mainRoots) {
                        const btns = root.querySelectorAll('button, [role="button"]');
                        for (const btn of btns) {
                            const txt = (btn.textContent || '').trim();
                            const lbl = btn.getAttribute('aria-label') || '';
                            for (const k of labels) {
                                if ((txt && txt.includes(k)) || (lbl && lbl.includes(k))) {
                                    btn.click();
                                    return { clicked: true, text: txt.substring(0, 30), label: lbl.substring(0, 30) };
                                }
                            }
                        }
                    }
                    return { clicked: false };
                }
            """)
            if jumped.get("clicked"):
                log(f"「最新へジャンプ」ボタンをクリック: text={jumped.get('text')}, label={jumped.get('label')}")
                await page.wait_for_timeout(3_000)

            # メッセージペインにフォーカスを当てて Ctrl+End で最下部へジャンプ
            # （スクロールだけだと永続プロファイルの位置記憶で古い位置に留まることがあるため）
            # Ctrl+End は1回だと未読領域の途中で止まる場合があるので、本日付が出るか
            # 出現しなくなるまで最大5回繰り返す
            async def _focus_message_pane():
                return await page.evaluate("""
                    () => {
                        const sels = [
                            '[role="log"]',
                            '[data-tid="message-pane-list"]',
                            '[data-tid="messageListContainer"]',
                            'div[id*="message-pane"]',
                        ];
                        for (const sel of sels) {
                            const el = document.querySelector(sel);
                            if (el) {
                                try { el.focus(); } catch(e) {}
                                try { el.scrollIntoView({ block: 'end' }); } catch(e) {}
                                try { el.scrollTop = el.scrollHeight; } catch(e) {}
                                return sel;
                            }
                        }
                        return null;
                    }
                """)

            try:
                focused = await _focus_message_pane()
                if focused:
                    log(f"メッセージペインにフォーカス: {focused}")
                # 「最後のメッセージ要素を scrollIntoView」 + Ctrl+End の組合せを繰り返す。
                # サイドバーには既に1回目出現するので、本日付が2件以上見つかれば本文にも到達
                for end_attempt in range(5):
                    await _focus_message_pane()
                    await page.wait_for_timeout(300)
                    # 最後のメッセージ要素を強制的に画面内に持ってくる
                    scroll_result = await page.evaluate("""
                        () => {
                            const candidates = [
                                '[role="log"] [role="listitem"]',
                                '[data-tid="message-pane-list"] > div',
                                '[role="log"] > div > div',
                                'div[id*="message-pane"] > div > div',
                            ];
                            for (const sel of candidates) {
                                const items = document.querySelectorAll(sel);
                                if (items.length > 0) {
                                    const last = items[items.length - 1];
                                    last.scrollIntoView({ block: 'end', behavior: 'instant' });
                                    return { sel: sel, count: items.length };
                                }
                            }
                            return null;
                        }
                    """)
                    if scroll_result:
                        log(f"  scrollIntoView: sel={scroll_result['sel']}, items={scroll_result['count']}")
                    await page.keyboard.press("Control+End")
                    await page.wait_for_timeout(2_500)
                    today_count = await page.evaluate(f"""
                        () => {{
                            const b = document.body.innerText || "";
                            const patterns = [
                                "日付：{today_str}",
                                "日付:{today_str}",
                                "日付：{today_str_short}",
                                "日付:{today_str_short}",
                            ];
                            let total = 0;
                            for (const pat of patterns) {{
                                let i = -1;
                                while ((i = b.indexOf(pat, i + 1)) >= 0) total++;
                            }}
                            return total;
                        }}
                    """)
                    log(f"  最新化試行 {end_attempt + 1}/5: 本日付の出現回数={today_count}")
                    # 2件以上 = サイドバープレビュー + 本文 の両方に到達
                    if today_count >= 2:
                        break
            except Exception as e:
                log(f"フォーカス/End処理に失敗: {e}")

            # メッセージスレッドを最下部へスクロール（最大8回 / 増加が止まったら終了）
            # サイドバーではなくメッセージペインをスクロール対象とする
            prev_scroll_h = 0
            no_growth = 0
            for attempt in range(8):
                # 既にターゲットが描画されていれば早期終了
                has_target = await page.evaluate(f"""
                    () => {{
                        const b = document.body.innerText || "";
                        return b.includes("日付：{today_str}")
                            || b.includes("日付:{today_str}")
                            || b.includes("日付：{today_str_short}")
                            || b.includes("日付:{today_str_short}");
                    }}
                """)
                if has_target:
                    log(f"スクロール{attempt + 1}回目: ターゲット検出済み、スクロール終了")
                    break

                # メッセージスレッドのコンテナを優先して探す
                scroll_info = await page.evaluate("""
                    () => {
                        const threadSels = [
                            '[data-tid="message-pane-list"]',
                            '[data-tid="messageListContainer"]',
                            '[role="log"]',
                            'div[id*="message-pane"]',
                            'div[class*="message-pane-list"]',
                            'div[class*="messagePaneList"]',
                        ];
                        for (const sel of threadSels) {
                            const el = document.querySelector(sel);
                            if (el && el.scrollHeight > el.clientHeight + 50) {
                                el.scrollTop = el.scrollHeight;
                                const rect = el.getBoundingClientRect();
                                return {
                                    sel: sel,
                                    cx: Math.round(rect.left + rect.width / 2) || 960,
                                    cy: Math.round(rect.top + rect.height / 2) || 540,
                                    scrollH: el.scrollHeight,
                                    clientH: el.clientHeight,
                                };
                            }
                        }
                        // フォールバック: スクロール可能な div を全探索（メインエリア内）
                        const mainEls = document.querySelectorAll(
                            '[role="main"] div, [data-tid*="message"] div'
                        );
                        for (const el of mainEls) {
                            if (el.scrollHeight > el.clientHeight + 100
                                && el.clientHeight > 200) {
                                el.scrollTop = el.scrollHeight;
                                const rect = el.getBoundingClientRect();
                                return {
                                    sel: 'fallback-scrollable',
                                    cx: Math.round(rect.left + rect.width / 2) || 960,
                                    cy: Math.round(rect.top + rect.height / 2) || 540,
                                    scrollH: el.scrollHeight,
                                    clientH: el.clientHeight,
                                };
                            }
                        }
                        return { sel: 'none', cx: 960, cy: 540, scrollH: 0, clientH: 0 };
                    }
                """)
                scroll_h = scroll_info['scrollH']
                grew = scroll_h > prev_scroll_h
                log(f"スクロール{attempt + 1}回目: sel={scroll_info['sel']}, "
                    f"scrollH={scroll_h}, clientH={scroll_info.get('clientH', '?')}"
                    f"{' (増加)' if grew else ''}")

                if grew:
                    no_growth = 0
                else:
                    no_growth += 1
                prev_scroll_h = scroll_h

                # マウスをメッセージスレッド中央に移動してホイール + Endキー
                await page.mouse.move(scroll_info["cx"], scroll_info["cy"])
                await page.mouse.wheel(0, 15000)
                await page.wait_for_timeout(500)
                await page.keyboard.press("End")
                await page.wait_for_timeout(2_500)

                # 2回連続で増加なし & 適切なコンテナが見つからない場合は打ち切り
                if no_growth >= 2 and scroll_info['sel'] == 'none':
                    log("スクロール可能なメッセージペインが見つからず、終了")
                    break

            # スクリーンショット保存（診断用）
            screenshot_path = BASE_DIR / "teams_debug.png"
            await page.screenshot(path=str(screenshot_path))
            log(f"スクリーンショット保存: {screenshot_path}")

            # デバッグ: ページ内キーワードの出現状況をログ出力
            debug_info = await page.evaluate(f"""
                () => {{
                    const today  = "{today_str}";
                    const todayS = "{today_str_short}";
                    const sender = "{MY_NAME}";
                    const body   = document.body.innerText || "";
                    const patterns = [
                        "日付：" + today, "日付:" + today,
                        "日付：" + todayS, "日付:" + todayS,
                    ];
                    let context = "(なし)";
                    for (const pat of patterns) {{
                        const idx = body.indexOf(pat);
                        if (idx >= 0) {{
                            context = body.substring(Math.max(0, idx - 10), idx + 80).replace(/\\n/g, "|");
                            break;
                        }}
                    }}
                    // 日付フィールドが見つからなくても「日付」の周辺テキストをログ
                    let dateAnyCtx = "(なし)";
                    const dateIdx = body.indexOf("日付");
                    if (dateIdx >= 0) {{
                        dateAnyCtx = body.substring(Math.max(0, dateIdx - 5), dateIdx + 60).replace(/\\n/g, "|");
                    }}
                    return {{
                        hasDateField: patterns.some(p => body.includes(p)),
                        hasSender:    body.includes(sender),
                        hasOT:        body.includes("残業予定時間"),
                        context:      context,
                        dateAnyCtx:   dateAnyCtx,
                        bodyLen:      body.length,
                    }};
                }}
            """)
            log(f"デバッグ: bodyLen={debug_info['bodyLen']}, "
                f"日付フィールドあり={debug_info['hasDateField']}, "
                f"送信者({MY_NAME})あり={debug_info['hasSender']}, "
                f"残業予定時間あり={debug_info['hasOT']}")
            log(f"デバッグ: 日付フィールド周辺={debug_info['context']}")
            log(f"デバッグ: 日付(任意)周辺={debug_info['dateAnyCtx']}")

            # ── 自分(MY_NAME)の最新の残業申請メッセージを本文から直接抽出 ──
            # [TAISHO]残業連絡 は複数の人が投稿するグループチャット。他人の投稿を
            # 誤って自分のものとして送信しないため、以下の条件で厳格に検出する：
            #   1) 日付「日付：YYYY/MM/DD」の直前にMY_NAMEが存在する（最大300文字）
            #   2) MY_NAMEと日付の間に「他人のセンダーヘッダ」（=改行+名前行+時刻行
            #      パターン）が無い（→他人投稿の混入防止の決め手）
            #   3) 抽出範囲内に全フィールド（残業予定/実績時間 + 当月休暇実績）が
            #      揃っている（3/3 必須。<3 ならスキップして次回再試行）
            #   4) DOM要素検索のフォールバックは行わない
            my_latest = await page.evaluate(f"""
                () => {{
                    const sender = "{MY_NAME}";
                    // 各種の空白文字（\\xa0 nbsp / 全角\\u3000 / タブ）を半角スペースに
                    // 統一して、MY_NAME 検出の取りこぼしを防ぐ。
                    const body   = (document.body.innerText || "")
                        .replace(/[\\u00a0\\u3000\\t]/g, ' ');
                    const dateRe = /日付[：:]\\s*(\\d{{4}})\\/(\\d{{1,2}})\\/(\\d{{1,2}})/g;
                    const nextDateRe = /日付[：:]\\s*\\d{{4}}\\/\\d{{1,2}}\\/\\d{{1,2}}/;
                    // 他人のセンダーヘッダパターン
                    // Teams上の送信者表示は「Lastname, Firstname」のカンマ区切り形式が標準。
                    // この形式に限定することで、サイドバーのチャット名（「【XXX】残業連絡」など）
                    // を他人センダーと誤判定するのを防ぐ。
                    // 形式: 改行 → 名前(カンマ区切り) → 改行 → 時刻 (HH:MM)
                    const otherSenderRe = /\\n([^\\n※\\[【()]{{2,40}},\\s+[^\\n※\\[【()]{{1,30}})\\n\\s*(?:\\d{{1,2}}:\\d{{2}}|昨日|今日)/;

                    // MY_NAMEの全出現位置を正規表現で柔軟に検出
                    // 「姓, 名」の間にどんな空白/区切りが入ってもマッチさせる。
                    // また、Teamsが自分の投稿ヘッダを「あなた」と表記するケースも
                    // カバーするため、「あなた」（次行が時刻のもの）も対象に含める。
                    const senderParts = sender.split(/[,\\s]+/).filter(s => s);  // ["Hashimoto", "Taito"]
                    const senderRePattern = senderParts.map(s =>
                        s.replace(/[.*+?^${{}}()|[\\]\\\\]/g, '\\\\$&')
                    ).join('[\\\\s,]+');
                    // フル名 OR 「あなた」(直後に時刻パターンがある場合に限定して誤検出を避ける)
                    const senderRe = new RegExp(
                        '(?:' + senderRePattern + '|あなた(?=\\n\\s*(?:\\d{{1,2}}:\\d{{2}}|昨日|今日)))',
                        'g'
                    );
                    const senderPositions = [];
                    let smatch;
                    while ((smatch = senderRe.exec(body)) !== null) {{
                        senderPositions.push(smatch.index);
                    }}

                    // 全ての日付位置
                    const dates = [];
                    let dm;
                    while ((dm = dateRe.exec(body)) !== null) {{
                        dates.push({{
                            idx: dm.index,
                            end: dm.index + dm[0].length,
                            date: dm[1] + "/" + dm[2] + "/" + dm[3],
                        }});
                    }}

                    // 全てのセンダーヘッダ位置（誰でも: カンマ区切り名 + 時刻、
                    //                                or 「あなた」+ 時刻）
                    // 日付の直前にある「最後のセンダーヘッダ」が誰かを判定するために使う。
                    // 連続投稿でヘッダ省略されている場合は、その上のヘッダを使う。
                    const senderHeaderRe = /\\n((?:[^\\n※\\[【()]{{2,40}},\\s+[^\\n※\\[【()]{{1,30}})|あなた)\\n\\s*(?:\\d{{1,2}}:\\d{{2}}|昨日|今日)/g;
                    const senderHeaders = [];
                    let sh;
                    while ((sh = senderHeaderRe.exec(body)) !== null) {{
                        senderHeaders.push({{ idx: sh.index, name: sh[1] }});
                    }}

                    // 各日付候補について全状況を記録（デバッグ用 candidates も含めて返す）
                    const candidates = [];
                    const matches = [];
                    for (const d of dates) {{
                        // この日付より前で最も近いMY_NAME位置
                        let precedingSender = -1;
                        for (const sp of senderPositions) {{
                            if (sp < d.idx && sp > precedingSender) precedingSender = sp;
                        }}
                        const distance = precedingSender >= 0 ? (d.idx - precedingSender) : -1;

                        // この日付より前で「最後のセンダーヘッダ」を取得
                        // → これが自分なら自分の投稿、他人なら他人の投稿と判定
                        let lastSenderHeader = null;
                        for (const sh of senderHeaders) {{
                            if (sh.idx < d.idx) {{
                                if (!lastSenderHeader || sh.idx > lastSenderHeader.idx) {{
                                    lastSenderHeader = sh;
                                }}
                            }}
                        }}

                        // 判定:
                        //   1) 直前最終センダーヘッダが MY_NAME → 自分の投稿（採用）
                        //   2) MY_NAMEを含むがヘッダが他人 → 他人の投稿（除外）
                        //      ただし、ユーザー特有の文言「残業申請します」などが直前に
                        //      あり、かつ MY_NAME も近接していれば「連続投稿で直前ヘッダが
                        //      省略された自分のメッセージ」として救済
                        //   3) センダーヘッダが見つからない → MY_NAME近接性で判定
                        //      （Teams DOM構造の例外ケース。例: サイドバープレビュー）
                        let excludeReason = null;
                        let isMine = false;
                        let otherSenderName = null;
                        let rescuedByPhrase = false;
                        if (lastSenderHeader) {{
                            // ヘッダ名が「あなた」、または senderParts (姓・名) 両方を含めば自分
                            const headerName = lastSenderHeader.name;
                            const matchesSelf =
                                headerName === "あなた" ||
                                senderParts.every(part => headerName.includes(part));
                            if (matchesSelf) {{
                                isMine = true;
                            }} else {{
                                // 救済判定（厳格化版）:
                                // 条件:
                                //   a) 日付直前150文字以内にユーザー特有の「残業申請します」等の文言
                                //   b) MY_NAMEが150文字以内に先行
                                //   c) 抽出本文中に「休暇マイナス」（ユーザー固有の集計表記）が含まれる
                                // 全て満たす時のみ救済（他人投稿を自分と誤判定する事故を防ぐ）
                                const before150 = body.substring(Math.max(0, d.idx - 150), d.idx);
                                const myPhrases = [
                                    "残業申請します",
                                    "残業申請いたします",
                                    "残業申請をいたします",
                                ];
                                const hasMyPhrase = myPhrases.some(ph => before150.includes(ph));
                                const myNameNear = precedingSender >= 0 && distance < 150;
                                if (hasMyPhrase && myNameNear) {{
                                    // 本文範囲の暫定取得で ユニーク表記「休暇マイナス」を確認
                                    const restAfterPeek = body.substring(d.end);
                                    const ndPeek = restAfterPeek.match(nextDateRe);
                                    let peekEnd = 1000;
                                    if (ndPeek && ndPeek.index < 1000) {{
                                        peekEnd = (d.end - d.idx) + ndPeek.index;
                                    }}
                                    const textPeek = body.substring(d.idx, d.idx + peekEnd);
                                    const hasUniqueTag = textPeek.includes("休暇マイナス");
                                    if (hasUniqueTag) {{
                                        isMine = true;
                                        rescuedByPhrase = true;
                                    }} else {{
                                        otherSenderName = headerName;
                                        excludeReason = `他人のセンダー混在+ユニーク表記無し: ${{otherSenderName}}`;
                                    }}
                                }} else {{
                                    otherSenderName = headerName;
                                    excludeReason = `他人のセンダー混在: ${{otherSenderName}}`;
                                }}
                            }}
                        }} else {{
                            // ヘッダ無し → MY_NAMEが300文字以内に先行していれば自分の投稿
                            if (precedingSender < 0) {{
                                excludeReason = "MY_NAME 先行なし";
                            }} else if (distance > 300) {{
                                excludeReason = `距離超過(${{distance}}文字)`;
                            }} else {{
                                isMine = true;
                            }}
                        }}

                        // 候補として登録
                        let betweenPreview = "";
                        if (precedingSender >= 0) {{
                            const tmp = body.substring(precedingSender + sender.length, d.idx);
                            betweenPreview = tmp.substring(0, 80).replace(/\\n/g, "|");
                        }}
                        const cand = {{
                            idx: d.idx,
                            date: d.date,
                            distance: distance,
                            otherSender: otherSenderName,
                            lastSenderHeader: lastSenderHeader ? lastSenderHeader.name : null,
                            excludeReason: excludeReason,
                            betweenPreview: betweenPreview,
                            rescuedByPhrase: rescuedByPhrase,
                        }};
                        candidates.push(cand);
                        if (excludeReason) continue;

                        // 抽出: 日付位置から次の日付パターン または1000文字
                        const restAfter = body.substring(d.end);
                        const nd = restAfter.match(nextDateRe);
                        let endOffset = 1000;
                        if (nd && nd.index < 1000) {{
                            endOffset = (d.end - d.idx) + nd.index;
                        }}
                        const text = body.substring(d.idx, d.idx + endOffset);
                        const fields = ["残業予定時間", "残業実績時間", "当月休暇実績時間"];
                        const fieldCount = fields.filter(k => text.includes(k)).length;
                        matches.push({{
                            idx: d.idx,
                            date: d.date,
                            text: text,
                            fieldCount: fieldCount,
                            distance: distance,
                        }});
                    }}
                    // 本日付の候補だけ抽出
                    const todayCands = candidates.filter(c =>
                        c.date === "{today_str}" || c.date === "{today_str_short}"
                    );
                    // 本日付の採用候補（除外理由なし）が存在するなら最優先で選ぶ
                    // → サイドバープレビューでfieldCount不足でも本日付を採用する。
                    //    fieldCount不足の場合は後段で「未送信＋警告通知」となる。
                    const todayMatches = matches.filter(m =>
                        m.date === "{today_str}" || m.date === "{today_str_short}"
                    );
                    let chosenMatch = null;
                    if (todayMatches.length > 0) {{
                        // 本日付の中で fieldCount が最大、同じなら最新位置(idx大)を採用
                        todayMatches.sort((a, b) => {{
                            if (a.fieldCount !== b.fieldCount) return b.fieldCount - a.fieldCount;
                            return b.idx - a.idx;
                        }});
                        chosenMatch = todayMatches[0];
                    }} else if (matches.length > 0) {{
                        matches.sort((a, b) => {{
                            if (a.fieldCount !== b.fieldCount) return b.fieldCount - a.fieldCount;
                            return b.idx - a.idx;
                        }});
                        chosenMatch = matches[0];
                    }}
                    // 全体（他人含む）の最新日付を計算
                    // Teamsが同期できているかの判定指標
                    let overallLatestDate = null;
                    for (const d of dates) {{
                        // YYYY/MM/DD 形式（ゼロ埋め）に正規化して比較
                        const parts = d.date.split("/");
                        const norm = parts[0] + "/" +
                                     parts[1].padStart(2, "0") + "/" +
                                     parts[2].padStart(2, "0");
                        if (!overallLatestDate || norm > overallLatestDate) {{
                            overallLatestDate = norm;
                        }}
                    }}
                    return {{
                        match: chosenMatch,
                        candidates: candidates,
                        todayCandidates: todayCands,
                        senderCount: senderPositions.length,
                        dateCount: dates.length,
                        senderPositions: senderPositions,
                        overallLatestDate: overallLatestDate,
                    }};
                }}
            """)

            # ── 詳細デバッグ: 全日付候補と各々の判定理由をログ ─────────────
            log(f"検出統計: 全日付出現={my_latest['dateCount']}件, MY_NAME出現={my_latest['senderCount']}件")
            log(f"MY_NAME出現位置(idx): {my_latest.get('senderPositions', [])}")
            today_cands = my_latest.get("todayCandidates", [])
            log(f"本日({today_str}/{today_str_short})の日付候補: {len(today_cands)}件")
            for i, c in enumerate(today_cands):
                status = c.get("excludeReason") or ("✅採用候補(文言救済)" if c.get("rescuedByPhrase") else "✅採用候補")
                log(f"  本日候補[{i}] 日付={c['date']} idx={c['idx']} 距離={c['distance']} → {status}")
                if c.get("betweenPreview"):
                    log(f"           MY_NAME〜日付の間: {c['betweenPreview']}")
            # 全体の末尾も参考表示
            log(f"全候補末尾12件:")
            for i, c in enumerate(my_latest["candidates"][-12:]):
                status = c.get("excludeReason") or ("✅採用候補(文言救済)" if c.get("rescuedByPhrase") else "✅採用候補")
                log(f"  候補 日付={c['date']} idx={c['idx']} 距離={c['distance']} → {status}")

            match = my_latest.get("match")
            if not match:
                log(f"自分（{MY_NAME}）の残業申請メッセージが本文中に見つかりませんでした")
                return None

            msg_text    = match["text"]
            msg_date    = match["date"]
            field_count = match["fieldCount"]
            log(f"自分の最新残業申請を検出: 日付={msg_date}, フィールド数={field_count}/3")

            # フィールド不足のまま送信すると他人投稿の混入や不完全送信の恐れがあるため、
            # 必ず 3/3 揃っていることを確認する
            if field_count < 3:
                # 本日付が見つかったがフィールド不足 = サイドバープレビューのみ取得できた状態
                # この場合、Teams本文側の同期が遅延している可能性が高いため、
                # ユーザーに手動入力を促す urgent 通知を出す
                is_today_msg = (msg_date == today_str or msg_date == today_str_short)
                log(f"[スキップ] フィールドが不足しています（{field_count}/3）。"
                    "Teams上の該当メッセージがまだ完全に描画されていない可能性があります。"
                    "次回実行で再試行します。")
                if is_today_msg:
                    log(f"本日({msg_date})のメッセージは検出されたものの本文側に届いていません。")
                    notify_urgent(
                        "MyTim 残業申請 ⚠ Teams同期遅延",
                        f"本日({msg_date})の残業申請投稿は検出されましたが、\n"
                        f"Teams Web本文への同期が遅延しています（{field_count}/3 フィールドのみ取得）。\n\n"
                        "対処方法:\n"
                        "1) 数分後にもう一度 MyTim_残業申請.lnk を実行\n"
                        "2) または python setup.py で Teams を再同期\n"
                        "3) どちらもダメなら MyTim を直接ブラウザで開いて手動入力:\n"
                        "   https://whm.accenture.com/mytim/secure/punchClock",
                    )
                return None

            # 必須フィールドが揃っていることも確認（保険）
            if "残業予定時間" not in msg_text or "残業実績時間" not in msg_text:
                log("[スキップ] 残業予定時間/残業実績時間のいずれかが欠落。次回実行で再試行します。")
                return None

            safe_msg = msg_text.replace('\xa0', ' ')
            log(f"rawメッセージ(自分): {safe_msg[:120].replace(chr(10), '|')}...")
            clean = clean_overtime_message(safe_msg)
            log(f"整形後(自分): {clean.replace(chr(10), ' | ')}")

            if not message_is_today(clean):
                log(f"自分の最新メッセージは {msg_date} で本日ではないため却下します")
                # Teamsの同期状態を「全体（他人含む）の最新日付」で判断する。
                # 他人含む最新が直近3日以内なら Teams は正常に同期されているとみなす
                # （金曜→月曜の週末ギャップや、誰も投稿しない日があっても OK）
                # それより古い場合のみ「再サインインが必要」と判定。
                overall_latest = my_latest.get("overallLatestDate")
                log(f"Teams全体の最新日付（他人含む）: {overall_latest}")
                teams_synced = False
                days_old_overall = None
                if overall_latest:
                    try:
                        parts = overall_latest.split("/")
                        oldate = date(int(parts[0]), int(parts[1]), int(parts[2]))
                        days_old_overall = (today_jst() - oldate).days
                        # 3日以内に誰かの投稿があれば同期OK（週末ギャップ吸収）
                        teams_synced = days_old_overall <= 3
                        log(f"Teams全体の最新は{days_old_overall}日前 → "
                            f"{'同期OK（警告抑制）' if teams_synced else '同期遅延の可能性'}")
                    except (ValueError, IndexError):
                        pass

                # 本日中に既に警告を出していれば再表示しない
                state_now = load_state()
                today_iso = today_jst().isoformat()
                already_warned = state_now.get("last_warning_date") == today_iso

                if teams_synced:
                    log("Teamsは同期されているため、警告通知は出しません。")
                elif already_warned:
                    log("本日は既に警告通知済みのため、MessageBoxはスキップします。")
                else:
                    # 警告条件: Teams全体も4日以上更新が無く、本日初回の警告
                    log(f"[警告] Teams全体の最新が{days_old_overall}日前で、新しい投稿が確認できません。")
                    log("Teamsセッション切れの可能性があるため警告を表示します。")
                    notify_urgent(
                        "MyTim残業報告 ⚠ Teams再サインインが必要",
                        f"Teamsの最新投稿（他人含む）も{days_old_overall}日前のままで、"
                        "新しい投稿が取得できていません。\n\n"
                        "セッションが切れている可能性があります。\n"
                        "以下を実行してTeamsに再サインインしてください:\n\n"
                        "  python setup.py\n\n"
                        "完了後、もう一度 overtime.py を実行してください。",
                    )
                    # 本日の警告済みフラグを保存
                    state_now["last_warning_date"] = today_iso
                    save_state(state_now)
                return None

            return clean

        except Exception as e:
            log(f"Teams取得エラー: {e}\n{traceback.format_exc()}")
            return None
        finally:
            await ctx.close()


async def _submit_on_page(page, hours: str, reason: str) -> bool:
    """MyTim フォームへの入力・送信（ページオブジェクト渡し）"""
    try:
        await page.wait_for_timeout(2_000)

        # ── 「標準労働時間超過報告」ボタンクリック ──
        # Playwrightネイティブclickの方がReactイベントに確実に届くので優先
        clicked = False
        try:
            btn = page.locator("button:has-text('標準労働時間超過報告'), "
                               "[role='button']:has-text('標準労働時間超過報告')").first
            if await btn.count() > 0:
                await btn.click(timeout=5_000)
                clicked = True
        except Exception as e:
            log(f"ネイティブclick失敗、evaluate にフォールバック: {str(e)[:80]}")
        if not clicked:
            clicked = await page.evaluate("""
                () => {
                    const btn = [...document.querySelectorAll('*')].find(
                        el => el.childElementCount === 0
                          && el.textContent.trim() === '標準労働時間超過報告'
                    );
                    if (btn) { btn.click(); return true; }
                    return false;
                }
            """)
        if not clicked:
            screenshot_path = BASE_DIR / "mytim_debug.png"
            await page.screenshot(path=str(screenshot_path), full_page=True)
            log(f"「標準労働時間超過報告」ボタンが見つかりません。スクリーンショット: {screenshot_path}")
            return False
        await page.wait_for_timeout(2_500)

        # ── フォームダイアログが開くのを待機 ──
        # 単に「標準労働時間超過報告」テキストがあるだけでは不十分
        # (ボタンそのものが同テキストを持つため)。モーダル/ダイアログ内の
        # 「報告」ボタンが可視になることで、フォーム本体の表示を確認する。
        try:
            await page.locator("button:has-text('報告')").last.wait_for(
                state="visible", timeout=10_000
            )
        except Exception:
            # 旧ロジックへフォールバック
            await page.wait_for_selector("text=標準労働時間超過報告", timeout=10_000)
        log("フォームが開きました")
        await page.wait_for_timeout(1_500)

        # ── 入力対象を厳密に特定 ──
        # ページ全体の input/textarea から取ると打刻画面側の要素を誤って
        # 掴む可能性がある。可視状態の最後の数値/テキスト入力に絞る。
        candidates_js = """
            () => {
                const inputs = [...document.querySelectorAll('input')].filter(el => {
                    if (!el.offsetParent) return false;  // 非表示除外
                    const t = (el.type || '').toLowerCase();
                    return t === 'text' || t === 'number' || t === '' || t === 'tel';
                });
                const textareas = [...document.querySelectorAll('textarea')].filter(
                    el => el.offsetParent
                );
                return {
                    inputCount: inputs.length,
                    textareaCount: textareas.length,
                };
            }
        """
        counts = await page.evaluate(candidates_js)
        log(f"可視input数={counts['inputCount']}, 可視textarea数={counts['textareaCount']}")

        # ── 時間入力（可視input の最後のもの） ──
        time_input = page.locator(
            "input[type='text']:visible, input[type='number']:visible, input:not([type]):visible"
        ).last
        try:
            await time_input.click(timeout=5_000)
            await page.wait_for_timeout(300)
            await time_input.press("Control+A", timeout=3_000)
            await time_input.press("Delete", timeout=3_000)
            await time_input.type(hours, delay=50, timeout=10_000)
        except Exception as e:
            log(f"時間inputの操作に失敗: {str(e)[:120]}")
            try:
                await time_input.fill(hours, timeout=10_000)
            except Exception as e2:
                log(f"時間input の fill もフォールバック失敗: {str(e2)[:120]}")
                raise

        # 入力結果を検証
        try:
            actual_value = await time_input.input_value(timeout=3_000)
            log(f"時間input の実際の値: '{actual_value}' (期待: '{hours}')")
            if actual_value != hours:
                log("[警告] 時間input の値が期待と異なる。再入力を試行")
                await time_input.press("Control+A")
                await time_input.press("Delete")
                await time_input.type(hours, delay=100)
                actual_value = await time_input.input_value()
                log(f"再入力後の値: '{actual_value}'")
                if actual_value != hours:
                    raise RuntimeError(f"時間input への入力失敗: 実際='{actual_value}', 期待='{hours}'")
        except Exception as ver_e:
            log(f"時間input値の検証でエラー: {str(ver_e)[:120]}")
            # 続行せず失敗扱いにする（EC1111等の送信エラーを防ぐため）
            raise
        log(f"報告時間: {hours}h （検証OK）")

        # ── 理由入力 ──
        reason_input = page.locator("textarea:visible").last
        try:
            await reason_input.click(timeout=5_000)
            await page.wait_for_timeout(300)
            await reason_input.press("Control+A", timeout=3_000)
            await reason_input.press("Delete", timeout=3_000)
            await reason_input.fill(reason, timeout=10_000)
        except Exception as e:
            log(f"理由textareaの操作に失敗、typeを試行: {str(e)[:120]}")
            try:
                await reason_input.type(reason, delay=10, timeout=20_000)
            except Exception as e2:
                log(f"理由textareaのtypeも失敗: {str(e2)[:120]}")
                raise
        log(f"報告理由: {reason[:30]}...")

        # ── 送信 ──
        submit_btn = page.locator("button:has-text('報告')").last
        await submit_btn.click(timeout=10_000)
        await page.wait_for_timeout(3_000)

        # ── 送信後のエラー検知 ──
        # MyTim は入力エラー時に EC1111 等のコードを画面上部に表示する
        try:
            body_text = await page.inner_text("body", timeout=5_000)
            import re as _re
            err_match = _re.search(r"EC\d{4}[:：]\s*([^\n]{3,100})", body_text)
            if err_match:
                err_msg = err_match.group(0)
                log(f"[ERROR] MyTim送信エラー検知: {err_msg}")
                await page.screenshot(path=str(BASE_DIR / "mytim_error.png"), full_page=True)
                notify(
                    "残業報告エラー ⚠ 送信失敗",
                    f"MyTimが送信を拒否しました:\n{err_msg[:100]}\n\n"
                    "MyTimを直接開いて手動入力してください。",
                )
                return False
        except Exception:
            pass

        await page.screenshot(path=str(BASE_DIR / "mytim_after_submit.png"), full_page=True)
        log("[OK] 残業超過報告 送信完了")
        notify("残業報告完了 ✓", f"標準労働時間超過報告を提出しました\n残業予定時間: {hours}h")
        return True

    except Exception as e:
        # エラー時はデバッグ用スクショを保存
        try:
            await page.screenshot(path=str(BASE_DIR / "mytim_error.png"), full_page=True)
        except Exception:
            pass
        log(f"MyTim報告エラー: {e}\n{traceback.format_exc()}")
        notify("残業報告エラー", str(e)[:80])
        return False


async def reauth_and_submit(hours: str, reason: str) -> bool:
    """セッション切れ時に Edge で再認証してから残業報告を送信する"""
    log("MyTimセッション切れ。Edgeで再認証を試みます...")
    SESSION_DIR.mkdir(exist_ok=True)

    async with async_playwright() as p:
        # 最初は画面外で起動（SSO/WAMで自動認証されればユーザーに気づかれない）
        ctx = await p.chromium.launch_persistent_context(
            str(SESSION_DIR),
            channel="msedge",
            headless=False,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--disable-features=msEdgeProfileSwitcher,AccountConsistencyService,IdentityConsistency,EdgeProfileSwitcherFREDialog",
                "--no-default-browser-check",
                "--no-first-run",
                "--disable-sync",
                # 画面外起動。サインインが必要な場合のみ後で中央へ移動
                *offscreen_args(),
            ],
        )
        page = await ctx.new_page()
        try:
            await page.goto(MYTIM_URL, timeout=60_000)

            if urlparse(page.url).netloc != MYTIM_HOST:
                # SSOで自動認証されず、ユーザーのサインインが必要
                # → Edgeウィンドウを画面中央に出して見えるようにする
                log("MyTimサインインが必要です。Edgeを画面中央に移動します。")
                moved = await move_browser_window_to_center(page)
                if not moved:
                    log("ウィンドウ移動に失敗しましたが処理続行（Edgeは画面外のままの可能性）")
                notify(
                    "MyTim サインインが必要 ⚠",
                    "残業報告のためEdgeを開きました\nMyTimにサインインしてください",
                )
                try:
                    await page.wait_for_function(
                        f"() => location.hostname === '{MYTIM_HOST}'",
                        timeout=300_000,
                    )
                except Exception:
                    notify("残業報告エラー ⚠", "ログインがタイムアウトしました\nsetup.pyを実行してください")
                    return False

            try:
                await page.wait_for_load_state("networkidle", timeout=15_000)
            except Exception:
                pass
            await page.wait_for_timeout(3_000)

            result = await _submit_on_page(page, hours, reason)
            await ctx.storage_state(path=str(STORAGE_FILE))
            return result

        except Exception as e:
            log(f"再認証エラー: {e}\n{traceback.format_exc()}")
            notify("残業報告エラー", str(e)[:80])
            return False
        finally:
            await ctx.close()


async def submit_overtime_report(hours: str, reason: str) -> bool:
    """MyTim の標準労働時間超過報告フォームを送信する"""
    if not STORAGE_FILE.exists():
        # storage.json がなければ直接 Edge 再認証へ
        return await reauth_and_submit(hours, reason)

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=[
                "--use-system-default-certificate-store",
                "--disable-blink-features=AutomationControlled",
            ],
        )
        ctx = await browser.new_context(storage_state=str(STORAGE_FILE))
        page = await ctx.new_page()
        try:
            log("MyTimに接続中...")
            # 一時的ネットワークエラー対策: 最大3回リトライ
            last_err = None
            navigated = False
            for nav_attempt in range(3):
                try:
                    await page.goto(MYTIM_URL, timeout=45_000)
                    await page.wait_for_load_state("networkidle", timeout=20_000)
                    navigated = True
                    break
                except Exception as e:
                    last_err = e
                    log(f"MyTim接続試行 {nav_attempt + 1}/3 失敗: {str(e)[:120]}")
                    if nav_attempt < 2:
                        wait_sec = (nav_attempt + 1) * 5
                        log(f"  {wait_sec}秒待機してリトライします")
                        await page.wait_for_timeout(wait_sec * 1000)
            if not navigated:
                # 全てのリトライが失敗した場合、reauth 経路で再試行
                log("MyTim接続が3回失敗 → Edge再認証経路に切り替え")
                await ctx.close()
                await browser.close()
                return await reauth_and_submit(hours, reason)

            # URL判定に加え、ページ本文に Session Timeout 表示が無いかも確認する
            # (URLは MyTim のままだが、画面はセッション切れページを返すケースがある)
            session_timed_out = False
            try:
                body_text = await page.inner_text("body", timeout=5_000)
                if any(k in body_text for k in [
                    "Session Timeout",
                    "Session timeout",
                    "セッションがタイムアウト",
                    "再度ログインしてください",
                ]):
                    session_timed_out = True
                    log("MyTim画面に Session Timeout を検知")
            except Exception:
                pass

            if urlparse(page.url).netloc != MYTIM_HOST or session_timed_out:
                # セッション切れ → Edge で自動再認証
                log(f"セッション切れ検知（URL: {page.url[:80]} / timeout={session_timed_out}）")
                await ctx.close()
                await browser.close()
                return await reauth_and_submit(hours, reason)

            return await _submit_on_page(page, hours, reason)

        except Exception as e:
            log(f"MyTim報告エラー: {e}\n{traceback.format_exc()}")
            notify("残業報告エラー", str(e)[:80])
            return False
        finally:
            try:
                await ctx.close()
                await browser.close()
            except Exception:
                pass


async def run(dry_run: bool = False):
    # 実行タイミング（曜日・時間帯）はタスクスケジューラ側で制御するため、
    # スクリプト内でのチェックは行わない。手動実行も常に動作する。

    state = load_state()
    today = today_jst().isoformat()

    if not dry_run and state.get("last_report_date") == today:
        log("本日の残業報告は送信済みです。スキップします。")
        return

    message = await get_teams_message()
    if not message:
        return

    import hashlib
    msg_hash = hashlib.md5(message.encode()).hexdigest()
    if not dry_run and msg_hash == state.get("last_message_hash"):
        log("新しいメッセージはありません。スキップします。")
        return

    match = HOURS_PATTERN.search(message)
    if not match:
        log("「残業予定時間：」が見つかりませんでした")
        return
    hours = match.group(1)

    if dry_run:
        log(f"[DRY-RUN] 送信予定 残業予定時間: {hours}h")
        log(f"[DRY-RUN] 送信予定 報告理由:\n{message}")
        log("[DRY-RUN] MyTimへの送信はスキップしました")
        return

    log(f"新しい残業申請を検出: {hours}h")

    success = await submit_overtime_report(hours, message)

    if success:
        state["last_report_date"] = today
        state["last_message_hash"] = msg_hash
        save_state(state)


if __name__ == "__main__":
    # --force は後方互換のため受け取るがロジック上は無効（時間帯チェックを廃止したため）
    dry_run = "--dry-run" in sys.argv
    mode = "（ドライラン）" if dry_run else ""
    log(f"=== 残業報告チェック開始{mode} ===")
    try:
        asyncio.run(run(dry_run=dry_run))
    except Exception as e:
        log(f"[FATAL] {e}\n{traceback.format_exc()}")
    log("=== 残業報告チェック終了 ===")
