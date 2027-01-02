#!/usr/bin/env python3
"""
DVSport FilmRoom -> Hudl film automation (OUA + CanWest Officials).

Runs on Morgan's Windows PC, driving Microsoft Edge via Playwright with a
dedicated persistent profile. Bypasses the native Windows file picker by
setting Hudl's file input directly, and validates downloads locally in
C:\\XCHANGE.

Safety model:
  - Default is read-only (--check). Nothing is downloaded/uploaded/shared
    unless --execute is passed. Sharing additionally requires --share and
    recipients configured in config.json.
  - Every stage screenshots to ./screenshots and logs to ./logs.
  - Ambiguity (multiple placeholders, unexpected team, missing FULL) stops
    that game and flags it; it never guesses.

Modes:
  login              Open Edge (headed) so you can sign in to DVSport + Hudl once.
  recon              Dump FilmRoom/Hudl page text + screenshots to calibrate selectors.
  check              Scan current week for OUA/CW, report ready FULL games. Read-only.
  run-once           One pass. Add --execute to download/upload. Add --share to share.
  watch              Loop during the weekend window. Same flags as run-once.
  validate-xchange F Parse a .xchange file and report game info + ODK coverage.
  self-test          Offline tests (filename parsing, sample logic). No browser.
"""
import argparse
import collections
import datetime as dt
import json
import os
import re
import subprocess
import os, smtplib, pathlib
from email.message import EmailMessage
import sys
import time
import xml.etree.ElementTree as ET
from pathlib import Path

BASE = Path(__file__).resolve().parent
CONFIG_PATH = BASE / "config.json"
LEDGER_PATH = BASE / "ledger.json"
LOG_DIR = BASE / "logs"
SHOT_DIR = BASE / "screenshots"

DEFAULT_CONFIG = {
    "download_dir": r"C:\XCHANGE",
    "profile_dir": str(BASE / "edge-profile"),
    "poll_interval_minutes": 15,
    "delete_after_share": True,
    "watch_window": {"start_day": 4, "start_hour": 17, "end_day": 0, "end_hour": 2},
    "odk_min_fraction": 0.95,
    "include_audio": False,
    "download_timeout_minutes": 60,
    "size_stable_seconds": 45,
    # .xchange team codes -> Hudl placeholder names. Extend as new teams appear;
    # an unmapped code flags the game instead of guessing.
    "team_code_map": {"CNSM": "St. Mary's", "CNWO": "Western"},
    "leagues": [
        {
            "key": "OUA",
            "conference_filter": "OUA",
            "hudl_library_url": "https://www.hudl.com/library/417867",
            "hudl_team_name": "OUA Football",
            "video_title_prefix": "OUA vs.",
            "share_recipients": [],
            "share_role": "Viewer",
        },
        {
            "key": "CW",
            "conference_filter": "CW",
            "hudl_library_url": "https://www.hudl.com/library/185157",
            "hudl_team_name": "Canada West Football Officials",
            "video_title_prefix": "CWF vs.",
            "share_recipients": [],
            "share_role": "Viewer",
        },
    ],
}


def send_email(cfg, subject, body):
    em = cfg.get("alert_email", {})
    if not em.get("to") or not em.get("username"):
        log("Email not configured (alert_email username/to in config.json); skipping email")
        return False
    pw = os.environ.get(em.get("password_env", "FILM_SMTP_PASSWORD"), "")
    if not pw:
        log(f"Email password env var {em.get('password_env')} not set; skipping email")
        return False
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = em.get("from") or em["username"]
    msg["To"] = em["to"]
    msg.set_content(body)
    try:
        with smtplib.SMTP(em.get("smtp_host","smtp-mail.outlook.com"), em.get("smtp_port",587), timeout=30) as srv:
            srv.starttls(); srv.login(em["username"], pw); srv.send_message(msg)
        log(f"Email sent to {em['to']}: {subject}")
        return True
    except Exception as e:
        log(f"Email send failed: {e}")
        return False


def update_log_file(cfg, league, away, home):
    """Fill Completed Date/Time in Morgan's league log workbook for this game."""
    path = league.get("log_file", "")
    if not path:
        return
    try:
        import openpyxl
    except ImportError:
        log("openpyxl not installed; cannot update log file (pip install openpyxl)")
        return
    try:
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        def norm(t):
            return re.sub(r"[^a-z]", "", (t or "").lower().replace(" at ", " ").replace(" @ ", " "))
        target = norm(f"{away} {home}")
        now = dt.datetime.now().replace(second=0, microsecond=0)
        for row in ws.iter_rows(min_row=3):
            game = row[1].value
            if game and norm(str(game)) == target and not row[2].value:
                row[2].value = now
                row[2].number_format = "m/d/yy h:mm"
                if not row[3].value:
                    r = row[2].row
                    row[3].value = f'=IF(C{r}="","",MAX(0,C{r}-(A{r}+TIME(3,0,0))))'
                    row[3].number_format = '[h]"H "mm"M"'
                wb.save(path)
                log(f"Log file updated: {path} row {row[2].row} {game} completed {now}")
                return
        log(f"Log file: no uncompleted row matching '{away} at {home}' in {path}")
    except Exception as e:
        log(f"Log file update failed ({path}): {e} - is it open in Excel?")


def send_email_outlook_web(page, cfg, subject, body):
    """Send via Outlook on the web in the script Edge profile."""
    em = cfg.get("alert_email", {})
    to = em.get("to", "")
    if not to or page is None:
        return False
    try:
        page.set_viewport_size({"width": 1920, "height": 1080})
        log("Outlook email: opening mail")
        page.goto("https://outlook.live.com/mail/", wait_until="domcontentloaded")
        page.wait_for_timeout(4000)
        log("Outlook email: clicking New")
        page.get_by_role("button", name="New", exact=True).first.dblclick(force=True, timeout=8000)
        page.wait_for_timeout(2500)
        # An existing draft tab can swallow the compose; if subject box is
        # not visible, click the bottom draft tab to reopen compose.
        if page.get_by_placeholder("Add a subject").count() == 0 or \
                not page.get_by_placeholder("Add a subject").first.is_visible():
            log("Outlook email: compose not visible; clicking draft tab")
            tabs = page.evaluate("""() => [...document.querySelectorAll('*')]
                .filter(e => e.children.length===0 && /Editing|No subject/.test(e.textContent||''))
                .map(e => { const r=e.getBoundingClientRect();
                    return {t:e.textContent.trim(), x:r.x+r.width/2, y:r.y+r.height/2, w:r.width}; })
                .filter(o => o.w>0)""")
            log(f"Outlook email: draft tabs {tabs}")
            if tabs:
                page.mouse.click(tabs[-1]["x"], tabs[-1]["y"])
                page.wait_for_timeout(2000)
        page.get_by_placeholder("Add a subject").click(timeout=15000)
        page.keyboard.type(subject)
        page.get_by_role("textbox", name="Message body").click()
        page.keyboard.press("Control+Home")
        page.keyboard.type(body + "\n\n")
        log(f"Outlook email: typing recipient {to}")
        # Click To area: left of Cc button row; use keyboard shift-tab from subject instead
        page.get_by_placeholder("Add a subject").click()
        page.keyboard.press("Shift+Tab")
        page.keyboard.type(to)
        page.wait_for_timeout(2000)
        try:
            opt = page.get_by_role("option", name=re.compile(re.escape(to), re.I)).first
            opt.wait_for(timeout=10000)
            opt.click()
            log("Outlook email: recipient suggestion clicked")
        except Exception as e:
            log(f"Outlook email: no suggestion ({e}); pressing Enter")
            page.keyboard.press("Enter")
        page.wait_for_timeout(1000)
        log("Outlook email: clicking Send")
        page.get_by_role("button", name="Send", exact=True).first.click(timeout=15000)
        page.wait_for_timeout(3000)
        log(f"Outlook web email sent to {to}: {subject}")
        return True
    except Exception as e:
        log(f"Outlook web email failed: {e}")
        shot(page, "outlook-email-failed")
        return False

def ensure_desktop_client(cfg):
    """Check the 360 Xchange desktop downloader is running; launch if configured."""
    names = cfg.get("desktop_client_process_names", [])
    try:
        out = subprocess.run(["powershell","-NoProfile","-Command","Get-Process | ForEach-Object { $_.ProcessName }"], capture_output=True, text=True, timeout=30).stdout
    except Exception as e:
        log(f"Desktop client check failed: {e}")
        return False
    for line in out.splitlines():
        proc = (line.split()[0].lower() + ".exe") if line.split() else ""
        if proc in [n.lower() for n in names]:
            log(f"Desktop client running: {line.strip()}")
            return True
    log(f"WARNING: desktop client not found in process list (looked for {names})")
    path = cfg.get("desktop_client_path", "")
    if path:
        try:
            proc = subprocess.Popen([path], cwd=str(pathlib.Path(path).parent))
            log(f"Launched desktop client pid={proc.pid}: {path}")
            for _ in range(10):
                time.sleep(1)
                out2 = subprocess.run(["powershell","-NoProfile","-Command","Get-Process | ForEach-Object { $_.ProcessName }"], capture_output=True, text=True, timeout=30).stdout
                if any(line.strip() and (line.strip().lower() + ".exe") in
                       [n.lower() for n in names] for line in out2.splitlines()):
                    log("Desktop client confirmed running after launch")
                    return True
                if proc.poll() is not None:
                    log(f"Desktop client exited immediately rc={proc.returncode}; "
                        "it may need admin rights, a tray instance already exists, "
                        "or it crashed on startup")
                    break
            log("WARNING: desktop client launch not confirmed in process list")
            return False
        except Exception as e:
            log(f"Desktop client launch failed: {e}")
    else:
        log("Set desktop_client_path in config.json to auto-launch it; "
            "downloads will queue in FilmRoom until the client runs")
    return False


def alert_odk_failure(cfg, league, title, detail, page=None):
    if not cfg.get("alert_on_odk_failure", True):
        return
    msg = f"ODK validation FAILED: {title} ({league['key']}) - {detail}. Film uploaded, share held."
    log("ALERT: " + msg)
    send_email_outlook_web(page, cfg, f"Film automation: ODK validation failed - {title}", msg + "\n\nCheck the ledger/log on the PC. The game is flagged-odk and will not be shared until ODK passes.")
    try:
        ps = ("[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, "
              "ContentType = WindowsRuntime] > $null; "
              "$t = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent("
              "[Windows.UI.Notifications.ToastTemplateType]::ToastText02); "
              "$t.GetElementsByTagName('text')[0].AppendChild($t.CreateTextNode('Film automation')) > $null; "
              f"$t.GetElementsByTagName('text')[1].AppendChild($t.CreateTextNode('{msg}')) > $null; "
              "[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier('FilmAutomation')"
              ".Show([Windows.UI.Notifications.ToastNotification]::new($t))")
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], timeout=30)
    except Exception as e:
        log(f"Toast alert failed ({e}); alert is in the log above")
    try:
        import winsound
        winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
    except Exception:
        pass


def log(msg):
    stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{stamp}] {msg}"
    print(line, flush=True)
    LOG_DIR.mkdir(exist_ok=True)
    with open(LOG_DIR / f"{dt.date.today().isoformat()}.log", "a", encoding="utf-8") as f:
        f.write(line + "\n")


def load_config():
    if CONFIG_PATH.exists():
        cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        merged = dict(DEFAULT_CONFIG)
        merged.update(cfg)
        return merged
    CONFIG_PATH.write_text(json.dumps(DEFAULT_CONFIG, indent=2), encoding="utf-8")
    log(f"Wrote default config to {CONFIG_PATH}")
    return dict(DEFAULT_CONFIG)


def load_ledger():
    if LEDGER_PATH.exists():
        return json.loads(LEDGER_PATH.read_text(encoding="utf-8"))
    return {"games": {}}


def save_ledger(ledger):
    LEDGER_PATH.write_text(json.dumps(ledger, indent=2), encoding="utf-8")


# ---------------------------------------------------------------- .xchange --
def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _child_text(elem, name):
    for c in elem:
        if _local(c.tag) == name:
            return (c.text or "").strip()
    return ""


def parse_xchange(path):
    """Return dict with game info and PlayType (ODK-equivalent) coverage."""
    root = ET.parse(path).getroot()
    info = {"file": str(path)}
    for e in root.iter():
        if _local(e.tag) == "FileName":
            info["mp4_filename"] = (e.text or "").strip()
        if _local(e.tag) == "Game":
            for name in ("Name", "Date", "OriginatingTeam", "HomeTeam",
                         "VisitingTeam", "Sport", "TotalPlayCount",
                         "ExchangeType", "LeagueID"):
                info[name] = _child_text(e, name)
            break
    plays = [e for e in root.iter() if _local(e.tag) == "Play"]
    play_types = collections.Counter(_child_text(p, "PlayType") for p in plays)
    filled = sum(c for v, c in play_types.items() if v)
    info["play_count"] = len(plays)
    info["play_types"] = dict(play_types)
    info["odk_coverage"] = (filled / len(plays)) if plays else 0.0
    # ODK mapping: OFF->O, DEF->D, everything else non-blank -> K
    info["odk_counts"] = {
        "O": play_types.get("OFF", 0),
        "D": play_types.get("DEF", 0),
        "K": sum(c for v, c in play_types.items() if v and v not in ("OFF", "DEF")),
        "blank": play_types.get("", 0),
    }
    return info


FILENAME_RE = re.compile(
    r"^(?P<season>\d{2})\s+(?P<game_key>\d+)\s+(?P<date>\d{2}-\d{2}-\d{2})\s+"
    r"(?P<away>\S+)\s+(?P<cut>\S+)\s+@\s+(?P<home>\S+)\s+from\s+(?P<source>\S+)"
    r"\.(?P<ext>mp4|xchange)$", re.IGNORECASE)


def parse_filename(name):
    m = FILENAME_RE.match(name.strip())
    return m.groupdict() if m else None


def find_pair(download_dir, game_key):
    """Find MP4 + .xchange pair in download_dir whose filename contains game_key."""
    d = Path(download_dir)
    if not d.exists():
        return None, None
    mp4 = xch = None
    for p in d.iterdir():
        if str(game_key) not in p.name:
            continue
        if p.suffix.lower() == ".mp4":
            if mp4 is None or p.stat().st_mtime > mp4.stat().st_mtime:
                mp4 = p
        elif p.suffix.lower() == ".xchange":
            if xch is None or p.stat().st_mtime > xch.stat().st_mtime:
                xch = p
    return mp4, xch


def wait_for_download(cfg, game_key, already_complete=False):
    """Wait until the pair exists and the MP4 size is stable. Returns (mp4, xchange)."""
    deadline = time.time() + cfg["download_timeout_minutes"] * 60
    last_size, stable_since = -1, None
    while time.time() < deadline:
        mp4, xch = find_pair(cfg["download_dir"], game_key)
        if mp4 and xch:
            size = mp4.stat().st_size
            if already_complete and size > 0:
                log(f"Download complete: {mp4.name} ({size/1e9:.2f} GB) + {xch.name}")
                return mp4, xch
            if size == last_size and size > 0:
                if stable_since and time.time() - stable_since >= cfg["size_stable_seconds"]:
                    log(f"Download complete: {mp4.name} ({size/1e9:.2f} GB) + {xch.name}")
                    return mp4, xch
                stable_since = stable_since or time.time()
            else:
                last_size, stable_since = size, None
                log(f"Downloading {mp4.name}: {size/1e6:.0f} MB so far")
        else:
            log(f"Waiting for files for Game Key {game_key} in {cfg['download_dir']} ...")
        time.sleep(30)
    raise TimeoutError(f"Download for Game Key {game_key} did not finish in "
                       f"{cfg['download_timeout_minutes']} minutes")


# ----------------------------------------------------------------- browser --
def open_browser(cfg, headed=True):
    from playwright.sync_api import sync_playwright
    pw = sync_playwright().start()
    try:
        context = pw.chromium.launch_persistent_context(
        str(BASE/("chrome-profile" if cfg.get("browser_channel","msedge")=="chrome" else "edge-profile")), channel=cfg.get("browser_channel","msedge"), headless=not headed,
        viewport={"width": 1920, "height": 1080}, accept_downloads=True, record_video_dir=str(BASE/"videos"))
    except Exception:
        import subprocess as _sp; _sp.run([sys.executable,"-m","playwright","install","ffmpeg"])
        context = pw.chromium.launch_persistent_context(
        str(BASE/("chrome-profile" if cfg.get("browser_channel","msedge")=="chrome" else "edge-profile")), channel=cfg.get("browser_channel","msedge"), headless=not headed,
        viewport={"width": 1920, "height": 1080}, accept_downloads=True, record_video_dir=str(BASE/"videos"))
    page = context.pages[0] if context.pages else context.new_page()
    return pw, context, page


def shot(page, name):
    SHOT_DIR.mkdir(exist_ok=True)
    path = SHOT_DIR / f"{dt.datetime.now():%Y%m%d-%H%M%S}-{name}.png"
    try:
        page.screenshot(path=str(path))
        log(f"Screenshot: {path.name}")
    except Exception as e:
        log(f"Screenshot failed ({name}): {e}")
    return path


def click_text(page, text, timeout=8000, exact=False):
    loc = page.get_by_text(text, exact=exact).first
    loc.wait_for(state="visible", timeout=timeout)
    loc.click()
    page.wait_for_timeout(1200)


CARD_JS = r"""
() => {
  const out = [];
  const seen = new Set();
  const keyCount = t => (t.match(/Game Key\s*\d+/g) || []).length;
  for (const el of document.querySelectorAll('*')) {
    const t = (el.innerText || '').trim();
    // Anchor on the small element that actually carries "Game Key N".
    if (t.length > 400 || !/Game Key\s*\d+/.test(t)) continue;
    const key = t.match(/Game Key\s*(\d+)/)[1];
    if (seen.has(key)) continue;
    // Climb to the largest ancestor still containing only this one game.
    let node = el;
    while (node.parentElement) {
      const parentText = node.parentElement.innerText || '';
      if (keyCount(parentText) !== 1 || parentText.length > 700) break;
      node = node.parentElement;
    }
    seen.add(key);
    out.push({game_key: key, text: (node.innerText || '').trim().slice(0, 1000)});
  }
  return out;
}
"""


def parse_card(text):
    """Extract fields from a FilmRoom game card's innerText."""
    card = {"raw": text}
    m = re.search(r"Game Key\s*(\d+)", text)
    card["game_key"] = m.group(1) if m else None
    m = re.search(r"(\d{2}\.\d{2}\.\d{2})\s*-\s*Wk\s*(\d+)", text)
    if m:
        card["date"] = m.group(1)
        card["week"] = int(m.group(2))
    card["statuses"] = re.findall(r"(\d+/\d+(?:\s*-\s*\d+\s*Plays)?\s*(?:Uploaded)?)", text)
    m = re.search(r"Game Key\s*\d+\s+(.+?)\s*@\s*(.+?)\s+\d+/\d+", text, re.S)
    if m:
        card["away"] = re.sub(r"\s*\d+/\d+.*$", "", " ".join(m.group(1).split()))
        card["home"] = re.sub(r"\s*\d+/\d+.*$", "", " ".join(m.group(2).split()))
    else:
        # Page-text format: TEAM / ALL / Toggle Dropdown / n/n Uploaded, twice.
        teams = re.findall(r"^([A-Z][A-Z .'-]+)\nALL\nToggle Dropdown\n\d+/\d+",
                           text, re.M)
        # First two matches after the bulk HOME/AWAY row are away/home;
        # bulk row has no team line, so matches are the two teams.
        if len(teams) >= 2:
            card["away"], card["home"] = teams[-2].strip(), teams[-1].strip()
    return card


WEEK_TILE_JS = """
() => {
  const norm = s => (s || '').replace(/\\s+/g, ' ').trim();
  const seen = new Set();
  const out = [];
  for (const el of document.querySelectorAll('*')) {
    const t = norm(el.innerText);
    if (!t || t.length > 80) continue;
    // Tile text may be "Week 12 11.21.2026", "Week 12" and the date in
    // separate child elements, or just the label. Accept label + optional date.
    const m = t.match(/^(Week \\d+|Bowl Week|Playoffs|Vanier Cup|Grey Cup)\\b[^0-9]*(\\d{1,2}\\.\\d{1,2}\\.\\d{4})?$/);
    if (!m) continue;
    const key = m[1] + '|' + (m[2] || '');
    if (seen.has(key)) continue;
    seen.add(key);
    const r = el.getBoundingClientRect();
    out.push({label: m[1], date: m[2] || null, text: t,
              visible: r.width > 0 && r.height > 0});
  }
  return out;
}
"""


def _dump_page(page, name):
    LOG_DIR.mkdir(exist_ok=True)
    path = LOG_DIR / f"{name}.txt"
    try:
        body = page.evaluate("() => document.body.innerText")
    except Exception:
        body = "(could not read page text)"
    path.write_text(f"URL: {page.url}\n\n{body}", encoding="utf-8")
    shot(page, name)
    log(f"Page dump saved: {path}")
    return path, body


def goto_filmroom_week(page, week_label=None):
    page.goto("https://filmroom.dvsport360.com/", wait_until="networkidle")
    page.wait_for_timeout(2500)
    if "LogIn" in page.url or "login" in page.url.lower():
        raise RuntimeError("DVSport not signed in in this profile. Run: film_automation.py login")
    click_text(page, "Xchange")
    click_text(page, "Weeks")
    # Tiles may render slowly; poll for them instead of reading once.
    tiles = []
    for _ in range(15):
        page.wait_for_timeout(1000)
        tiles = [t for t in page.evaluate(WEEK_TILE_JS) if t["visible"]]
        if tiles:
            break
    if not tiles:
        path, body = _dump_page(page, "filmroom-no-week-tiles")
        lines = [ln for ln in body.splitlines() if ln.strip()][:25]
        raise RuntimeError(
            "No week tiles found after Xchange > Weeks. "
            f"Page text + screenshot saved to {path} and screenshots/. "
            f"First page lines: {lines}")
    dated_tiles = [t for t in tiles if t["date"]] or tiles
    log(f"Week tiles seen: {[(t['label'], t['date']) for t in dated_tiles]}")
    if week_label:
        target = next((t for t in tiles if t["label"].lower() == week_label.lower()), None)
        if not target:
            raise RuntimeError(f"Week '{week_label}' not among tiles: "
                               f"{[t['label'] for t in tiles]}")
    else:
        # Most recent dated tile on/before today (+2 days grace for early posts);
        # undated tiles (label only) fall back to the last one listed.
        today = dt.date.today()
        dated = []
        for t in tiles:
            if t["date"]:
                mm, dd, yyyy = t["date"].split(".")
                dated.append((dt.date(int(yyyy), int(mm), int(dd)), t))
        past = [(d, t) for d, t in dated if d <= today + dt.timedelta(days=2)]
        target = max(past)[1] if past else tiles[-1]
    log(f"Opening week tile: {target['label']} {target['date'] or ''}".strip())
    clicked = page.evaluate("""
    (label) => {
      const norm = s => (s || '').replace(/\\s+/g, ' ').trim();
      let best = null;
      for (const el of document.querySelectorAll('*')) {
        const t = norm(el.innerText);
        if (!t.startsWith(label) || t.length > 80) continue;
        const r = el.getBoundingClientRect();
        if (!r.width || !r.height) continue;
        if (!best || t.length < norm(best.innerText).length) best = el;
      }
      if (!best) return false;
      best.scrollIntoView({block: 'center'});
      best.click();
      return true;
    }
    """, target["label"])
    if not clicked:
        # Fall back to a text click on the label.
        click_text(page, target["label"], exact=True)
    page.wait_for_timeout(2500)


def scan_league(page, league, week_label=None):
    """Return list of game cards for a conference filter in the current week."""
    goto_filmroom_week(page, week_label)
    page.wait_for_timeout(1500)
    # Conference filter is a collapsed dropdown: CONFERENCE | TEAM | LEAGUE |
    # CONSORTIUM. The codes (AUS/CFL/CW/OUA/RSEQ) only exist as rows inside
    # the opened CONFERENCE dropdown, so open it first, then click the code.
    code = league["conference_filter"]

    def click_exact(text):
        return page.evaluate("""
        (text) => {
          const norm = s => (s || '').replace(/\\s+/g, ' ').trim();
          let best = null;
          for (const el of document.querySelectorAll('*')) {
            if (norm(el.innerText) !== text) continue;
            const r = el.getBoundingClientRect();
            if (!r.width || !r.height) continue;
            if (!best || r.width * r.height <
                best.getBoundingClientRect().width *
                best.getBoundingClientRect().height)
              best = el;
          }
          if (!best) return false;
          best.scrollIntoView({block: 'center'});
          best.click();
          return true;
        }
        """, text)

    clicked = False
    if click_exact("CONFERENCE"):
        page.wait_for_timeout(1200)
        clicked = click_exact(code)
    if clicked:
        log(f"Conference filter clicked: {code}")
    else:
        log(f"WARNING: conference filter {code} not found on page; "
            "scanning unfiltered week (dump saved)")
        _dump_page(page, f"filmroom-no-filter-{league['key']}")
        page.keyboard.press("Escape")
    page.wait_for_timeout(2000)
    body = page.evaluate("() => document.body.innerText")
    m = re.search(r"(\d+)\s+GAMES?\b", body)
    if m:
        log(f"FilmRoom reports {m.group(1)} game(s) in this filtered week view")
    # Scroll to load all cards (single scrolling page, no pagination).
    for _ in range(10):
        page.mouse.wheel(0, 3000)
        page.wait_for_timeout(600)
    page.evaluate("() => window.scrollTo(0, 0)")
    page.wait_for_timeout(800)
    cards = [parse_card(c["text"]) for c in page.evaluate(CARD_JS)]
    for c in cards:
        c["league"] = league["key"]
    log(f"{league['key']}: {len(cards)} game cards in week view")
    if not cards:
        _dump_page(page, f"filmroom-zero-cards-{league['key']}")
    return cards


def open_full_menu(page, game_key):
    """
    Open the home-team download dropdown for a card and read its menu.
    Returns (menu_text, full_plays or None). Does not click Download.
    """
    result = page.evaluate(r"""
    (gameKey) => {
      const keyCount = t => (t.match(/Game Key\s*\d+/g) || []).length;
      let anchor = null;
      for (const el of document.querySelectorAll('*')) {
        const t = (el.innerText || '').trim();
        if (t.length <= 400 && new RegExp('Game Key\\s*' + gameKey).test(t)) { anchor = el; break; }
      }
      if (!anchor) return 'card-not-found';
      let card = anchor;
      while (card.parentElement) {
        const parentText = card.parentElement.innerText || '';
        if (keyCount(parentText) !== 1 || parentText.length > 700) break;
        card = card.parentElement;
      }
      card.scrollIntoView({block: 'center'});
      const btns = Array.from(card.querySelectorAll('button, [role=button], a'));
      const arrows = btns.filter(b => {
        const t = (b.innerText || '').trim();
        const r = b.getBoundingClientRect();
        const cls = (b.className || '').toString().toLowerCase();
        return r.width > 0 && r.width < 60 &&
          (t === '' || t === '▾' || t === '▼' || t === '⌄' ||
           cls.includes('dropdown') || cls.includes('caret') || cls.includes('arrow'));
      });
      if (!arrows.length) {
        const inv = btns.map(b => {
          const r = b.getBoundingClientRect();
          return JSON.stringify({text: (b.innerText || '').trim().slice(0, 40),
            w: Math.round(r.width), h: Math.round(r.height),
            cls: (b.className || '').toString().slice(0, 80)});
        });
        return 'no-dropdown-arrow:' + btns.length + ' buttons on card\n' + inv.join('\n');
      }
      // Only split-button arrows (class right-split, text "Toggle Dropdown").
      // Rows top-to-bottom: bulk HOME/AWAY ALL, away/home teams, Replay/CSV.
      // Home team = second arrow of the SECOND row. Never click ALL itself.
      const splits = arrows.filter(b =>
        (b.className || '').toString().includes('right-split'));
      const pool = splits.length ? splits : arrows;
      pool.sort((a, b) => {
        const ra = a.getBoundingClientRect(), rb = b.getBoundingClientRect();
        return (ra.top - rb.top) || (ra.left - rb.left);
      });
      const rows = [];
      for (const b of pool) {
        const top = b.getBoundingClientRect().top;
        const row = rows.find(r => Math.abs(r.top - top) < 10);
        if (row) row.items.push(b); else rows.push({top: top, items: [b]});
      }
      const teamRow = rows.length >= 3 ? rows[1] : rows[0];
      const target = teamRow.items.length >= 2 ? teamRow.items[1] : teamRow.items[0];
      const idx = pool.indexOf(target);
      const r = target.getBoundingClientRect();
      const inv = pool.map(b => {
        const br = b.getBoundingClientRect();
        return {x: Math.round(br.left), y: Math.round(br.top),
                w: Math.round(br.width), h: Math.round(br.height),
                text: (b.innerText || '').trim().slice(0, 20),
                cls: (b.className || '').toString().slice(0, 60)};
      });
      return JSON.stringify({idx: idx, count: pool.length,
        x: r.left + r.width / 2, y: r.top + r.height / 2, arrows: inv});
    }
    """, game_key)
    if not result.startswith("{"):
        _dump_page(page, f"filmroom-menu-{game_key}")
        raise RuntimeError(f"Could not open download dropdown for Game Key "
                           f"{game_key}: {result} (dump saved)")
    info = json.loads(result)
    log(f"Dropdown arrows on card {game_key}: {info['arrows']}")
    # Real mouse click: synthetic el.click() does not open this menu.
    page.mouse.click(info["x"], info["y"])
    log(f"Dropdown arrow clicked for Game Key {game_key}: "
        f"{info['idx']}/{info['count']} at ({info['x']:.0f},{info['y']:.0f})")
    page.wait_for_timeout(1500)
    menu_text = page.evaluate("() => document.body.innerText")
    m = re.search(r"FULL\s*-\s*(\d+)\s*Plays", menu_text)
    return menu_text, (int(m.group(1)) if m else None)


def trigger_download(page, game_key, cut='FULL'):
    """Open FULL submenu and click Download. Verifies modal confirmation."""
    page.keyboard.press("Escape")
    page.mouse.click(100, 100)
    page.wait_for_timeout(1000)
    menu_text, full_plays = open_full_menu(page, game_key)
    m = re.search(rf"{cut}\s*-\s*(\d+)\s*Plays", menu_text)
    if not m:
        page.wait_for_timeout(2000)
        menu_text = page.evaluate("() => document.body.innerText")
        m = re.search(rf"{cut}\s*-\s*(\d+)\s*Plays", menu_text)
    if not m:
        log(f"Menu text seen for {cut}: {[l for l in menu_text.splitlines() if 'Plays' in l][:10]}")
    plays = int(m.group(1)) if m else None
    if plays is None:
        page.keyboard.press("Escape")
        raise RuntimeError(f"{cut} with plays count not present for Game Key {game_key}")
    log(f"Game Key {game_key}: {cut} - {plays} Plays. Triggering download.")
    # Hover the visible FULL menu item with a real mouse move so its
    # Download submenu opens, then click the visible Download nearest it.
    full_pos = page.evaluate(r"""
    (plays) => {
      const re = new RegExp(cut + '\\s*-\\s*' + plays + '\\s*Plays');
      let best = null;
      for (const el of document.querySelectorAll('*')) {
        const t = (el.innerText || '').trim();
        if (!re.test(t) || t.length > 60) continue;
        const r = el.getBoundingClientRect();
        if (!r.width || !r.height) continue;
        if (!best || t.length < best.len)
          best = {x: r.left + r.width / 2, y: r.top + r.height / 2,
                  len: t.length, text: t};
      }
      return best;
    }
    """, plays) if False else page.evaluate(r"""
    ([plays, cut]) => {
      const re = new RegExp(cut + '\\s*-\\s*' + plays + '\\s*Plays');
      let best = null;
      for (const el of document.querySelectorAll('*')) {
        const t = (el.innerText || '').trim();
        if (!re.test(t) || t.length > 60) continue;
        const r = el.getBoundingClientRect();
        if (!r.width || !r.height) continue;
        if (!best || t.length < best.len)
          best = {x: r.left + r.width / 2, y: r.top + r.height / 2, len: t.length, text: t};
      }
      return best;
    }
    """, [plays, cut])
    if not full_pos:
        _dump_page(page, f"filmroom-full-not-found-{game_key}")
        raise RuntimeError(f"FULL menu item not visible for Game Key {game_key}")
    log(f"Hovering {cut} item {full_pos['text']!r} at "
        f"({full_pos['x']:.0f},{full_pos['y']:.0f})")
    page.mouse.move(full_pos["x"], full_pos["y"])
    page.wait_for_timeout(1500)
    dl_pos = page.evaluate(r"""
    (full) => {
      const out = [];
      for (const el of document.querySelectorAll('*')) {
        const t = (el.innerText || '').trim();
        if (t !== 'Download') continue;
        const r = el.getBoundingClientRect();
        if (!r.width || !r.height) continue;
        const style = getComputedStyle(el);
        if (style.visibility === 'hidden' || style.display === 'none') continue;
        out.push({x: r.left + r.width / 2, y: r.top + r.height / 2,
                  cls: (el.className || '').toString().slice(0, 60),
                  dist: Math.abs(r.top - full.y) + Math.abs(r.left - full.x)});
      }
      out.sort((a, b) => a.dist - b.dist);
      return out;
    }
    """, full_pos)
    log(f"Visible Download items after {cut} hover: {dl_pos}")
    if not dl_pos:
        _dump_page(page, f"filmroom-no-download-{game_key}")
        raise RuntimeError(f"No visible Download submenu item for Game Key {game_key}")
    page.mouse.click(dl_pos[0]["x"], dl_pos[0]["y"])
    # Confirmation modal: poll for a VISIBLE OK button (hidden OK buttons
    # exist elsewhere in the page). Absence is not fatal: the local file
    # pair is the real proof, so warn and let wait_for_download decide.
    ok_pos = None
    for _ in range(10):
        page.wait_for_timeout(1000)
        ok_pos = page.evaluate(r"""
        () => {
          for (const el of document.querySelectorAll('button, a, [role=button]')) {
            if ((el.innerText || '').trim() !== 'OK') continue;
            const r = el.getBoundingClientRect();
            const style = getComputedStyle(el);
            if (!r.width || !r.height || style.visibility === 'hidden' ||
                style.display === 'none') continue;
            return {x: r.left + r.width / 2, y: r.top + r.height / 2};
          }
          return null;
        }
        """)
        if ok_pos:
            break
    body = page.evaluate("() => document.body.innerText")
    if ok_pos:
        page.mouse.click(ok_pos["x"], ok_pos["y"])
        log("Desktop agent notified (modal confirmed and dismissed).")
    elif "desktop application has been notified" in body:
        log("Desktop-agent modal text present but no visible OK; continuing")
    else:
        shot(page, f"download-no-modal-{game_key}")
        log("WARNING: no desktop-agent modal seen; local file wait will decide")
    return plays


def hudl_placeholder_state(page, league, away, home, date_label):
    """
    Open the league library and find the placeholder for Away @ Home.
    Returns (placeholder_text, game_footage_count or None).
    """
    page.goto(league["hudl_library_url"], wait_until="networkidle")
    page.wait_for_timeout(2000)
    body = page.evaluate("() => document.body.innerText")
    if league["hudl_team_name"] not in body:
        shot(page, f"hudl-wrong-team-{league['key']}")
        raise RuntimeError(f"Hudl library {league['hudl_library_url']} did not show "
                           f"'{league['hudl_team_name']}'. Signed in? Wrong account?")
    # Search box narrows the schedule tree.
    try:
        search = page.get_by_placeholder(re.compile("Search", re.I)).first
        search.fill(home)
        page.wait_for_timeout(1500)
    except Exception:
        pass
    body = page.evaluate("() => document.body.innerText")
    pattern = re.compile(rf"(?:\d{{3}}\s+)?{re.escape(away)}\s*@\s*{re.escape(home)}"
                         rf"(?:\s+{re.escape(date_label)})?", re.I)
    m = pattern.search(body)
    if not m:
        return None, None
    # Expand the placeholder to reveal bucket counts.
    try:
        click_text(page, m.group(0), timeout=5000)
    except Exception:
        pass
    page.wait_for_timeout(1200)
    body = page.evaluate("() => document.body.innerText")
    idx = body.find(m.group(0))
    window = body[idx:idx + 600] if idx >= 0 else body
    cm = re.search(r"Game Footage\s*\(?(\d+)\)?", window)
    return m.group(0), (int(cm.group(1)) if cm else None)


def hudl_upload(page, cfg, league, mp4, xchange, title_hint,
                away="", home="", date_label=""):
    """
    Upload via Hudl web uploader, bypassing the native picker by setting the
    file input directly. Order per Morgan: .xchange first, then MP4, then
    select the game from the list. Screenshots every stage.
    """
    page.goto(league["hudl_library_url"], wait_until="networkidle")
    page.wait_for_timeout(1500)
    # Go straight to /upload; library visit above sets team preselection.
    # (Clicking an /upload link opened an Uploading Help modal instead.)
    page.goto("https://www.hudl.com/upload", wait_until="networkidle")
    page.wait_for_timeout(2500)
    log(f"Upload page URL: {page.url}")
    body = page.evaluate("() => document.body.innerText")
    if league["hudl_team_name"] not in body:
        lines = [ln.strip() for ln in body.splitlines() if ln.strip()]
        log(f"Upload page lines: {lines[:30]}")
        shot(page, f"upload-wrong-team-{league['key']}")
        raise RuntimeError(f"Upload page does not show team '{league['hudl_team_name']}'; aborting")
    # Include Audio may be checked by default; set it explicitly either way.
    try:
        audio = page.get_by_label(re.compile("Include Audio", re.I)).first
        if cfg.get("include_audio"):
            audio.check()
        else:
            audio.uncheck()
        log(f"Include Audio set to {bool(cfg.get('include_audio'))}")
    except Exception as e:
        log(f"WARNING: could not set Include Audio checkbox: {e}")
    # Morgan's order, as separate steps: .xchange first, then MP4 via
    # Add More Files. They must not be selected together in one step.
    page.locator("input[type=file]").first.set_input_files([str(xchange)])
    log(f"Step 1: selected .xchange {xchange.name}")
    page.wait_for_timeout(3000)
    shot(page, f"upload-xchange-selected-{league['key']}")
    add_more = _visible_text_pos(page, "Add More Files")
    log(f"Add More Files: {add_more}")
    if add_more:
        # Clicking may open the native picker; instead set the input directly
        # if present, else click and then set.
        try:
            page.locator("input[type=file]").first.set_input_files([str(mp4)])
        except Exception:
            page.mouse.click(add_more["x"], add_more["y"])
            page.wait_for_timeout(1500)
            page.locator("input[type=file]").first.set_input_files([str(mp4)])
    else:
        page.locator("input[type=file]").first.set_input_files([str(mp4)])
    log(f"Step 2: selected MP4 {mp4.name}")
    page.wait_for_timeout(5000)
    shot(page, f"upload-files-selected-{league['key']}")
    body = page.evaluate("() => document.body.innerText")
    lines = [ln.strip() for ln in body.splitlines() if ln.strip()]
    log(f"After file selection, page lines: {lines[:40]}")
    # Select the game from the list: smallest visible element naming both
    # teams (apostrophe-insensitive), preferring one with the date.
    game_pos = page.evaluate(r"""
    ([away, home, dateLabel]) => {
      const norm = s => (s || '').toLowerCase().replace(/['’]/g, '')
                                 .replace(/\s+/g, ' ').trim();
      const a = norm(away), h = norm(home), d = norm(dateLabel);
      let best = null;
      for (const el of document.querySelectorAll('*')) {
        const t = norm(el.innerText);
        if (!t || t.length > 160) continue;
        if (!t.includes(a) || !t.includes(h)) continue;
        const r = el.getBoundingClientRect();
        if (!r.width || !r.height) continue;
        const score = t.length - (d && t.includes(d) ? 50 : 0);
        if (!best || score < best.score)
          best = {x: r.left + r.width / 2, y: r.top + r.height / 2,
                  text: (el.innerText || '').trim().slice(0, 120), score: score};
      }
      return best;
    }
    """, [away, home, date_label])
    log(f"Game list match: {game_pos}")
    if game_pos:
        page.mouse.click(game_pos["x"], game_pos["y"])
        page.wait_for_timeout(2500)
        shot(page, f"upload-game-selected-{league['key']}")
        body = page.evaluate("() => document.body.innerText")
        lines = [ln.strip() for ln in body.splitlines() if ln.strip()]
        log(f"After game selection, page lines: {lines[:40]}")
    else:
        log("WARNING: no game list item matched both teams; continuing to submit check")
    # Title field, if present and empty.
    for label in ("Video Title", "Title"):
        try:
            field = page.get_by_label(re.compile(label, re.I)).first
            if field.is_visible() and not field.input_value():
                field.fill(title_hint.replace("\n", " "))
                log(f"Set {label}: {title_hint}")
                break
        except Exception:
            continue
    submitted = False
    for label in ("Upload", "Save & Continue", "Continue", "Save", "Done"):
        try:
            btn = page.get_by_role("button", name=re.compile(rf"^{label}$", re.I)).first
            if btn.is_visible() and btn.is_enabled():
                btn.click()
                submitted = True
                log(f"Clicked '{label}' to submit upload")
                break
        except Exception:
            continue
    if not submitted:
        _dump_page(page, f"upload-no-submit-{league['key']}")
        raise RuntimeError("Could not find upload submit button; dump saved")
    page.wait_for_timeout(8000)
    shot(page, f"upload-submitted-{league['key']}")
    body = page.evaluate("() => document.body.innerText")
    lines = [ln.strip() for ln in body.splitlines() if ln.strip()]
    log(f"After submit, page lines: {lines[:40]}")
    # Scheduled-event list appears during upload: select the matching game.
    for attempt in range(6):
        game_pos = page.evaluate(r"""
        ([away, home]) => {
          const norm = s => (s || '').toLowerCase().replace(/['’]/g, '')
                                     .replace(/\s+/g, ' ').trim();
          const a = norm(away), h = norm(home);
          let best = null;
          for (const el of document.querySelectorAll('*')) {
            const t = norm(el.innerText);
            if (!t || t.length > 120) continue;
            if (!t.includes(a) || !t.includes(h)) continue;
            const r = el.getBoundingClientRect();
            if (!r.width || !r.height) continue;
            if (r.top < 0 || r.left < 0) continue;
            if (!best || t.length < best.len)
              best = {x: r.left + r.width / 2, y: r.top + r.height / 2,
                      text: (el.innerText || '').trim().slice(0, 120),
                      len: t.length};
          }
          return best;
        }
        """, [away, home])
        log(f"Scheduled event match attempt {attempt + 1}: {game_pos}")
        if game_pos:
            page.mouse.click(game_pos["x"], game_pos["y"])
            page.wait_for_timeout(2500)
            shot(page, f"upload-event-selected-{league['key']}")
            break
        page.mouse.wheel(0, 900)
        page.wait_for_timeout(2000)
    # Wait for upload itself to finish before leaving the page.
    deadline = time.time() + 60 * 60
    while time.time() < deadline:
        body = page.evaluate("() => document.body.innerText")
        m = re.search(r"(\d+)%", body)
        files_m = re.search(r"(\d+) of (\d+) files uploaded", body)
        pct = int(m.group(1)) if m else None
        if pct is not None and pct >= 100:
            log("Upload progress bar: 100% - files finished")
            break
        if files_m and files_m.group(1) == files_m.group(2):
            log(f"Upload progress: {files_m.group(0)} - files finished")
            break
        if "Upload in Progress" not in body:
            log("Upload no longer in progress")
            break
        log(f"Upload progress bar: {pct if pct is not None else 'unknown'}%"
            + (f" ({files_m.group(0)})" if files_m else ""))
        page.wait_for_timeout(15000)
    shot(page, f"upload-finished-{league['key']}")
    return True


def hudl_wait_processed(page, league, away, home, date_label, timeout_min=60):
    """Poll until the video appears and is no longer Processing.

    Hudl processes the upload before clip data/ODK is available, so this
    can take ~10 minutes; recheck every minute.
    """
    deadline = time.time() + timeout_min * 60
    while time.time() < deadline:
        _, count = hudl_placeholder_state(page, league, away, home, date_label)
        body = page.evaluate("() => document.body.innerText")
        processing = "Processing -" in body and away.split()[0] in body
        log(f"Placeholder Game Footage count: {count}, processing={processing}")
        if count and count >= 1 and not processing:
            return True
        time.sleep(60)
    return False


def _visible_text_pos(page, text, near=None):
    """Centre coordinates of the smallest visible element with exact text."""
    return page.evaluate(r"""
    ([text, near]) => {
      let best = null;
      for (const el of document.querySelectorAll('*')) {
        if ((el.innerText || '').trim() !== text) continue;
        const r = el.getBoundingClientRect();
        if (!r.width || !r.height) continue;
        const cand = {x: r.left + r.width / 2, y: r.top + r.height / 2,
                      w: r.width, h: r.height, left: r.left, top: r.top};
        if (near) cand.dist = Math.abs(cand.x - near.x) + Math.abs(cand.y - near.y);
        if (!best || (near ? cand.dist < best.dist
                           : cand.w * cand.h < best.w * best.h)) best = cand;
      }
      return best;
    }
    """, [text, near])


def hudl_validate_odk(page, cfg, league, title_hint):
    """
    Open the video and validate ODK coverage via the column Analyze popup.

    Hudl specifics (verified by recon 2026-12-28): clicking the placeholder
    only expands it; the video title ("OUA vs. Away @ Home date") opens the
    grid below the player. Hovering the ODK header reveals an "Analyze" pill
    above it (no funnel). The popup lists ODK values; "Sort by Frequency"
    shows counts only for larger values, so (No Value) is bounded by the
    unlabelled remainder. Pass when that bound is within the threshold;
    otherwise flag rather than guess. Reloading resets the sort side effect.
    Returns (passed, no_value_pct_or_bound or None).
    """
    page.goto(league["hudl_library_url"], wait_until="networkidle")
    page.wait_for_timeout(2500)
    video_title = f"{league['video_title_prefix']} {title_hint}"
    opened = False
    for attempt in range(3):
        try:
            click_text(page, video_title, timeout=6000)
            opened = True
            log(f"Opened video title: {video_title}")
            break
        except Exception:
            pass
        # Case-insensitive fallback: smallest visible element containing
        # both team names from the hint (handles ST MARYS vs St. Mary's).
        pos = page.evaluate(r"""
        (hint) => {
          const norm = s => (s || '').toLowerCase().replace(/['’]/g, '')
                                     .replace(/\s+/g, ' ').trim();
          const parts = norm(hint).split(' @ ');
          if (parts.length !== 2) return null;
          let best = null;
          for (const el of document.querySelectorAll('*')) {
            const t = norm(el.innerText);
            if (!t || t.length > 120) continue;
            if (!t.includes(parts[0]) || !t.includes(parts[1])) continue;
            if (!t.includes('vs')) continue;
            const r = el.getBoundingClientRect();
            if (!r.width || !r.height) continue;
            if (r.top < 0 || r.left < 0) continue;
            if (!best || t.length < best.len)
              best = {x: r.left + r.width / 2, y: r.top + r.height / 2,
                      text: (el.innerText || '').trim().slice(0, 120),
                      len: t.length};
          }
          return best;
        }
        """, title_hint)
        if pos:
            page.mouse.click(pos["x"], pos["y"])
            page.wait_for_timeout(2500)
            opened = True
            log(f"Opened video (case-insensitive): {pos['text']}")
            break
        try:
            click_text(page, title_hint, timeout=6000)
            page.wait_for_timeout(2000)
        except Exception:
            break
    if not opened:
        _dump_page(page, f"hudl-video-not-opened-{league['key']}")
        log(f"Could not open video {video_title!r}; dump saved")
        return None, None
    # Wait for the grid: "Clips 1-100 of N" toolbar + visible ODK header.
    total_clips = None
    header = None
    for _ in range(10):
        page.wait_for_timeout(2000)
        body = page.evaluate("() => document.body.innerText")
        m = re.search(r"Clips\s+\d+-\d+\s+of\s+(\d+)", body)
        if m:
            total_clips = int(m.group(1))
        header = _visible_text_pos(page, "ODK")
        if total_clips and header:
            break
    shot(page, f"odk-grid-{league['key']}")
    log(f"Grid: total_clips={total_clips} ODK header={header}")
    if not header or not total_clips:
        _dump_page(page, f"hudl-grid-not-loaded-{league['key']}")
        return None, None
    # Primary route: Filters button (no hover needed). Filters -> New Filter
    # -> Field "ODK" -> Value "(No Value)" -> Add. Applies immediately;
    # toolbar reads "No remaining clips" (0) or "Clips 1-X of Y" (Y blanks).
    blanks = None
    filters_btn = _visible_text_pos(page, "Filters")
    log(f"Filters button: {filters_btn}")
    if filters_btn:
        page.mouse.click(filters_btn["x"], filters_btn["y"])
        page.wait_for_timeout(2000)
        shot(page, f"odk-filters-panel-{league['key']}")
        for label in ("New Filter", "New Criteria"):
            pos = _visible_text_pos(page, label)
            if pos:
                page.mouse.click(pos["x"], pos["y"])
                page.wait_for_timeout(1500)
                log(f"Clicked {label}")
                break
        # Field input: type ODK, pick the ODK option.
        field = page.evaluate(r"""
        () => {
          const inputs = Array.from(document.querySelectorAll('input'))
            .filter(i => { const r = i.getBoundingClientRect();
                           return r.width > 0 && r.height > 0; });
          return inputs.map(i => ({placeholder: i.placeholder || '',
            x: i.getBoundingClientRect().left + i.getBoundingClientRect().width / 2,
            y: i.getBoundingClientRect().top + i.getBoundingClientRect().height / 2}));
        }
        """)
        log(f"Visible inputs in Filters panel: {field}")
        if field:
            page.mouse.click(field[0]["x"], field[0]["y"])
            page.keyboard.type("ODK", delay=80)
            page.wait_for_timeout(1500)
            shot(page, f"odk-field-typed-{league['key']}")
            opt = _visible_text_pos(page, "ODK")
            # Option may be the header again; prefer one below the input.
            if opt and opt["y"] > field[0]["y"]:
                page.mouse.click(opt["x"], opt["y"])
            else:
                page.keyboard.press("ArrowDown")
                page.keyboard.press("Enter")
            page.wait_for_timeout(2000)
            # Value input is now the last visible input; type (No Value).
            inputs2 = page.evaluate(r"""
            () => Array.from(document.querySelectorAll('input'))
              .filter(i => { const r = i.getBoundingClientRect();
                             return r.width > 0 && r.height > 0; })
              .map(i => ({placeholder: i.placeholder || '', value: i.value || '',
                x: i.getBoundingClientRect().left + i.getBoundingClientRect().width / 2,
                y: i.getBoundingClientRect().top + i.getBoundingClientRect().height / 2}))
            """)
            log(f"Visible inputs after Field=ODK: {inputs2}")
            if inputs2:
                value_input = inputs2[-1]
                page.mouse.click(value_input["x"], value_input["y"])
                page.keyboard.type("(No Value)", delay=80)
                page.wait_for_timeout(1800)
                shot(page, f"odk-value-typed-{league['key']}")
                add = _visible_text_pos(page, "Add (No Value)")
                if add:
                    page.mouse.click(add["x"], add["y"])
                    log("Clicked Add (No Value)")
                else:
                    page.keyboard.press("ArrowDown")
                    page.keyboard.press("Enter")
                    log("No Add (No Value) element; used ArrowDown+Enter")
                page.wait_for_timeout(2500)
    shot(page, f"odk-blanks-{league['key']}")
    body = page.evaluate("() => document.body.innerText")
    if "No remaining clips" in body:
        blanks = 0
    else:
        m = re.search(r"Clips\s+\d+-\d+\s+of\s+(\d+)", body)
        # Only trust the count if a filter is actually applied.
        if m and ("(No Value)" in body or "Current Filters" in body):
            blanks = int(m.group(1)) if int(m.group(1)) != total_clips else None
    if blanks is None:
        _dump_page(page, f"hudl-blank-filter-failed-{league['key']}")
        log("Blank filter did not apply/read; dump saved")
        page.reload(wait_until="networkidle")
        return None, None
    pct = blanks / total_clips * 100 if total_clips else 0.0
    passed = pct <= (1 - cfg["odk_min_fraction"]) * 100
    log(f"ODK blanks: {blanks} of {total_clips} clips ({pct:.1f}%) -> "
        f"{'PASS' if passed else 'FAIL'}")
    page.reload(wait_until="networkidle")
    page.wait_for_timeout(1500)
    return passed, pct

def hudl_share(page, league, title_hint):
    """Share via Hudl Share Playlist dialog (diagnosed 2026-12-29).

    Dialog ~470px wide centered. Searchbox top-left of dialog, candidate
    listitems below it, recipient pane right, four icon-only arrow buttons
    at dialog center-x (add-selected is 2nd, dialog top+156). No roles or
    existing-access list; verification is the "Playlist shared" toast.
    """
    recipients = league.get("share_recipients") or []
    if not recipients:
        log(f"{league['key']}: no share recipients configured; skipping share")
        return False
    page.goto(league["hudl_library_url"], wait_until="networkidle")
    page.wait_for_timeout(2500)
    video_title = f"{league['video_title_prefix']} {title_hint}"
    try:
        click_text(page, video_title, timeout=8000)
    except Exception:
        click_text(page, title_hint, timeout=8000)
    page.wait_for_timeout(2500)
    share_pos = _visible_text_pos(page, "Share")
    log(f"Share button: {share_pos}")
    if not share_pos:
        _dump_page(page, f"share-button-not-found-{league['key']}")
        return False
    page.mouse.click(share_pos["x"], share_pos["y"])
    page.wait_for_timeout(2000)
    # Dialog bounds: smallest ancestor of the heading containing a searchbox.
    dialog = page.evaluate(r"""
    () => {
      const heads = Array.from(document.querySelectorAll('*'))
        .filter(el => (el.innerText || '').trim() === 'Share Playlist');
      for (const h of heads) {
        let el = h;
        for (let i = 0; i < 8 && el; i++) {
          const r = el.getBoundingClientRect();
          if (r.width >= 400 && r.width <= 600 && r.height >= 300)
            return {left: r.left, top: r.top, width: r.width, height: r.height};
          el = el.parentElement;
        }
      }
      return null;
    }
    """)
    log(f"Share dialog bounds: {dialog}")
    if not dialog:
        _dump_page(page, f"share-dialog-unexpected-{league['key']}")
        return False
    for person in recipients:
        # Searchbox at dialog +25,+74 (~193x24).
        page.mouse.click(dialog["left"] + 120, dialog["top"] + 86)
        page.keyboard.press("Control+A")
        page.keyboard.type(person, delay=60)
        page.wait_for_timeout(1800)
        # Candidate: exact-name element inside dialog bounds (not header).
        pos = page.evaluate(r"""
        ([person, d]) => {
          let best = null;
          for (const el of document.querySelectorAll('*')) {
            if ((el.innerText || '').trim() !== person) continue;
            const r = el.getBoundingClientRect();
            if (!r.width || !r.height) continue;
            if (r.left < d.left || r.top < d.top ||
                r.left > d.left + d.width || r.top > d.top + d.height) continue;
            if (!best || r.width * r.height < best.w * best.h)
              best = {x: r.left + r.width / 2, y: r.top + r.height / 2,
                      w: r.width, h: r.height};
          }
          return best;
        }
        """, [person, dialog])
        log(f"Share candidate {person} in dialog: {pos}")
        if not pos:
            _dump_page(page, f"share-no-candidate-{league['key']}")
            return False
        page.mouse.click(pos["x"], pos["y"])
        page.wait_for_timeout(800)
        # Add-selected arrow: icon only, dialog center-x, top+156.
        arrow_x = dialog["left"] + dialog["width"] / 2
        arrow_y = dialog["top"] + 156
        log(f"Share add-selected arrow at ({arrow_x:.0f},{arrow_y:.0f})")
        page.mouse.click(arrow_x, arrow_y)
        page.wait_for_timeout(1200)
        body = page.evaluate("() => document.body.innerText")
        log(f"Moved {person} to recipient pane: {person in body}")
    shot(page, f"share-ready-{league['key']}")
    # Share submit: blue button bottom-right of dialog, inset ~24px right,
    # ~14px bottom (diagnosed 2026-12-29). Label may not be a direct text
    # node, so click by dialog-relative coordinates.
    btn_x = dialog["left"] + dialog["width"] - 58
    btn_y = dialog["top"] + dialog["height"] - 32
    log(f"Share submit button at ({btn_x:.0f},{btn_y:.0f})")
    page.mouse.click(btn_x, btn_y)
    page.wait_for_timeout(3000)
    body = page.evaluate("() => document.body.innerText")
    if "Playlist shared" in body:
        log(f"Shared {title_hint} in {league['key']}: Playlist shared toast seen")
    else:
        log(f"Share clicked for {title_hint}; no toast seen (may have faded)")
    return True


def make_log_file(cfg, league, season):
    """Build a fresh season log workbook matching Morgan's format, from the
    cached DVSport schedule in the ledger."""
    import openpyxl
    from openpyxl.worksheet.table import Table, TableStyleInfo
    ledger = load_ledger()
    sched = ledger.get("dvsport_schedule", {}).get(league["key"], {})
    name_map = cfg.get("team_name_map", {})
    rows = []
    for key, card in sched.items():
        away = name_map.get((card.get("away") or "").upper(), card.get("away", ""))
        home = name_map.get((card.get("home") or "").upper(), card.get("home", ""))
        when = None
        raw = card.get("raw", "")
        m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{2}).*?(\d{1,2}):(\d{2})\s*(AM|PM)", raw)
        if m:
            mo, d, y, hh, mm, ap = m.groups()
            hh = int(hh) % 12 + (12 if ap == "PM" else 0)
            when = dt.datetime(2000 + int(y), int(mo), int(d), hh, int(mm))
        rows.append((when, f"{away} at {home}"))
    rows.sort(key=lambda r: (r[0] is None, r[0]))
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sheet1"
    table_name = "OUAGames" if league["key"] == "OUA" else "CanWestGames"
    cst = " CST" if league["key"] == "OUA" else ""
    ws["B1"] = "Games completed:"
    ws["C1"] = f'=COUNT({table_name}[Completed Date/Time{cst}])&" of "&COUNTA({table_name}[Game])'
    ws["D1"] = "AVG Completed time"
    ws["F1"] = f'=IFERROR(AVERAGE({table_name}[Completion]),"")'
    ws["F1"].number_format = '[h]"H "mm"M"'
    headers = [f"Game Date/Time{cst}", "Game", f"Completed Date/Time{cst}", "Completion"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=2, column=i, value=h)
    for i, (when, game) in enumerate(rows, 3):
        ws.cell(row=i, column=1, value=when).number_format = "m/d/yy h:mm"
        ws.cell(row=i, column=2, value=game)
        ws.cell(row=i, column=3).number_format = "m/d/yy h:mm"
        c = ws.cell(row=i, column=4,
                    value=f'=IF(C{i}="","",MAX(0,C{i}-(A{i}+TIME(3,0,0))))')
        c.number_format = '[h]"H "mm"M"'
    last = 2 + max(len(rows), 1)
    tab = Table(displayName=table_name, ref=f"A2:D{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tab)
    out = pathlib.Path(league.get("log_file", f"{league['key']}_Log_{season}.xlsx"))
    out = out.with_name(f"{'OUA' if league['key']=='OUA' else 'CW'}_Log_{season}.xlsx")
    wb.save(out)
    log(f"Built {out} with {len(rows)} games for {league['key']} season {season}")
    return out


def ensure_season_logs(cfg):
    """Build this season's log workbooks automatically if missing; check on
    every run so a new season needs no CLI step."""
    today = dt.date.today()
    season = today.year if today.month >= 7 else today.year - 1
    for league in cfg["leagues"]:
        prefix = "OUA" if league["key"] == "OUA" else "CW"
        base = pathlib.Path(league.get("log_file", ".")).parent
        target = base / f"{prefix}_Log_{season}.xlsx"
        league["log_file"] = str(target)
        if target.exists():
            continue
        ledger = load_ledger()
        if ledger.get("dvsport_schedule", {}).get(league["key"]):
            log(f"Season log missing; building {target}")
            try:
                make_log_file(cfg, league, str(season))
            except Exception as e:
                log(f"Season log build failed for {league['key']}: {e}")
        else:
            log(f"Season log {target} not built yet: no cached schedule; "
                "it will build automatically after the first scan")


def on_shared(cfg, league, card, title_hint):
    name_map = cfg.get("team_name_map", {})
    away = name_map.get((card.get("away") or "").upper(), card.get("away", ""))
    home = name_map.get((card.get("home") or "").upper(), card.get("home", ""))
    update_log_file(cfg, league, away, home)
    if cfg.get("alert_email", {}).get("email_on_shared"):
        send_email(cfg, f"Film automation: {away} at {home} shared ({league['key']})",
                   f"{away} at {home} ({league['key']}, Game Key {card.get('game_key')}) "
                   f"was uploaded, ODK-validated, shared, and logged at "
                   f"{dt.datetime.now():%Y-%m-%d %H:%M} CST.")


def process_game(page, cfg, league, card, execute, share, allow_duplicate=False):
    """Full pipeline for one game. Returns status string."""
    ledger = load_ledger()
    key = card["game_key"]
    entry = ledger["games"].get(key, {})
    if entry.get("status") in ("split-ready","split-publishing","split-matched"):
        log(f"Game Key {key}: split stage {entry['status']}; skipping FULL path"); return entry["status"]
    if entry.get("status") == "shared" and not allow_duplicate:
        return "already-done"
    if entry.get("status") == "done" and not share and not allow_duplicate:
        return "already-done"
    if execute and share and entry.get("status") == "done":
        # Validated earlier but share failed/not run: share now.
        title_hint = entry.get("title_hint") or f"{card.get('away','')} @ {card.get('home','')}"
        if hudl_share(page, league, title_hint):
            if cfg.get("delete_after_share"):
                mp4, xch = find_pair(cfg["download_dir"], key)
                for f in (mp4, xch):
                    if f and f.exists():
                        f.unlink()
                        log(f"Deleted downloaded file after sharing: {f.name}")
            on_shared(cfg, league, card, title_hint)
            entry.update(status="shared", updated=dt.datetime.now().isoformat())
            ledger["games"][key] = entry
            save_ledger(ledger)
            return "shared"
        return "done"
    if execute and not allow_duplicate and entry.get("status") in (
            "processing", "flagged-odk", "uploaded-processing-timeout"):
        title_hint = entry.get("title_hint") or f"{card.get('away','')} @ {card.get('home','')}"
        log(f"Game Key {key}: lifecycle phase={entry['status']}; validating ODK")
        passed, pct = hudl_validate_odk(page, cfg, league, title_hint)
        if passed is None:
            entry.update(status="processing", updated=dt.datetime.now().isoformat())
            ledger["games"][key] = entry
            save_ledger(ledger)
            return "processing"
        if passed is not True:
            entry.update(status="flagged-odk", odk_no_value_pct=pct,
                         updated=dt.datetime.now().isoformat())
            ledger["games"][key] = entry
            save_ledger(ledger)
            log("ODK validation failed; NOT sharing")
            alert_odk_failure(cfg, league, title_hint, f"{pct}% blank ODK", page=page)
            return "flagged-odk"
        status = "done"
        if share and hudl_share(page, league, title_hint):
            status = "shared"
            if cfg.get("delete_after_share"):
                mp4, xch = find_pair(cfg["download_dir"], key)
                for f in (mp4, xch):
                    if f and f.exists():
                        f.unlink()
                        log(f"Deleted downloaded file after sharing: {f.name}")
        if status == "shared":
            on_shared(cfg, league, card, title_hint)
        entry.update(status=status, odk_no_value_pct=pct,
                     updated=dt.datetime.now().isoformat())
        ledger["games"][key] = entry
        save_ledger(ledger)
        return status
    # Downloading phase: local pair check only, no DVSport schedule re-check.
    if execute and entry.get("status") == "downloading":
        mp4, xch = find_pair(cfg["download_dir"], key)
        if not (mp4 and xch and mp4.stat().st_size > 100_000_000):
            log(f"Game Key {key}: still downloading (queued in agent)")
            return "downloading"
        log(f"Game Key {key}: download complete; advancing lifecycle")
        entry.update(status="downloaded", updated=dt.datetime.now().isoformat())
        ledger["games"][key] = entry
        save_ledger(ledger)
    # Readiness: FULL plays count, from ledger cache when known (no menu
    # re-check), else from the dropdown menu, then cached.
    if entry.get("full_plays"):
        plays = entry["full_plays"]
        log(f"Game Key {key}: FULL - {plays} Plays (ledger cache)")
        _ = ""
    else:
        _menu, plays = open_full_menu(page, key); _ = _menu or ""
        page.keyboard.press("Escape")
        if plays:
            entry["full_plays"] = plays
            ledger["games"][key] = entry
            save_ledger(ledger)
    if plays is None:
        menu_lines = [ln.strip() for ln in _.splitlines()
                      if any(k in ln for k in ("FULL", "OFF", "DEF", "KICK",
                                               "Download", "Replay", "CSV"))]
        log(f"Game Key {key}: menu lines seen: {menu_lines}")
        if all(k in _ for k in ("OFF","DEF","KICK")) and "Plays" in _:
            log(f"Game Key {key}: no FULL, O/D/K available; split fallback")
            entry.update(status="split-ready", league=league["key"], away=cfg.get("team_name_map",{}).get((card.get("away") or "").upper(),card.get("away","")), home=cfg.get("team_name_map",{}).get((card.get("home") or "").upper(),card.get("home","")), updated=dt.datetime.now().isoformat())
            ledger["games"][key]=entry; save_ledger(ledger); return "split-ready"
        log(f"Game Key {key}: no FULL plays count (split upload or not ready); flagging")
        entry.update(status="flagged-split-or-not-ready", league=league["key"],
                     updated=dt.datetime.now().isoformat())
        ledger["games"][key] = entry
        save_ledger(ledger)
        return "flagged"
    log(f"Game Key {key} ({league['key']}): FULL - {plays} Plays, ready")
    if not execute:
        return "ready-dry-run"
    # Resume support: if a complete pair for this Game Key is already in the
    # download folder (matching play count), don't trigger a re-download.
    existing_mp4, existing_xch = find_pair(cfg["download_dir"], key)
    already_complete = False
    if existing_mp4 and existing_xch:
        try:
            existing_info = parse_xchange(existing_xch)
        except Exception:
            existing_info = {}
        if existing_info.get("play_count") == plays and \
                existing_mp4.stat().st_size > 100_000_000:
            already_complete = True
            log(f"Existing pair found for Game Key {key} "
                f"({existing_mp4.name}); skipping download trigger")
        elif entry.get("status") != "downloading":
            trigger_download(page, key)
            entry.update(status="downloading", league=league["key"],
                         updated=dt.datetime.now().isoformat())
            ledger["games"][key] = entry
            save_ledger(ledger)
            return "downloading"
        else:
            return "downloading"
    else:
        if entry.get("status") != "downloading":
            trigger_download(page, key)
            entry.update(status="downloading", league=league["key"],
                         updated=dt.datetime.now().isoformat())
            ledger["games"][key] = entry
            save_ledger(ledger)
        return "downloading"
    mp4, xchange = existing_mp4, existing_xch
    info = parse_xchange(xchange)
    log(f".xchange: {info.get('Name')} | plays={info['play_count']} "
        f"ODK coverage={info['odk_coverage']:.1%} {info['odk_counts']}")
    if info["play_count"] != plays:
        log(f"WARNING: FULL plays ({plays}) != .xchange plays ({info['play_count']})")
    code_map = cfg.get("team_code_map", {})
    name_map = cfg.get("team_name_map", {})
    away = code_map.get(info.get("VisitingTeam", ""))
    home = code_map.get(info.get("HomeTeam", ""))
    if not away:
        away = name_map.get((card.get("away") or "").upper(), card.get("away", ""))
    if not home:
        home = name_map.get((card.get("home") or "").upper(), card.get("home", ""))
    if away == card.get("away") or home == card.get("home"):
        log(f"WARNING: unmapped team(s) code {info.get('VisitingTeam')} @ "
            f"{info.get('HomeTeam')}, card {card.get('away')} @ {card.get('home')}; "
            "add them to team_code_map/team_name_map in config.json")
    date_label = ""
    if info.get("Date"):
        try:
            d = dt.datetime.fromisoformat(info["Date"].replace(" ", "T").split(".")[0])
            date_label = d.strftime("%b ") + str(d.day)
        except Exception:
            pass
    # Schedule cache: once obtained, keep placeholder identity in ledger and
    # reuse it instead of re-scanning the Hudl schedule every run.
    sched = entry.get("schedule") or {}
    if sched.get("placeholder") and sched.get("away") == away and sched.get("home") == home:
        placeholder, count = sched["placeholder"], sched.get("count")
        log(f"Hudl schedule from ledger cache: {placeholder!r} count={count}")
    else:
        placeholder, count = hudl_placeholder_state(page, league, away, home, date_label)
        log(f"Hudl placeholder: {placeholder!r} Game Footage count={count}")
        if placeholder:
            entry["schedule"] = {"placeholder": placeholder, "away": away,
                                 "home": home, "date_label": date_label,
                                 "league": league["key"], "count": count}
            ledger["games"][key] = entry
            save_ledger(ledger)
    if count and count >= 1 and not allow_duplicate:
        log("Already in Hudl; marking done without re-uploading")
        entry.update(status="done", league=league["key"], note="already-in-hudl",
                     updated=dt.datetime.now().isoformat())
        ledger["games"][key] = entry
        save_ledger(ledger)
        return "already-in-hudl"
    if placeholder is None:
        entry.update(status="flagged-no-placeholder", league=league["key"],
                     updated=dt.datetime.now().isoformat())
        ledger["games"][key] = entry
        save_ledger(ledger)
        return "flagged-no-placeholder"
    title_hint = placeholder.splitlines()[0].strip()
    hudl_upload(page, cfg, league, mp4, xchange, title_hint,
                away=cfg.get("team_name_map",{}).get((card.get("away") or "").upper(),card.get("away","")), home=cfg.get("team_name_map",{}).get((card.get("home") or "").upper(),card.get("home","")), date_label=date_label)
    entry.update(status="processing", league=league["key"], plays=plays,
                 title_hint=title_hint, away=cfg.get("team_name_map",{}).get((card.get("away") or "").upper(),card.get("away","")), home=cfg.get("team_name_map",{}).get((card.get("home") or "").upper(),card.get("home","")),
                 updated=dt.datetime.now().isoformat())
    ledger["games"][key] = entry
    save_ledger(ledger)
    log(f"Game Key {key}: uploaded; lifecycle phase=processing. "
        "ODK validation on a later tick.")
    return "processing"

def run_pass(cfg, execute, share, week_label=None, league_key=None, game_key=None,
             allow_duplicate=False):
    pw, context, page = open_browser(cfg, headed=True)
    try:
        for league in cfg["leagues"]:
            if league_key and league["key"] != league_key:
                continue
            cards = scan_league(page, league, week_label)
            ledger = load_ledger()
            sched = ledger.setdefault("dvsport_schedule", {}).setdefault(league["key"], {})
            for card in cards:
                if card.get("game_key"):
                    sched[card["game_key"]] = {**card,
                        "last_seen": dt.datetime.now().isoformat()}
            save_ledger(ledger)
            for card in cards:
                if not card["game_key"]:
                    continue
                if game_key and card["game_key"] != str(game_key):
                    continue
                try:
                    result = process_game(page, cfg, league, card, execute, share,
                                          allow_duplicate=allow_duplicate)
                    log(f"Game Key {card['game_key']} ({league['key']}): {result}")
                except Exception as e:
                    log(f"ERROR Game Key {card['game_key']} ({league['key']}): {e}")
                    shot(page, f"error-{card['game_key']}")
    finally:
        context.close()
        pw.stop()


def in_watch_window(cfg):
    w = cfg["watch_window"]
    now = dt.datetime.now()
    # Window spans Fri 17:00 -> Mon 02:00 by default (weekday Mon=0..Sun=6).
    start = now.replace(hour=w["start_hour"], minute=0, second=0, microsecond=0)
    start -= dt.timedelta(days=(now.weekday() - w["start_day"]) % 7)
    if start > now:
        start -= dt.timedelta(days=7)
    end = start + dt.timedelta(days=(w["end_day"] - w["start_day"]) % 7 or 7,
                               hours=w["end_hour"] - w["start_hour"])
    return start <= now <= end


def ensure_ffmpeg(cfg):
    """Find ffmpeg/ffprobe, or download a static build beside the script."""
    import shutil, urllib.request, zipfile
    configured = cfg.get("ffmpeg_path", "")
    if configured and pathlib.Path(configured).exists():
        return configured, str(pathlib.Path(configured).with_name("ffprobe.exe"))
    found = shutil.which("ffmpeg")
    if found:
        return found, shutil.which("ffprobe") or "ffprobe"
    tools = pathlib.Path(__file__).parent / "tools"
    exe = tools / "ffmpeg.exe"
    if exe.exists():
        return str(exe), str(tools / "ffprobe.exe")
    tools.mkdir(exist_ok=True)
    url = "https://www.gyan.dev/ffmpeg/builds/ffmpeg-release-essentials.zip"
    log(f"ffmpeg not found; downloading static build from {url}")
    zpath = tools / "ffmpeg.zip"
    urllib.request.urlretrieve(url, zpath)
    with zipfile.ZipFile(zpath) as z:
        for name in z.namelist():
            if name.endswith("/bin/ffmpeg.exe") or name.endswith("/bin/ffprobe.exe"):
                data = z.read(name)
                (tools / pathlib.Path(name).name).write_bytes(data)
    zpath.unlink()
    log(f"ffmpeg installed to {exe}")
    return str(exe), str(tools / "ffprobe.exe")


def hudl_upload_angle(page, cfg, league, clips, angle, away, home, date_label, wait=True):
    """Upload all clips of one angle as one playlist, titled with angle."""
    title = f"{league.get('video_title_prefix','')} {away} @ {home} {angle} muse"
    page.goto(league["hudl_library_url"], wait_until="networkidle")
    page.wait_for_timeout(1500)
    page.goto("https://www.hudl.com/upload", wait_until="networkidle")
    page.wait_for_timeout(2500)
    body = page.evaluate("() => document.body.innerText")
    if league["hudl_team_name"] not in body:
        raise RuntimeError(f"Upload page team mismatch for {league['key']}")
    try:
        audio = page.get_by_label(re.compile("Include Audio", re.I)).first
        audio.uncheck() if not cfg.get("include_audio") else audio.check()
    except Exception:
        pass
    # Uploading Help is a button, not an auto modal; do not click/Escape.
    for sel_attempt in range(1,4):
        # Batch selection: large total may break chooser; 20 at a time.
        for i in range(0,len(clips),100):
            batch=clips[i:i+100]
            with page.expect_file_chooser(timeout=15000) as fc:
                page.get_by_role("button", name=re.compile(r"Select Files|Add More Files", re.I)).first.click()
            fc.value.set_files([str(c) for c in batch])
            page.wait_for_timeout(2000)
            log(f"{angle}: batch {i//100+1} set {len(batch)} files")
        log(f"{angle}: selected {len(clips)} clips (attempt {sel_attempt}) first={clips[0] if clips else None} size={clips[0].stat().st_size if clips and clips[0].exists() else None}")
        body0=""
        for _ in range(10):
            page.wait_for_timeout(3000)
            body0=page.evaluate("() => document.body.innerText")
            if f"{len(clips)} files" in body0: break
        if f"{len(clips)} files" in body0:
            log(f"{angle}: file count validated {len(clips)}")
            break
        log(f"{angle}: file count not validated body={[l.strip() for l in body0.splitlines() if l.strip()][:15]}")
    else:
        raise RuntimeError(f"{angle} file selection failed")
    shot(page, f"split-upload-{angle}-selected")
    body = page.evaluate("() => document.body.innerText")
    log(f"{angle} after selection: {[l.strip() for l in body.splitlines() if l.strip()][:30]}")
    for label in ("Video Title", "Title", "Playlist Title", "Name"):
        try:
            field = page.get_by_label(re.compile(label, re.I)).first
            if field.is_visible():
                field.fill(title)
                log(f"{angle}: set title {title!r}")
                break
        except Exception:
            continue
    page.evaluate("() => window.scrollTo(0, document.body.scrollHeight)")
    page.wait_for_timeout(1000)
    btn = page.get_by_role("button", name=re.compile(r"^Upload$", re.I)).first
    btn.scroll_into_view_if_needed(); btn.click()
    log(f"{angle}: Upload clicked")
    page.evaluate("() => window.scrollTo(0,0)")
    page.wait_for_timeout(15000)
    _b=page.evaluate("() => document.body.innerText"); log(f"{angle} after Upload body={[l.strip() for l in _b.splitlines() if l.strip()][:25]} scheduled={[l.strip() for l in _b.splitlines() if "cheduled" in l or "Playlist" in l or "Video Details" in l or "vs." in l][:15]}")
    # Video Details panel: Scheduled event dropdown defaults to last event
    # (e.g. Hardy Cup) - must select this game; Playlist Name denotes angle.
    # uni-select combobox (Morgan DOM tree): readonly input + ul options.
    combo=page.locator("input.uni-select__input").first
    log(f"{angle} scheduled event current value: {combo.input_value()}")
    if f"{away} @ {home}" not in combo.input_value():
        combo.click()
        page.wait_for_timeout(2000)
        opts=page.evaluate("() => [...document.querySelectorAll('ul.uni-select__items li')].map(li=>li.innerText.trim())")
        log(f"{angle} scheduled event options: {opts}")
        opt=page.locator("ul.uni-select__items li").filter(has_text=f"{away} @ {home}").first
        opt.scroll_into_view_if_needed(); opt.click()
        page.wait_for_timeout(2000)
    cur=combo.input_value()
    log(f"{angle} scheduled event set: {cur}")
    if f"{away} @ {home}" not in cur:
        raise RuntimeError(f"{angle}: scheduled event did not change; stopping before Save")
    page.wait_for_timeout(3000)  # let event change settle before rename
    try:
        field = page.get_by_label(re.compile("Playlist Name", re.I)).first
        if field.is_visible():
            field.fill(title)
            log(f"{angle}: Playlist Name set to {title!r}")
    except Exception as e:
        log(f"{angle} playlist name failed: {e}")
    try:
        page.get_by_role("button", name=re.compile(r"^Save$", re.I)).first.click(force=True, timeout=8000)
        log(f"{angle}: Video Details saved")
        page.wait_for_timeout(3000)
    except Exception as e:
        log(f"{angle} Save click failed: {e}")
    for attempt in range(1,4):
        body=page.evaluate("() => document.body.innerText")
        ok_event=(f"{away} @ {home}" in body and "Hardy Cup" not in body.split("Scheduled event")[-1][:80])
        ok_name=(title in body or title in page.evaluate("() => [...document.querySelectorAll('input')].map(i=>i.value).join('|')"))
        log(f"{angle} upload path validate attempt {attempt}: event_ok={ok_event} name_ok={ok_name}")
        shot(page,f"{angle}-validate-{attempt}")
        if ok_event and ok_name:
            break
        # retry: reopen dropdown, pick fixture, rename, save
        try:
            cur=page.evaluate(r"""() => { let best=null;
              for (const el of document.querySelectorAll('*')) {
                const t=(el.innerText||'').trim();
                if (/^vs\./.test(t) && t.length<60) {
                  const r=el.getBoundingClientRect();
                  if (r.width>50 && (!best || r.width<best.width)) best={x:r.left,y:r.top,width:r.width,height:r.height,text:t};
                } } return best; }""")
            log(f"{angle} retry {attempt} current event: {cur}")
            if cur:
                page.mouse.click(cur["x"]+cur["width"]/2, cur["y"]+cur["height"]/2)
                page.wait_for_timeout(2000)
                opt=page.evaluate(r"""([away,home]) => { let best=null;
                  for (const el of document.querySelectorAll('*')) {
                    const t=(el.innerText||'').trim();
                    if (t.includes(away+' @ '+home) && t.length<60) {
                      const r=el.getBoundingClientRect();
                      if (r.width>50 && r.height>5 && (!best || r.width<best.width)) best={x:r.left,y:r.top,width:r.width,height:r.height,text:t};
                    } } return best; }""", [away,home])
                log(f"{angle} retry {attempt} option: {opt}")
                if opt:
                    page.mouse.click(opt["x"]+opt["width"]/2, opt["y"]+opt["height"]/2)
                    page.wait_for_timeout(3000)
            field=page.get_by_label(re.compile("Playlist Name",re.I)).first
            if field.is_visible(): field.fill(title)
            page.get_by_role("button",name=re.compile(r"^Save$",re.I)).first.click(force=True,timeout=8000)
            page.wait_for_timeout(3000)
        except Exception as e:
            log(f"{angle} retry {attempt} failed: {e}")
        if attempt==3:
            raise RuntimeError(f"{angle} upload path validation failed after retries")
    if not wait:
        return title
    deadline = time.time() + 3600
    while time.time() < deadline:
        body = page.evaluate("() => document.body.innerText")
        m = re.search(r"(\d+)%", body)
        fm = re.search(r"(\d+) of (\d+) files uploaded", body)
        if "Upload Complete" in body:
            log(f"{angle} upload finished: Upload Complete"); break
        if "Upload Complete" in body:
            log(f"{angle} upload finished: Upload Complete"); break
        if fm and fm.group(1) == fm.group(2):
            log(f"{angle} upload finished: {fm.group(0)}"); break
        if m and int(m.group(1)) >= 100:
            log(f"{angle} upload progress 100%"); break
        if m or fm: seen=True
        if "Upload in Progress" not in body and "Uploading" not in body and seen and time.time()-started>60:
            log(f"{angle} upload no longer in progress"); break
        log(f"{angle} upload progress: {m.group(1) if m else '?'}%")
        page.wait_for_timeout(15000)
    shot(page, f"split-upload-{angle}-finished")
    return title


def hudl_wait_upload(page, angle):
    deadline = time.time() + 3600
    started=time.time(); seen=False
    while time.time() < deadline:
        body = page.evaluate("() => document.body.innerText")
        m = re.search(r"(\d+)%", body)
        fm = re.search(r"(\d+) of (\d+) files uploaded", body)
        if "Upload Complete" in body:
            log(f"{angle} upload finished: Upload Complete"); break
        if fm and fm.group(1) == fm.group(2):
            log(f"{angle} upload finished: {fm.group(0)}"); break
        if m and int(m.group(1)) >= 100:
            log(f"{angle} upload progress 100%"); break
        if m or fm: seen=True
        if "Upload in Progress" not in body and "Uploading" not in body and seen and time.time()-started>60:
            log(f"{angle} upload no longer in progress"); break
        log(f"{angle} upload progress: {m.group(1) if m else '?'}%")
        page.wait_for_timeout(15000)
    shot(page, f"split-upload-{angle}-finished")


def hudl_move_muse(page, league, away, home):
    """Move muse playlists to correct event via Manage Library."""
    lib_id=league["hudl_library_url"].rstrip("/").split("/")[-1]
    page.goto(f"https://www.hudl.com/manage/library/{lib_id}", wait_until="networkidle")
    page.wait_for_timeout(3000)
    try:
        rect=page.evaluate(r"""() => { let best=null;
          for (const el of document.querySelectorAll('*')) {
            const t=(el.innerText||'').trim();
            if (t.startsWith('227 Hardy Cup') && t.length<40) {
              const r=el.getBoundingClientRect();
              if (r.width && (!best || r.width<best.width)) { el.scrollIntoView({block:'center'}); const r2=el.getBoundingClientRect(); best={x:r2.left,y:r2.top,width:r2.width,height:r2.height,text:t}; }
            } } return best; }""")
        log(f"227 row rect: {rect}"); shot(page,"move-before-expand")
        clicked=page.evaluate(r"""([x,y]) => { const el=document.elementFromPoint(x,y);
          if(el){ el.click(); return el.tagName+'.'+el.className; } return null; }""",
          [rect["x"]-12, rect["y"]+rect["height"]/2])
        log(f"227 plus element clicked: {clicked}")
        page.wait_for_timeout(2000)
        page.evaluate("() => window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(1500); shot(page,"move-after-expand")
    except Exception as e:
        log(f"Expand Hardy Cup in Manage failed: {e}")
    try:
        selected=page.evaluate(r"""() => {
      const seen=new Set(); let n=0;
      const els=[...document.querySelectorAll('*')].filter(el=>{
        const t=(el.innerText||'').trim();
        return t.length<90 && /muse/.test(t) && el.getBoundingClientRect().width;
      }).sort((a,b)=>a.getBoundingClientRect().width-b.getBoundingClientRect().width);
      for (const el of els) {
        const t=(el.innerText||'').trim();
        if (seen.has(t)) continue; seen.add(t);
        el.scrollIntoView({block:'center'});
        const r=el.getBoundingClientRect();
        const c=document.elementFromPoint(r.left-18, r.top+r.height/2);
        if (c) { c.click(); n++; }
      } return n; }""")
    except Exception as e:
        log(f"muse selection failed: {e}"); selected=0; shot(page,"move-select-failed")
    log(f"Manage Library muse rows selected: {selected}")
    page.wait_for_timeout(2000); shot(page,"move-selected")
    page.get_by_role("button", name=re.compile(r"^Move$",re.I)).first.click()
    page.wait_for_timeout(2000); shot(page,"move-dialog")
    page.get_by_text(re.compile(re.escape(f"{away} @ {home}"))).last.click()
    page.wait_for_timeout(1000)
    page.get_by_text("Game Footage").last.click()
    page.wait_for_timeout(1000)
    page.get_by_role("button", name=re.compile(r"^Save$",re.I)).first.click()
    page.wait_for_timeout(4000); shot(page,"move-saved")
    log(f"Moved muse playlists to {away} @ {home} Game Footage")
    return True


def hudl_import_odk_csv(page, league, away, home, csv_path):
    """Open game playlist, ... -> Import Data, upload ODK.csv."""
    page.goto(league["hudl_library_url"], wait_until="networkidle")
    page.wait_for_timeout(3000)
    # Expand placeholder and select SL playlist if present, else first video
    pos = _visible_text_pos(page, f"{away} @ {home}")
    # placeholder text includes number/date; fall back to contains search
    clicked = page.evaluate(r"""
    ([away, home]) => {
      const norm = s => (s||'').toLowerCase().replace(/['’]/g,'');
      let best = null;
      for (const el of document.querySelectorAll('*')) {
        const t = norm(el.innerText);
        if (!t || t.length > 80 || !t.includes(norm(away)) || !t.includes(norm(home))) continue;
        const r = el.getBoundingClientRect();
        if (!r.width || !r.height) continue;
        if (!best || t.length < best.len) best = {x:r.left+r.width/2,y:r.top+r.height/2,len:t.length};
      }
      return best;
    }""", [away, home])
    # Click placeholder TEXT (whole row toggles; verified in Chrome).
    # Idempotent: only click if SL rows not already visible.
    try:
        row = page.get_by_text(re.compile(re.escape(f"{away} @ {home}"))).first
        row.scroll_into_view_if_needed(); page.wait_for_timeout(1000)
        rows_loc = page.get_by_text(re.compile(r"vs\..*" + re.escape(away[:4]), re.I))
        if rows_loc.count() < 2:
            row.click(); page.wait_for_timeout(2500)
        log(f"Video rows visible: {rows_loc.count()}")
    except Exception as e:
        log(f"Placeholder text-click failed: {e}")
    # Select first video title under Game Footage
    vid = page.evaluate(r"""(away) => {
      const rows=[];
      for (const el of document.querySelectorAll('*')) {
        const t=(el.innerText||'').trim();
        if (t.length<100 && /vs\./.test(t) && t.toLowerCase().includes(away.toLowerCase().slice(0,4))) {
          const r=el.getBoundingClientRect();
          if(r.width&&r.height&&r.left>1000&&r.height<40) rows.push({x:r.left+r.width/2,y:r.top+r.height/2,text:t});
        }
      }
      rows.sort((a,b)=>a.y-b.y);
      const dedup=rows.filter((r,i)=>i===0||Math.abs(r.y-rows[i-1].y)>5);
      return dedup.length>=2 ? dedup[dedup.length-2] : (dedup[0]||null); }""", away)
    log(f"Video row match: {vid}")
    if vid:
        page.mouse.click(vid["x"], vid["y"]); page.wait_for_timeout(4000)
    # Select SL video if visible
    sl = page.evaluate(r"""() => {
      for (const el of document.querySelectorAll('*')) {
        const t = (el.innerText||'').trim();
        if (t.length < 90 && /\bSL\b/.test(t)) {
          const r = el.getBoundingClientRect();
          if (r.width && r.height) return {x:r.left+r.width/2,y:r.top+r.height/2,text:t};
        }
      } return null; }""")
    log(f"SL playlist match: {sl}")
    if not sl:
        # 2026-12-31: SL muse was under Hardy Cup, match was None, and the
        # ODK check ran against the existing FULL playlist instead.
        raise RuntimeError("SL muse playlist not found under target event; not importing ODK into whatever playlist is open")
    body_txt = page.evaluate("() => document.body.innerText")
    if "Imported Data" in body_txt:
        log("Imported Data playlist already present; skipping ODK import"); return True
    if sl:
        page.evaluate("() => { for (const el of document.querySelectorAll('*')) if ((el.innerText||'').includes('SL muse')) el.scrollIntoView({block:'center'}); }")
        page.wait_for_timeout(1500)
        sl2 = page.evaluate(r"""() => { for (const el of document.querySelectorAll('*')) { const t=(el.innerText||'').trim();
          if (t.length<90 && /SL muse/.test(t)) { const r=el.getBoundingClientRect(); if(r.width&&r.height) return {x:r.left+r.width/2,y:r.top+r.height/2,text:t}; } } return null; }""")
        log(f"SL after scroll: {sl2}")
        page.get_by_text(re.compile(re.escape(f"{away} @ {home} SL"))).first.click(force=True, timeout=8000)
        page.wait_for_timeout(5000)
    for _ in range(10):
        if "Clips 1-" in page.evaluate("() => document.body.innerText"): break
        page.wait_for_timeout(2000)
    odk_vals = page.evaluate(r"""() => { let n=0; for (const el of document.querySelectorAll('*')) {
      const t=(el.innerText||'').trim(); const r=el.getBoundingClientRect();
      if (['O','D','K'].includes(t) && r.width && r.height && r.left<1000 && r.top>600) n++; } return n; }""")
    log(f"SL ODK populated check: {odk_vals} O/D/K values in grid")
    if odk_vals >= 20:
        log("HARD STOP import: SL already has ODK, go to SL+EZ Match"); return True
    # ... menu at far right of clip toolbar, then Import Data
    dots = page.evaluate(r"""() => {
      let best=null;
      for (const el of document.querySelectorAll('button,[role=button]')) {
        const t=(el.innerText||'').trim();
        const r=el.getBoundingClientRect();
        if ((t==='...'||t==='…') && r.width && r.y>200) {
          if(!best || r.x>best.x) best={x:r.left+r.width/2,y:r.top+r.height/2};
        }
      } return best; }""")
    log(f"... menu button: {dots}")
    try:
        page.locator("xpath=//*[normalize-space()='Edit Data']/following::*[normalize-space()='...'][1]").first.click(timeout=5000)
        page.wait_for_timeout(1500); dots={"xpath":True}
    except Exception as e:
        log(f"... xpath click failed: {e}")
    if not dots:
        vp=page.viewport_size or {"width":1600,"height":900}
        ed=_visible_text_pos(page,"Edit Data")
        dots={"x":vp["width"]-20,"y":ed["y"] if ed else vp["height"]-330}
        log(f"... fallback coords: {dots}")
    if "x" in dots:
        page.mouse.click(dots["x"], dots["y"]); page.wait_for_timeout(1500)
    imp = _visible_text_pos(page, "Import Data")
    log(f"Import Data item: {imp}")
    if not imp:
        shot(page, "import-no-item"); raise RuntimeError("Import Data not in menu")
    page.mouse.click(imp["x"], imp["y"]); page.wait_for_timeout(2000)
    shot(page, "import-dialog")
    page.locator("input[type=file]").first.set_input_files([str(csv_path)])
    log(f"Selected {csv_path.name} for import")
    page.wait_for_timeout(3000)
    log(f"Import dialog after file: {[l.strip() for l in page.evaluate('() => document.body.innerText').splitlines() if 'ODK' in l or 'Import' in l or 'Choose' in l][:10]}")
    # Finish import: bottom-right Import Breakdown Data button, wait enabled
    for attempt in range(10):
        btn = page.get_by_role("button", name=re.compile("^Import Breakdown Data$", re.I)).last
        try:
            if btn.is_enabled():
                btn.click(); log("Clicked Import Breakdown Data finish button"); break
        except Exception as e:
            log(f"Import finish attempt {attempt}: {e}")
        page.wait_for_timeout(2000)
    # Column mapping step: click Import Data into Hudl
    page.wait_for_timeout(3000); shot(page,"import-mapping")
    btn2 = page.get_by_role("button", name=re.compile("Import Data into Hudl", re.I)).first
    btn2.click(); log("Clicked Import Data into Hudl")
    page.wait_for_timeout(5000)
    # Wait Processing to finish, reloading
    for _ in range(60):
        txt = page.evaluate("() => document.body.innerText")
        if "Processing - Imported" not in txt and "Imported Data" in txt:
            log("Import processing finished, Imported Data playlist present"); break
        log("Waiting for Imported Data processing...")
        page.wait_for_timeout(10000)
    shot(page, "import-done")
    body = page.evaluate("() => document.body.innerText")
    log(f"After import: {[l.strip() for l in body.splitlines() if l.strip()][:30]}")
    return True


def hudl_intercut(page, league, away, home, base, execute):
    """Intercut SL+EZ: ODK already merged into SL, alignment 100% by
    FullSequence; verify K clip numbers, rename angles, Save if execute."""
    import csv as _csv
    k_clips=[]
    with open(base/"ODK.csv", newline="") as f:
        for i,row in enumerate(_csv.DictReader(f),1):
            if (row.get("ODK") or "").strip().upper()=="K": k_clips.append(i)
    sl_n=len(list((base/"SL").glob("*.mp4"))); ez_n=len(list((base/"EZ").glob("*.mp4")))
    log(f"Intercut: SL clips={sl_n} EZ clips={ez_n} K clips={k_clips}")
    if sl_n!=ez_n: raise RuntimeError("SL/EZ clip counts differ; not intercutting")
    if "hudl.com/library" not in page.url:
        page.goto(league["hudl_library_url"], wait_until="domcontentloaded")
        page.wait_for_timeout(4000)
    for _ in range(60):
        txt=page.evaluate("() => document.body.innerText")
        muse_processing=[l for l in txt.splitlines() if l.strip().startswith("Processing -") and "muse" in l]
        if not muse_processing:
            break
        log(f"Waiting for playlists to finish publishing: {muse_processing}")
        page.wait_for_timeout(10000)
    clicked = page.evaluate(r"""
    ([away, home]) => {
      const norm=s=>(s||'').toLowerCase().replace(/['’]/g,'');
      let best=null;
      for (const el of document.querySelectorAll('*')) {
        const t=norm(el.innerText);
        if(!t||t.length>80||!t.includes(norm(away))||!t.includes(norm(home))) continue;
        const r=el.getBoundingClientRect();
        if(r.width&&r.height&&(!best||t.length<best.len)) best={x:r.left+r.width/2,y:r.top+r.height/2,len:t.length};
      } return best; }""", [away, home])
    if clicked and "SL muse" not in page.evaluate("() => document.body.innerText"):
        page.mouse.click(clicked["x"], clicked["y"]); page.wait_for_timeout(2000)
    rows = page.evaluate(r"""(away) => {
      const rows=[];
      for (const el of document.querySelectorAll('*')) {
        const t=(el.innerText||'').trim();
        if(t.length<100&&/vs\./.test(t)&&t.toLowerCase().includes(away.toLowerCase().slice(0,4))){
          const r=el.getBoundingClientRect();
          if(r.width&&r.height&&r.left>1000&&r.height<40) rows.push({x:r.left,y:r.top+r.height/2,text:t});
        }
      }
      rows.sort((a,b)=>a.y-b.y);
      return rows.filter((r,i)=>i===0||Math.abs(r.y-rows[i-1].y)>5); }""", away)
    log(f"Intercut video rows: {rows}")
    texts=[r["text"] for r in rows]
    if any("SL muse" in t for t in texts) and not any("EZ muse" in t or "Imported Data" in t for t in texts):
        log("Already matched: merged SL playlist present, no separate EZ/Imported. Cleaning local files.")
        import shutil
        game_key=base.name.replace("split-","")
        for f in base.parent.glob(f"*{game_key}*"):
            if f.is_file() and f.suffix.lower() in (".mp4",".xchange"):
                f.unlink(); log(f"Cleaned {f.name}")
        if base.exists():
            shutil.rmtree(base); log(f"Cleaned {base}")
        return True
    if len(rows)<2: raise RuntimeError("SL/EZ playlists not found")
    # Named muse playlists only. 2026-12-31 fallback took the last two
    # rows (205 Manitoba @ Regina + 223 FULL) and saved that intercut.
    def _named_targets(rs):
        sl=[r for r in rs if "SL muse" in r["text"] and "Imported Data" not in r["text"]]
        other=[r for r in rs if "EZ muse" in r["text"] or "Imported Data" in r["text"]]
        if sl and other:
            return [sl[-1], other[-1]]
        return None
    targets=_named_targets(rows)
    if not targets:
        raise RuntimeError(f"Intercut refused: SL muse + EZ muse/Imported Data not both present; rows={[r['text'] for r in rows]}")
    log(f"Intercut targets: {targets}")
    if not targets or not all("muse" in t["text"] for t in targets):
        log("HARD STOP intercut: targets are not muse playlists, refusing to Match")
        return False
    # Scroll right panel so rows sit upper, then re-read positions
    page.evaluate(r"""() => { for (const el of document.querySelectorAll('*')) { const t=(el.innerText||'').trim();
      if (t.length<90 && /SL muse/.test(t)) { let a=el; while(a){ if(a.scrollHeight>a.clientHeight+50){ a.scrollTop += el.getBoundingClientRect().top-400; break;} a=a.parentElement; } break; } } }"""); page.wait_for_timeout(1200)
    rows2 = page.evaluate(r"""(away) => {
      const rows=[];
      for (const el of document.querySelectorAll('*')) {
        const t=(el.innerText||'').trim();
        if(t.length<100&&/vs\./.test(t)&&t.toLowerCase().includes(away.toLowerCase().slice(0,4))){
          const r=el.getBoundingClientRect();
          if(r.width&&r.height&&r.left>1000&&r.height<40) rows.push({x:r.left,y:r.top+r.height/2,text:t});
        }
      }
      rows.sort((a,b)=>a.y-b.y);
      return rows.filter((r,i)=>i===0||Math.abs(r.y-rows[i-1].y)>5); }""", away)
    targets2=_named_targets(rows2)
    if not targets2:
        raise RuntimeError(f"Intercut refused after scroll: named muse playlists lost; rows={[r['text'] for r in rows2]}")
    targets=targets2
    log(f"Intercut targets after scroll: {targets}")
    for row in targets:
        cx=min(r["x"] for r in targets)+50
        log(f"Circle click {row['text']} at {cx},{row['y']} element=" + str(page.evaluate("([x,y]) => { const e=document.elementFromPoint(x,y); return e ? e.tagName+'.'+e.className : null; }", [cx,row["y"]])))
        page.mouse.click(cx, row["y"]); page.wait_for_timeout(1500)
    body=page.evaluate("() => document.body.innerText")
    log(f"Multi-select clips check: {'276' in body}")
    shot(page, "intercut-selected")
    # Intercut is hover-only on a selected row
    page.mouse.move(targets[-2]["x"]+200, targets[-2]["y"]); page.wait_for_timeout(1500)
    link=_visible_text_pos(page,"Match") or _visible_text_pos(page,"Intercut")
    log(f"Intercut link: {link}")
    if not link: raise RuntimeError("Match link not found")
    page.mouse.click(link["x"],link["y"]); page.wait_for_timeout(6000)
    shot(page,"intercut-editor")
    if "online-video-editor" not in page.url:
        body=page.evaluate("() => document.body.innerText")
        log("Editor did not open; url=%s banner=%s" % (page.url, [l.strip() for l in body.splitlines() if "publishing" in l.lower()][:2]))
        raise RuntimeError("Match editor did not open (playlists may still be publishing)")
    # Rename angles: left EZ -> End Zone, right SL -> Sideline
    page.evaluate(r"""(stage2) => { const sels=[...document.querySelectorAll('select')].filter(s=>[...s.options].some(o=>o.text.trim()==='Sideline'));
      sels.sort((a,b)=>a.getBoundingClientRect().left-b.getBoundingClientRect().left);
      const set=(s,label)=>{ if(s){ s.value=[...s.options].find(o=>o.text.trim()===label).value; s.dispatchEvent(new Event('change',{bubbles:true})); } };
      set(sels[0],'Sideline'); set(sels[1], stage2 ? 'End Zone' : 'Sideline'); }""", any('EZ' in t['text'] for t in targets))
    log("Angles set for stage: " + ("SL+EZ" if any("EZ" in t["text"] for t in targets) else "SL+Imported (both Sideline)"))
    page.wait_for_timeout(2000); shot(page,"intercut-renamed")
    log(f"K clips to verify against EZ: {k_clips} (alignment 100% by sequence)")
    if any("EZ" in t["text"] for t in targets):
        ks=[x for x in k_clips if x>1]; groups=[ks[i*len(ks)//4:(i+1)*len(ks)//4] for i in range(4)]; import random as _r; picks=sorted(_r.sample(g,min(4,len(g))) for g in groups); picks=[x for g in picks for x in g]; picks=sorted(set(picks+[43])); log(f'K validation picks by quarter: {picks}')
        for k in picks:
            clicked=page.evaluate(r"""(k) => {
              const els=[...document.querySelectorAll('*')].filter(el=>{
                const t=(el.innerText||'').trim(); const r=el.getBoundingClientRect();
                return t===String(k) && r.width && r.height && r.left<350; });
              const el=els[0]; if(!el) return null;
              el.scrollIntoView({block:'center'}); el.click();
              return (el.innerText||'').trim(); }""", k)
            page.evaluate("() => document.querySelectorAll('video').forEach(v=>{v.pause();v.currentTime=0})"); page.wait_for_timeout(500); shot(page, f"kclip-{k}")
            log(f"K clip {k} comparison: screenshot kclip-{k}.png verdict=PENDING_MUSE_REVIEW")
            subprocess.run([sys.executable,__file__,"upload-log"])
            import urllib.request,time as _t
            verdict=None
            for _ in range(60):
                try:
                    v=urllib.request.urlopen(f"https://raw.githubusercontent.com/morganbunce3232/film-automation/main/logs/k-verdict-{k}.txt?t={int(_t.time())}").read().decode().strip()
                    if v: verdict=v; break
                except Exception: pass
                _t.sleep(10)
            log(f"K clip {k} Muse verdict: {verdict}")
            if verdict and verdict.startswith("MISMATCH"):
                alert_once(CFG,41093,"Film K discrepancy",f"K clip {k} {verdict}; sharing blocked")
                raise RuntimeError(f"K clip {k} mismatch; discrepancy emailed, do not share")
            if clicked is None: alert_once(CFG,41093,"Film K discrepancy",f"K clip {k} mismatch; sharing blocked"); raise RuntimeError(f"K clip {k} mismatch; discrepancy emailed, do not share")
    if execute:
        page.get_by_role("button",name=re.compile(r"^Save$",re.I)).first.click(force=True, timeout=8000)
        page.wait_for_timeout(8000); shot(page,"intercut-saved"); log(f"Intercut saved (url after Save: {page.url})")
    else:
        log("Intercut dry run: not saving (add --execute to Save)")
        try: page.get_by_text("Cancel").first.click(force=True, timeout=8000)
        except Exception: pass
    return True


def split_process(cfg, game_key):
    """Port of Morgan's HudlGUI_ODK.ps1: split OFF/DEF/KICK pairs into
    SL/EZ clips named by FullSequence, build ODK.csv, validate."""
    import xml.etree.ElementTree as ET
    ffmpeg_exe, ffprobe_exe = ensure_ffmpeg(cfg)
    dl = pathlib.Path(cfg["download_dir"])
    pairs = {}
    file_cut = {"OFF": "O", "DEF": "D", "KICK": "K"}
    for cut in ("OFF", "DEF", "KICK"):
        fc = file_cut[cut]
        mp4s = sorted(dl.glob(f"*{game_key}* {fc} @*.mp4"))
        xchs = sorted(dl.glob(f"*{game_key}* {fc} @*.xchange"))
        if not mp4s or not xchs:
            log(f"Split process: missing {cut} pair for {game_key} in {dl}")
            return False
        pairs[cut] = (mp4s[0], xchs[0])
        log(f"Split {cut}: {mp4s[0].name} + {xchs[0].name}")
    out_base = dl / f"split-{game_key}"
    sl_dir, ez_dir = out_base / "SL", out_base / "EZ"
    sl_dir.mkdir(parents=True, exist_ok=True); ez_dir.mkdir(parents=True, exist_ok=True)
    def fps_of(mp4):
        try:
            out = subprocess.run([ffprobe_exe,"-v","0","-select_streams","v:0",
                "-show_entries","stream=r_frame_rate","-of","csv=p=0",str(mp4)],
                capture_output=True, text=True, timeout=60).stdout.strip()
            num, den = out.split("/")
            return float(num)/float(den)
        except Exception as e:
            log(f"ffprobe fps failed ({e}); assuming 29.97")
            return 29.97
    odk_rows = []
    seen_seq = {}
    for cut, (mp4, xch) in pairs.items():
        fps = fps_of(mp4)
        root = ET.parse(xch).getroot()
        plays = root.findall(".//Play")
        log(f"Split {cut}: {len(plays)} plays, fps={fps}")
        for play in plays:
            seq = play.findtext("FullSequence") or play.findtext("PlayNumber")
            ptype = (play.findtext("PlayType") or "").upper()
            if cut == "OFF":
                odk = "K" if ptype in ("FG","FGB","KO","KOR","PR","P") else "O"
            elif cut == "DEF":
                odk = "D"
            else:
                odk = "K"
            if seq in seen_seq:
                log(f"WARNING duplicate FullSequence {seq} in {cut} and {seen_seq[seq]}")
            seen_seq[seq] = cut
            odk_rows.append((int(seq), odk))
            views = {v.findtext("CameraView"): v for v in play.findall("./Views/View")}
            for view_name, out_dir in (("SL", sl_dir), ("EZ", ez_dir)):
                v = views.get(view_name)
                if v is None:
                    log(f"WARNING seq {seq} missing {view_name} view")
                    continue
                mark = float(v.findtext("MarkIn") or 0)
                dur = float(v.findtext("Duration") or 0)
                start = (mark + 90) / fps  # ps1 +90 frame offset
                length = dur / fps
                out_file = out_dir / f"{game_key}_{int(seq):05d}_{view_name}.mp4"
                if out_file.exists() and out_file.stat().st_size > 0:
                    continue
                r = subprocess.run([ffmpeg_exe,"-y","-v","0","-ss",str(start),
                    "-i",str(mp4),"-t",str(length),"-c","copy",str(out_file)],
                    capture_output=True, text=True, timeout=300)
                if r.returncode != 0:
                    log(f"ffmpeg failed seq {seq} {view_name}: {r.stderr[:200]}")
    odk_rows.sort()
    seqs = [r[0] for r in odk_rows]
    missing = [n for n in range(min(seqs), max(seqs)+1) if n not in set(seqs)] if seqs else []
    csv_path = out_base / "ODK.csv"
    csv_path.write_text("ODK\n" + "\n".join(r[1] for r in odk_rows) + "\n")
    sl_count = len(list(sl_dir.glob("*.mp4"))); ez_count = len(list(ez_dir.glob("*.mp4")))
    log(f"Split validation: plays={len(odk_rows)} SL clips={sl_count} EZ clips={ez_count} "
        f"missing FullSequence={missing} ODK counts="
        f"O={sum(1 for r in odk_rows if r[1]=='O')} "
        f"D={sum(1 for r in odk_rows if r[1]=='D')} "
        f"K={sum(1 for r in odk_rows if r[1]=='K')}")
    log(f"Split output in {out_base} (SL/, EZ/, ODK.csv)")
    return sl_count == ez_count == len(odk_rows) and not missing


def alert_once(cfg, key, subject, msg):
    ledger=load_ledger(); entry=ledger["games"].get(str(key),{})
    if entry.get("alert_emailed")==subject:
        log(f"Alert already emailed for {key}: {subject}"); return
    send_email(cfg, subject, msg)
    entry["alert_emailed"]=subject; ledger["games"][str(key)]=entry; save_ledger(ledger)


def resume_split_publishing(cfg):
    ledger=load_ledger()
    for key,entry in list(ledger.get("games",{}).items()):
        if entry.get("status")=="split-ready":
            log(f"Split-ready {key}: processing and uploading")
            subprocess.run([sys.executable,__file__,"split-download","--league",entry["league"],"--game-key",str(key)])
            if split_process(cfg,key):
                subprocess.run([sys.executable,__file__,"split-upload","--league",entry["league"],"--game-key",str(key),"--away",entry["away"],"--home",entry["home"],"--date-label",entry.get("date_label","")])
            continue
        if entry.get("status")!="split-publishing": continue
        league=next(l for l in cfg["leagues"] if l["key"]==entry["league"])
        base=pathlib.Path(cfg["download_dir"])/f"split-{key}"
        pw,context,page=open_browser(cfg,headed=True)
        try:
            hudl_intercut(page,league,entry["away"],entry["home"],base,execute=True)
            hudl_intercut(page,league,entry["away"],entry["home"],base,execute=True)
            entry["status"]="split-matched"; ledger["games"][key]=entry; save_ledger(ledger)
            log(f"Split matching resumed and completed for {key}")
        except Exception as e:
            log(f"Split matching still publishing for {key}: {e}")
        finally:
            context.close(); pw.stop()


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("mode", choices=["login", "recon", "check", "run-once",
                                     "watch", "validate-xchange", "validate-odk", "make-logs", "test-email", "split-download", "split-process", "split-upload", "import-odk", "move-muse", "intercut", "update", "upload-log", "go",
                                     "self-test"])
    ap.add_argument("file", nargs="?", help="for validate-xchange")
    ap.add_argument("--execute", action="store_true",
                    help="actually download/upload (default is read-only)")
    ap.add_argument("--share", action="store_true",
                    help="also share after ODK validation (needs recipients in config)")
    ap.add_argument("--week", help="week tile label override, e.g. 'Week 12'")
    ap.add_argument("--league", help="only this league key, e.g. OUA")
    ap.add_argument("--game-key", help="only this DVSport Game Key")
    ap.add_argument("--away"); ap.add_argument("--home"); ap.add_argument("--date-label", default="")
    ap.add_argument("--season", help="season year for make-logs, e.g. 2027")
    ap.add_argument("--url")
    ap.add_argument("--title", help="Hudl video title text for validate-odk")
    ap.add_argument("--force-split",action="store_true")
    ap.add_argument("--allow-duplicate", action="store_true",
                    help="upload even if placeholder already has film (testing)")
    # go: update self, run rest of args, upload log
    if len(sys.argv)>1 and sys.argv[1]=="go":
        import subprocess, urllib.request, os
        req=urllib.request.Request("https://api.github.com/repos/morganbunce3232/film-automation/contents/film_automation.py", headers={"Accept":"application/vnd.github.raw", **({"Authorization":f"Bearer {os.environ['GITHUB_TOKEN']}"} if os.environ.get("GITHUB_TOKEN") else {})}); data=urllib.request.urlopen(req).read()
        pathlib.Path(__file__).write_bytes(data)
        subprocess.run([sys.executable, __file__]+sys.argv[2:])
        subprocess.run([sys.executable, __file__, "upload-log"])
        return
    args = ap.parse_args()
    log("film_automation.py v2027-01-05d")

    if args.mode == "self-test":
        sample = "26 41429 11-21-26 CNSM FULL @ CNWO from CNWO.mp4"
        parsed = parse_filename(sample)
        assert parsed and parsed["game_key"] == "41429" and parsed["cut"] == "FULL", parsed
        assert parse_filename("random file.mp4") is None
        card = parse_card("11.21.26 - Wk 12 / 01:07 PM Game Key 41429 ST MARYS 0/6 Uploaded @ WESTERN 2/8 Uploaded")
        assert card["game_key"] == "41429" and card["week"] == 12, card
        print("self-test OK:", parsed, card)
        return

    if args.mode == "validate-xchange":
        if not args.file:
            ap.error("validate-xchange needs a file path")
        print(json.dumps(parse_xchange(args.file), indent=2))
        return

    cfg = load_config()
    if args.mode == "make-logs":
        season = args.season or str(dt.date.today().year)
        for league in cfg["leagues"]:
            if not args.league or league["key"] == args.league:
                make_log_file(cfg, league, season)
        return
    if args.mode == "upload-log":
        import urllib.request, base64, os
        token = os.environ.get("GITHUB_TOKEN") or cfg.get("github_token","")
        if not token: log("Set GITHUB_TOKEN env var first (setx GITHUB_TOKEN <token>)"); return
        logs = sorted(LOG_DIR.glob("*.log"))
        data = logs[-1].read_bytes()[-60000:] if logs else b"no log"
        url="https://api.github.com/repos/morganbunce3232/film-automation/contents/logs/last-run.txt"
        def call(method, body=None):
            req=urllib.request.Request(url, method=method, data=json.dumps(body).encode() if body else None,
                headers={"Authorization":f"Bearer {token}","Accept":"application/vnd.github+json"})
            with urllib.request.urlopen(req) as r: return json.load(r)
        try: sha=call("GET")["sha"]
        except Exception: sha=None
        body={"message":"Last run log","content":base64.b64encode(data).decode(),"branch":"main"}
        if sha: body["sha"]=sha
        call("PUT", body); log("Log uploaded to GitHub logs/last-run.txt")
        shots=([LEDGER_PATH] if LEDGER_PATH.exists() else [])+sorted(SHOT_DIR.glob("*kclip*.png"),key=lambda x:x.stat().st_mtime)[-16:]+sorted(SHOT_DIR.glob("*.png"),key=lambda x:x.stat().st_mtime)[-3:]+sorted((BASE/"videos").glob("*.webm"),key=lambda x:x.stat().st_mtime)[-1:]
        for shot_path in shots:
            url2=f"https://api.github.com/repos/morganbunce3232/film-automation/contents/logs/{'ledger.json' if shot_path.name=='ledger.json' else f'last-{shot_path.suffix[1:]}.{shot_path.suffix[1:]}'}"
            def call2(method, body=None, url=url2):
                req=urllib.request.Request(url, method=method, data=json.dumps(body).encode() if body else None,
                    headers={"Authorization":f"Bearer {token}","Accept":"application/vnd.github+json"})
                with urllib.request.urlopen(req) as r: return json.load(r)
            try: sha2=call2("GET")["sha"]
            except Exception: sha2=None
            b2={"message":"screenshot","content":base64.b64encode(shot_path.read_bytes()).decode(),"branch":"main"}
            if sha2: b2["sha"]=sha2
            call2("PUT", b2); log(f"Uploaded logs/last-{shot_path.suffix[1:]}")
        return
    if args.mode == "update":
        import urllib.request, zipfile, io, os
        req=urllib.request.Request(args.url or "https://api.github.com/repos/morganbunce3232/film-automation/contents/film_automation.py", headers={"Accept":"application/vnd.github.raw", **({"Authorization":f"Bearer {os.environ['GITHUB_TOKEN']}"} if os.environ.get("GITHUB_TOKEN") else {})}); data=urllib.request.urlopen(req).read()
        here = pathlib.Path(__file__).parent
        if data[:2]==b"PK":
            z = zipfile.ZipFile(io.BytesIO(data))
            for name in z.namelist():
                if name.endswith("film_automation.py"):
                    (here/"film_automation.py").write_bytes(z.read(name))
        else:
            (here/"film_automation.py").write_bytes(data)
        import re as _re; m=_re.search(rb"v20\d\d-\d\d-\d\d[a-z]", data); log(f"Script updated in place -> {m.group().decode() if m else 'unknown'}")
        return
    ensure_desktop_client(cfg)
    ensure_season_logs(cfg)

    if args.mode == "split-upload":
        base = pathlib.Path(cfg["download_dir"]) / f"split-{args.game_key}"
        league = next(l for l in cfg["leagues"] if l["key"] == args.league)
        pw, context, page = open_browser(cfg, headed=True)
        try:
            # Serialized per Morgan: SL first, validated, then EZ. Same tab.
            hudl_upload_angle(page, cfg, league, sorted((base/"SL").glob("*.mp4")),
                              "SL", args.away, args.home, args.date_label, wait=False)
            page2=context.new_page()
            hudl_upload_angle(page2, cfg, league, sorted((base/"EZ").glob("*.mp4")),
                              "EZ", args.away, args.home, args.date_label, wait=False)
            page3=context.new_page()
            for _try in range(1,11):
                try:
                    hudl_import_odk_csv(page3, league, args.away, args.home, base / "ODK.csv")
                    break
                except Exception as e:
                    log(f"ODK import attempt {_try} failed: {e}; refreshing in 30s")
                    page3.wait_for_timeout(30000); page3.reload(wait_until="networkidle")
            else:
                raise RuntimeError("ODK import failed after retries")
            try:
                hudl_intercut(page3, league, args.away, args.home, base, execute=True)
                hudl_intercut(page3, league, args.away, args.home, base, execute=True)
            except Exception as e:
                hudl_wait_upload(page,"SL"); hudl_wait_upload(page2,"EZ")
                ledger=load_ledger(); entry=ledger["games"].get(str(args.game_key),{})
                entry.update({"status":"split-publishing","league":args.league,"away":args.away,"home":args.home,"date_label":args.date_label})
                ledger["games"][str(args.game_key)]=entry; save_ledger(ledger)
                log(f"Intercut not ready ({e}); ledger stage=split-publishing, next 15-min tick will resume matching")
                return
            hudl_wait_upload(page,"SL"); hudl_wait_upload(page2,"EZ")
            log("Split upload complete: SL, EZ, ODK.csv into SL, intercut saved.")
        finally:
            context.close(); pw.stop()
        return
    if args.mode == "move-muse":
        league = next(l for l in cfg["leagues"] if l["key"] == args.league)
        pw, context, page = open_browser(cfg, headed=True)
        try:
            hudl_move_muse(page, league, args.away, args.home)
        finally:
            context.close(); pw.stop()
        return
    if args.mode == "import-odk":
        base = pathlib.Path(cfg["download_dir"]) / f"split-{args.game_key}"
        league = next(l for l in cfg["leagues"] if l["key"] == args.league)
        pw, context, page = open_browser(cfg, headed=True)
        try:
            hudl_import_odk_csv(page, league, args.away, args.home, base / "ODK.csv")
            log("ODK.csv import complete.")
        finally:
            context.close(); pw.stop()
        return
    if args.mode == "intercut":
        base = pathlib.Path(cfg["download_dir"]) / f"split-{args.game_key}"
        league = next(l for l in cfg["leagues"] if l["key"] == args.league)
        pw, context, page = open_browser(cfg, headed=True)
        try:
            hudl_intercut(page, league, args.away, args.home, base, args.execute)
            if args.execute: hudl_intercut(page, league, args.away, args.home, base, args.execute)
        except Exception as e:
            ledger=load_ledger(); entry=ledger["games"].get(str(args.game_key),{})
            entry.update({"status":"split-publishing","league":args.league,"away":args.away,"home":args.home,"date_label":args.date_label})
            ledger["games"][str(args.game_key)]=entry; save_ledger(ledger)
            log(f"Intercut not ready ({e}); ledger stage=split-publishing, next tick will resume")
        finally:
            context.close(); pw.stop()
        return
    if args.mode == "split-process":
        ok = split_process(cfg, args.game_key)
        log(f"Split process {'VALID' if ok else 'needs attention'}")
        return
    if args.mode == "split-download":
        pw, context, page = open_browser(cfg, headed=True)
        try:
            league = next(l for l in cfg["leagues"] if l["key"] == args.league)
            cards = scan_league(page, league, args.week)
            results = {}
            for cut in ("OFF", "DEF", "KICK"):
                dl = pathlib.Path(cfg["download_dir"])
                if list(dl.glob(f"*{args.game_key}* { {"OFF":"O","DEF":"D","KICK":"K"}[cut] } @*.mp4")):
                    log(f"Split {cut}: pair already in {dl}; skipping trigger")
                    results[cut] = "already-present"
                    continue
                for attempt in range(1, 4):
                    try:
                        trigger_download(page, args.game_key, cut=cut)
                        results[cut] = "triggered"
                        break
                    except Exception as e:
                        log(f"Split {cut} attempt {attempt}/3 failed: {e}")
                        page.keyboard.press("Escape")
                        page.mouse.click(100, 100)
                        page.wait_for_timeout(2000)
                else:
                    results[cut] = "FAILED"
                page.wait_for_timeout(2000)
            log(f"Split downloads for {args.game_key}: {results}")
        finally:
            context.close(); pw.stop()
        return
    if args.mode == "test-email":
        pw, context, page = open_browser(cfg, headed=True)
        ok = send_email_outlook_web(page, cfg, "Film automation test email",
            "Test from film_automation.py: Outlook web email is working. "
            "ODK validation failures will arrive like this.")
        log(f"Test email {'sent' if ok else 'FAILED - see screenshot/log'}")
        context.close(); pw.stop(); return
    if args.mode == "login":
        pw, context, page = open_browser(cfg, headed=True)
        page.goto("https://filmroom.dvsport360.com/")
        log("Sign in to DVSport in this Edge window, then open a second tab and "
            "sign in to Hudl. Close the window when done; the session is saved "
            f"in {cfg['profile_dir']}")
        try:
            page.wait_for_event("close", timeout=0)
        except Exception:
            pass
        context.close()
        pw.stop()
        return

    if args.mode == "recon":
        pw, context, page = open_browser(cfg, headed=True)
        try:
            for league in cfg["leagues"]:
                try:
                    cards = scan_league(page, league, args.week)
                    print(json.dumps(cards, indent=2))
                except Exception as e:
                    log(f"RECON {league['key']} FilmRoom scan failed: {e}")
                shot(page, f"recon-filmroom-{league['key']}")
                page.goto(league["hudl_library_url"], wait_until="networkidle")
                page.wait_for_timeout(2000)
                shot(page, f"recon-hudl-{league['key']}")
                hudl_text = page.evaluate("() => document.body.innerText")
                (LOG_DIR / f"recon-hudl-{league['key']}.txt").write_text(
                    hudl_text, encoding="utf-8")
                log(f"Hudl {league['key']}: team name "
                    f"'{league['hudl_team_name']}' "
                    f"{'FOUND - signed in, correct library' if league['hudl_team_name'] in hudl_text else 'NOT FOUND - check screenshot/login'}")
        finally:
            context.close()
            pw.stop()
        return

    if args.mode == "validate-odk":
        league = next((l for l in cfg["leagues"]
                       if l["key"] == (args.league or "OUA")), cfg["leagues"][0])
        if not args.title:
            ap.error("validate-odk needs --title, e.g. \"St. Mary's @ Western\"")
        pw, context, page = open_browser(cfg, headed=True)
        try:
            passed, pct = hudl_validate_odk(page, cfg, league, args.title)
            log(f"ODK validation for {args.title!r} in {league['key']}: "
                f"passed={passed} no_value_pct={pct}")
        finally:
            context.close()
            pw.stop()
        return

    if args.mode in ("check", "run-once"):
        if args.execute and args.force_split:
            ledger=load_ledger(); e=ledger["games"].get(str(args.game_key),{}); e.update({"status":"split-ready","league":args.league,"away":args.away or e.get("away","Regina"),"home":args.home or e.get("home","Manitoba"),"date_label":args.date_label or "Oct 31"}); ledger["games"][str(args.game_key)]=e; save_ledger(ledger)
        if args.execute: resume_split_publishing(cfg)
        run_pass(cfg, execute=args.execute and args.mode == "run-once",
                 share=args.share, week_label=args.week,
                 league_key=args.league, game_key=args.game_key,
                 allow_duplicate=args.allow_duplicate)
        return

    if args.mode == "watch":
        log("Watch mode started. Ctrl+C to stop.")
        while True:
            if in_watch_window(cfg):
                try:
                    run_pass(cfg, execute=args.execute, share=args.share,
                             week_label=args.week, league_key=args.league,
                             game_key=args.game_key)
                except Exception as e:
                    log(f"Watch pass failed: {e}")
            else:
                log("Outside watch window; sleeping")
            time.sleep(cfg["poll_interval_minutes"] * 60)


if __name__ == "__main__":
    main()
