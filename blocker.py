# required packages
import time
import os
import re
import json
import queue
import subprocess
import threading
import psutil
import pyautogui
import keyboard
import win32gui
import win32process
import win32api
import win32con
import win32com.client
import pythoncom
import uiautomation as auto
import sys
from urllib.parse import urlparse

pyautogui.FAILSAFE = False

# Blocking directories & constants
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
BLOCKLIST_FILE = os.path.join(SCRIPT_DIR, "blocklist.txt")
HISTORY_FILE = os.path.join(SCRIPT_DIR, "history.txt")
DOC_TITLES_FILE = os.path.join(SCRIPT_DIR, "doc_titles.json")
BROWSERS = ["chrome.exe", "msedge.exe", "firefox.exe"] #still needs to be updated to have exact firefox.exe present


# Redirect console prints to a log file so JAWS doesn't read terminal output
LOG_FILE = os.path.join(SCRIPT_DIR, "blocker.log")
sys.stdout = open(LOG_FILE, "a", encoding="utf-8", buffering=1)

# Permanent defaults that can NEVER be removed from the blocklist
DEFAULT_APPS = [
    "whatsapp.root.exe",
    "discord.exe",
    "slack.exe"
]
DEFAULT_SITES = [
    "mail.google.com",
    "docs.google.com/spreadsheets",
    "chat.google.com",
    "slack.com",
    "whatsapp.com",
    "discord.com"
]

PROTECTED_APPS = {a.lower() for a in DEFAULT_APPS}
PROTECTED_SITES = {s.lower() for s in DEFAULT_SITES}

last_blocklist_mtime = 0 #track time between block actions to prevent concurrent/accidental blocks
stop_event = threading.Event() #var for stop thread
blocklist_lock = threading.Lock()  #var for lock thread to prevent overwriting/incorrect read from the blocklist
block_action_lock = threading.Lock() #var for lock thread to prevent concurrent/blended audio
last_minimize_time = 0.0 #track time betwen close tab actions so only one tab closes at a time
last_add_hotkey_time = 0.0  #track time between hotkey shortcuts to prevent interrupts
recently_isolated_sites = {}     # site_id -> timestamp cooldown
isolated_window_handles = set()  # HWNDs spawned in minimized isolation

# Instant foreground browser cache so Win+Shift+A doesn't wait on UI Automation
_fg_browser_cache = {"hwnd": None, "url": None, "title": None, "ts": 0.0}

#overrides for multi-path services and irregular capitalization
APP_FRIENDLY_NAMES = {
    "chrome.exe": "Google Chrome",
    "msedge.exe": "Microsoft Edge",
    "firefox.exe": "Firefox",
    "code.exe": "Visual Studio Code",
    "windowsterminal.exe": "Windows Terminal",
    "powershell.exe": "PowerShell",
    "cmd.exe": "Command Prompt",
    "explorer.exe": "File Explorer",
    "winword.exe": "Microsoft Word",
    "excel.exe": "Microsoft Excel",
    "spotify.exe": "Spotify",
    "discord.exe": "Discord",
    "slack.exe": "Slack",
    "whatsapp.exe": "WhatsApp",
    "whatsapp.root.exe": "WhatsApp"
}

#not inclusive, but some revealed to us through testing. More for clarit
SITE_FRIENDLY_OVERRIDES = {
    "docs.google.com/document": "Google Docs",
    "docs.google.com/spreadsheets": "Google Sheets",
    "docs.google.com/presentation": "Google Slides",
    "docs.google.com/forms": "Google Forms",
    "docs.google.com": "Google Docs Home",
    "calendar.google.com": "Google Calendar",
    "drive.google.com": "Google Drive",
    "mail.google.com": "Gmail",
    "meet.google.com": "Google Meet",
    "chat.google.com": "Google Chat",
    "web.whatsapp.com": "WhatsApp",
    "whatsapp.com": "WhatsApp",
    "discord.com": "Discord",
    "youtube.com": "YouTube",
    "github.com": "GitHub",
    "linkedin.com": "LinkedIn"
}


# --- Zero-Latency Persistent Speech Engine ---
_speech_queue = queue.Queue() #queue to prevent interrupted speech/missed output
_speech_ready = threading.Event()


def _speech_worker():
    """Routes speech through JAWS if running, falling back to SAPI.SpVoice."""
    pythoncom.CoInitialize()
    jaws = None
    speaker = None

    try:
        try:
            jaws = win32com.client.Dispatch("FreedomSci.JawsApi")
        except Exception:
            jaws = None

        _speech_ready.set()

        while True:
            item = _speech_queue.get()
            if item is None:
                break
            text, wait_done = item
            try:
                # JAWS first.
                # SayString(text, True) interrupts current JAWS speech and returns True if JAWS is running.
                if jaws is not None and jaws.SayString(text, False):
                    continue

                # Fallback to SAPI5 if JAWS is not running or not installed
                if speaker is None:
                    speaker = win32com.client.Dispatch("SAPI.SpVoice")
                    speaker.Rate = 5

                is_speaking = (speaker.Status.RunningState == 2)
                if wait_done:
                    flags = 2 if is_speaking else 0
                else:
                    flags = (1 | 2) if is_speaking else 1
                speaker.Speak(text, flags)
            except Exception:
                pass
    finally:
        pythoncom.CoUninitialize()


_speech_thread = threading.Thread(target=_speech_worker, daemon=True) #assing thread to speech
_speech_thread.start() # start speaking thread, always running while program running
_speech_ready.wait(timeout=2.0) #wait for speech input


def speak_text(text, wait_done=False):
    """Queues text for immediate speech with zero COM/engine initialization delay."""
    while not _speech_queue.empty():
        try:
            old = _speech_queue.get_nowait()
            if old is None:
                _speech_queue.put(None)
                break
        except queue.Empty:
            break
    _speech_queue.put((text, wait_done)) #assign text to the queue


# --- Google Doc Title Cache & Dynamic String Formatting ---

def _load_doc_titles():
    """Loads persisted Google Doc ID -> Title mappings from disk."""
    if os.path.exists(DOC_TITLES_FILE):
        try:
            with open(DOC_TITLES_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return {k.lower(): v for k, v in data.items() if isinstance(v, str)}
        except Exception:
            pass
    return {}


def _save_doc_titles():
    """Saves Google Doc ID -> Title mappings to disk."""
    try:
        with open(DOC_TITLES_FILE, "w", encoding="utf-8") as f:
            json.dump(doc_titles, f, indent=2)
    except Exception:
        pass


doc_titles = _load_doc_titles()


def _extract_doc_id(text):
    """Extracts the canonical lowercase Google Doc ID from any URL or site entry."""
    if not text:
        return None
    match = re.search(r"docs\.google\.com/document/(?:a/[^/]+/)?d/([^/?#]+)", text, re.IGNORECASE)
    if match:
        return match.group(1).lower()
    return None


def extract_google_doc_title_from_hwnd(hwnd):
    """Extracts the clean document title from a browser window's title bar (even with profile suffixes)."""
    if not hwnd:
        return None
    try:
        raw_title = win32gui.GetWindowText(hwnd).strip() #get title bar text and strip out whitespace
        if not raw_title:
            return None

        if " - Google Docs" in raw_title:
            doc_title = raw_title.split(" - Google Docs")[0].strip() #get only title parts
            if doc_title:
                return doc_title

        parts = [p.strip() for p in raw_title.split(" - ") if p.strip()]
        for idx, part in enumerate(parts):
            if part.lower() in ("google chrome", "microsoft edge", "mozilla firefox"): #remove browser extension
                parts = parts[:idx]
                break

        if len(parts) > 1 and parts[-1].lower() == "google docs":
            parts.pop()

        if parts:
            doc_title = " - ".join(parts).strip()
            if doc_title and doc_title.lower() not in ("google docs", "new tab"):
                return doc_title 
    except Exception:
        pass
    return None


def remember_google_doc_title(site_id, hwnd=None, fallback_title=None):
    """Captures and stores the human-readable title keyed by canonical Google Doc ID."""
    doc_id = _extract_doc_id(site_id)
    if not doc_id:
        return None

    title = extract_google_doc_title_from_hwnd(hwnd) if hwnd else None
    if not title:
        title = fallback_title

    # Never save a raw URL or doc ID as the friendly title
    if title and ("docs.google.com" in title.lower() or "/" in title or doc_id in title.lower()):
        title = None

    if title:
        if doc_titles.get(doc_id) != title:
            doc_titles[doc_id] = title
            threading.Thread(target=_save_doc_titles, daemon=True).start()
        return title

    return doc_titles.get(doc_id)


def format_friendly_app_name(exe_name):
    """Converts any executable name into a clean spoken name."""
    clean = exe_name.lower().strip() #convert to lowercase and remove any leading/trailing whi
    if clean in APP_FRIENDLY_NAMES:
        return APP_FRIENDLY_NAMES[clean]

    base = clean.removesuffix(".root.exe").removesuffix(".exe") #remove any execultable extensions, could update as more are revealed to us
    return base.replace(".", " ").replace("-", " ").replace("_", " ").title() #title case for debugging/terminal output


def format_friendly_site_name(site_entry, hwnd=None):
    """Dynamically converts any domain, URL, or specific Google Doc into a clean spoken name."""
    raw_clean = (
        site_entry.strip()
        .removeprefix("https://")
        .removeprefix("http://")
        .removeprefix("www.")
        .split("?")[0]
        .split("#")[0]
        .rstrip("/")
    )
    clean = raw_clean.lower()

    # Specific Google Doc -> Always return cached/live Doc Title or "Google Doc" (never the URL/ID)
    doc_id = _extract_doc_id(raw_clean)
    if doc_id:
        if hwnd:
            live_title = remember_google_doc_title(raw_clean, hwnd=hwnd)
            if live_title:
                return live_title
        cached_title = doc_titles.get(doc_id)
        if cached_title:
            return cached_title
        return "Google Doc"

    # Exact override match (e.g., docs.google.com/spreadsheets -> Google Sheets)
    if clean in SITE_FRIENDLY_OVERRIDES:
        return SITE_FRIENDLY_OVERRIDES[clean]

    # Strip any remaining path so links like "youtube.com/watch..." become "YouTube"
    host = clean.split("/")[0]
    if host in SITE_FRIENDLY_OVERRIDES:
        return SITE_FRIENDLY_OVERRIDES[host]

    # UMich subdomains (e.g., atlas.ai.umich.edu -> Atlas.Ai, canvas.umich.edu -> Canvas)
    if host.endswith(".umich.edu"):
        sub = host.removesuffix(".umich.edu")
        parts = [p.replace("-", " ").replace("_", " ").title() for p in sub.split(".") if p]
        return ".".join(parts)

    # Extract core domain name (e.g., mail.google.com -> Google, sub.example.com -> Example)
    parts = [p for p in host.split(".") if p]
    if len(parts) >= 3 and parts[-2] in ("co", "com", "org", "net", "edu", "gov"):
        core = parts[-3]
    elif len(parts) >= 2:
        core = parts[-2]
    elif parts:
        core = parts[0]
    else:
        return "Website"

    return core.replace("-", " ").replace("_", " ").title()


# --- Screen & Shortcut Readout Helpers ---
def read_shortcuts_aloud():
    """Reads all available keyboard shortcuts and their descriptions aloud."""
    summary = (
        "Available shortcuts: "
        "Windows Shift A, add the active app or specific webpage to the blocklist and minimize it if on an external monitor. "
        "Windows Shift U, undo the last removable item added to the blocklist. "
        "Windows Shift Q, read out the active windows on your laptop and external monitor. "
        "Windows Shift B, read out all currently blocked apps and websites. "
        "Windows Shift I, read out this list of shortcuts. "
        "Windows Shift X, exit the blocker."
    ) #hardcoded text for shortcuts, will need to be updated if more added
    print(f"[SHORTCUTS READOUT] {summary}")
    speak_text(summary)


def format_window_summary(hwnd, raw_title):
    """Formats a window as 'App Name - Brief Summary'."""
    try:
        _, pid = win32process.GetWindowThreadProcessId(hwnd) #retrive the process Id of the application that owns a specific window
        proc_name = psutil.Process(pid).name().lower() #look up a running system process by its process id and convert name to lower case
    except Exception:
        proc_name = ""

    app_name = format_friendly_app_name(proc_name) if proc_name else "Unknown App" #get app name
    parts = [p.strip() for p in raw_title.split(" - ") if p.strip()]

    # Case 1: Web Browsers -> "Google Chrome - Site Name"
    if proc_name in BROWSERS:
        if len(parts) > 1 and parts[-1].lower() in (
            "google chrome", "microsoft edge", "mozilla firefox"
        ):
            parts.pop()

        if len(parts) >= 2:
            site_name = parts[-1]
        elif parts:
            site_name = parts[0]
        else:
            return app_name

        if "." in site_name and " " not in site_name:
            site_name = format_friendly_site_name(site_name)

        if len(site_name) > 30: 
            site_name = site_name[:30].rsplit(" ", 1)[0] + "..."  #only provide the first 30 characters to keep output brief

        return f"{app_name} - {site_name}"

    # Case 2: Desktop Apps -> "Visual Studio Code - blocker.py"
    if parts:
        brief = parts[0]
        if brief.lower() == app_name.lower():
            return app_name
        if len(brief) > 30:
            brief = brief[:30].rsplit(" ", 1)[0] + "..."
        return f"{app_name} - {brief}"

    return app_name


def is_window_on_external_monitor(hwnd):
    """Returns True if the given window handle resides on a non-primary (external) monitor."""
    try:
        monitor = win32api.MonitorFromWindow(hwnd, win32con.MONITOR_DEFAULTTONEAREST) #finds monitor handle
        monitor_info = win32api.GetMonitorInfo(monitor) #get detailed properities of the monitor
        is_primary = bool(monitor_info.get("Flags", 0) & win32con.MONITORINFOF_PRIMARY) #identify if we're on the laptop or secondary screen
        return not is_primary
    except Exception:
        return False


def describe_open_screens():
    """Finds only the frontmost (top) visible window on each screen and reads it aloud."""
    laptop_top = None
    external_top = None

    ignored_titles = {
        "Program Manager", "Settings", "Windows Input Experience",
        "OmApSvcBroker", "Realtek Audio Console", "Microsoft Text Input Application"
    }

    def enum_windows_callback(hwnd, _):
        nonlocal laptop_top, external_top

        if laptop_top and external_top:
            return False

        if not win32gui.IsWindowVisible(hwnd) or win32gui.IsIconic(hwnd): #returns true if a windpw is hidden or minimi
            return True

        ex_style = win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE) #retrieve the current extended window styles of a specific Windows application window
        if ex_style & win32con.WS_EX_TOOLWINDOW:
            return True

        left, top, right, bottom = win32gui.GetWindowRect(hwnd) #retrieve the screen coordinates of a specific window's outer bounding box
        if (right - left) <= 0 or (bottom - top) <= 0:
            return True

        title = win32gui.GetWindowText(hwnd).strip() #retrieves the title bar of a specific window
        if not title or title in ignored_titles:
            return True

        summary_label = format_window_summary(hwnd, title) #format the summary to be read aloud
 
        if not is_window_on_external_monitor(hwnd) and laptop_top is None:
            laptop_top = summary_label
        elif is_window_on_external_monitor(hwnd) and external_top is None:
            external_top = summary_label

        return True

    try:
        win32gui.EnumWindows(enum_windows_callback, None) #loop through all top-level windows and pass to this function
    except Exception:
        pass

    speech_parts = []
    if laptop_top:
        speech_parts.append(f"Laptop screen: {laptop_top}.")
    else:
        speech_parts.append("Laptop has no active windows.")

    if external_top:
        speech_parts.append(f"External monitor: {external_top}.")
    else:
        speech_parts.append("External monitor has no active window.")

    summary = " ".join(speech_parts)
    print(f"[SCREEN READOUT] {summary}")
    speak_text(summary)


# --- Domain & Specific Google Doc Extraction ---

def extract_site_identifier(url):
    """
    Extracts a normalized identifier from a URL:
    - All Google Sheets -> 'docs.google.com/spreadsheets'
    - Specific Google Doc -> 'docs.google.com/document/d/<DOC_ID>'
    - Standard sites -> base domain (e.g., 'mail.google.com', 'youtube.com')
    """
    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    parsed = urlparse(url) #break into named attributes with tuple style access
    host = parsed.netloc.split(":")[0].lower().removeprefix("www.")
    raw_path_parts = [p for p in parsed.path.split("/") if p]
    lower_path_parts = [p.lower() for p in raw_path_parts]

    # Google ecosystem apps
    if host == "docs.google.com" and lower_path_parts:
        offset = 2 if (len(lower_path_parts) >= 3 and lower_path_parts[0] == "a") else 0
        if len(lower_path_parts) > offset:
            doc_type = lower_path_parts[offset]

            if doc_type == "spreadsheets":
                return "docs.google.com/spreadsheets"

            if doc_type == "document":
                if len(lower_path_parts) >= offset + 3 and lower_path_parts[offset + 1] == "d":
                    doc_id = raw_path_parts[offset + 2]
                    return f"docs.google.com/document/d/{doc_id}"
                return "docs.google.com/document"

            if doc_type in ("presentation", "forms"):
                return f"docs.google.com/{doc_type}"

    if host == "google.com" or host.endswith(".google.com"):
        return host

    if host.endswith(".umich.edu"):
        return host

    parts = host.split(".")
    if len(parts) >= 3 and parts[-2] in ("co", "com", "org", "net", "edu", "gov"):
        return ".".join(parts[-3:])
    if len(parts) >= 2:
        return ".".join(parts[-2:])
    return host


def normalize_site_entry(raw_site):
    """Preserves specific Google Doc IDs (case-sensitive) or extracts normalized domain."""
    clean = raw_site.strip()
    if not clean:
        return ""
    stripped = clean.removeprefix("https://").removeprefix("http://").removeprefix("www.").rstrip("/")
    if stripped.lower().startswith("docs.google.com/"):
        return extract_site_identifier(stripped)
    if "/" in stripped:
        return stripped.lower()
    return extract_site_identifier(clean)


def _enforce_protected_defaults(apps, sites, history):
    """Ensures permanent defaults are always present and never in undo history."""
    for default_app in DEFAULT_APPS:
        if default_app not in apps:
            apps.insert(0, default_app)

    for default_site in DEFAULT_SITES:
        if default_site not in sites:
            sites.insert(0, default_site)

    clean_history = []
    for entry in history:
        if ":" not in entry:
            continue
        item_type, item_name = entry.split(":", 1)
        if item_type == "app" and item_name.lower() in PROTECTED_APPS:
            continue
        if item_type == "site" and item_name.lower() in PROTECTED_SITES:
            continue
        clean_history.append(entry)

    return apps, sites, clean_history


def _write_files_unlocked(data):
    """Writes blocklist.txt and history.txt while blocklist_lock is already held."""
    global last_blocklist_mtime
    data["apps"], data["sites"], data["history"] = _enforce_protected_defaults(
        data["apps"], data["sites"], data["history"]
    )

    with open(BLOCKLIST_FILE, "w", encoding="utf-8") as f:
        f.write("[APPS]\n")
        for app in data["apps"]:
            f.write(f"{app}\n")

        f.write("\n[SITES]\n")
        for site in data["sites"]:
            f.write(f"{site}\n")

    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        for item in data["history"]:
            f.write(f"{item}\n")

    if os.path.exists(BLOCKLIST_FILE):
        last_blocklist_mtime = os.path.getmtime(BLOCKLIST_FILE)


def save_blocklist(data):
    """Thread-safe save of blocklist and history."""
    with blocklist_lock:
        _write_files_unlocked(data)


def _parse_blocklist_file():
    """Reads and normalizes apps and sites from blocklist.txt."""
    apps, sites = [], []
    current_section = None
    with open(BLOCKLIST_FILE, "r", encoding="utf-8") as f:
        for line in f:
            raw = line.strip()
            clean_lower = raw.lower()
            if not raw or raw.startswith("#"):
                continue
            if clean_lower == "[apps]":
                current_section = "apps"
            elif clean_lower == "[sites]":
                current_section = "sites"
            elif current_section == "apps":
                if clean_lower not in apps:
                    apps.append(clean_lower)
            elif current_section == "sites":
                normalized = normalize_site_entry(raw)
                if normalized and normalized not in sites:
                    sites.append(normalized)
    return apps, sites


def load_blocklist():
    """Loads blocklist from disk, enforces permanent defaults, and syncs history."""
    global last_blocklist_mtime
    data = {"apps": [], "sites": [], "history": []}

    if os.path.exists(HISTORY_FILE):
        with open(HISTORY_FILE, "r", encoding="utf-8") as f:
            data["history"] = [line.strip() for line in f if line.strip()]

    if os.path.exists(BLOCKLIST_FILE):
        apps, sites = _parse_blocklist_file()
        data["apps"] = apps
        data["sites"] = sites

        for app in apps:
            entry = f"app:{app}"
            if app.lower() not in PROTECTED_APPS and entry not in data["history"]:
                data["history"].append(entry)
        for site in sites:
            entry = f"site:{site}"
            if site.lower() not in PROTECTED_SITES and entry not in data["history"]:
                data["history"].append(entry)

        valid_entries = {f"app:{a}" for a in apps} | {f"site:{s}" for s in sites}
        data["history"] = [h for h in data["history"] if h in valid_entries]
        save_blocklist(data)
    else:
        data["apps"] = list(DEFAULT_APPS)
        data["sites"] = list(DEFAULT_SITES)
        save_blocklist(data)

    return data


def reload_blocklist_if_modified():
    """Reloads blocklist.txt if modified externally, preserving permanent defaults."""
    global blocklist, last_blocklist_mtime
    try:
        if not os.path.exists(BLOCKLIST_FILE):
            return

        current_mtime = os.path.getmtime(BLOCKLIST_FILE)
        if current_mtime == last_blocklist_mtime:
            return

        with blocklist_lock:
            old_apps = set(blocklist["apps"])
            old_sites = set(blocklist["sites"])
            new_apps, new_sites = _parse_blocklist_file()
            history = list(blocklist["history"])

            for app in new_apps:
                entry = f"app:{app}"
                if app not in old_apps and app.lower() not in PROTECTED_APPS and entry not in history:
                    history.append(entry)
                    print(f"[LIVE RELOAD] Added '{app}' to undo history.")

            for site in new_sites:
                entry = f"site:{site}"
                if site not in old_sites and site.lower() not in PROTECTED_SITES and entry not in history:
                    history.append(entry)
                    print(f"[LIVE RELOAD] Added '{site}' to undo history.")

            valid_entries = {f"app:{a}" for a in new_apps} | {f"site:{s}" for s in new_sites}
            history = [h for h in history if h in valid_entries]

            blocklist["apps"] = new_apps
            blocklist["sites"] = new_sites
            blocklist["history"] = history

            _write_files_unlocked(blocklist)
            print("[LIVE RELOAD] Detected changes in blocklist.txt — updated active blocklist.")
    except OSError:
        pass


blocklist = load_blocklist()


def read_blocklist_aloud():
    """Reads all currently blocked apps and websites aloud using dynamic formatting."""
    with blocklist_lock:
        apps = list(blocklist.get("apps", []))
        sites = list(blocklist.get("sites", []))

    speech_parts = []
    if apps:
        friendly_apps = [format_friendly_app_name(app) for app in apps]
        speech_parts.append("Blocked apps: " + ", ".join(friendly_apps) + ".")
    if sites:
        friendly_sites = [format_friendly_site_name(site) for site in sites]
        speech_parts.append("Blocked websites: " + ", ".join(friendly_sites) + ".")

    summary = " ".join(speech_parts)
    print(f"[BLOCKLIST READOUT] {summary}")
    speak_text(summary)


# --- Audio Feedback (Instant Spoken Confirmations) ---

def play_minimized_audio(friendly_name=None):
    global last_minimize_time
    last_minimize_time = time.time()
    if friendly_name:
        speak_text(f"minimized {friendly_name}")
    else:
        speak_text("minimized")


def play_undo_audio(friendly_name=None):
    if friendly_name:
        speak_text(f"removed {friendly_name}")
    else:
        speak_text("removed")


def play_empty_audio():
    speak_text("nothing left to remove")


def play_add_audio(friendly_name=None):
    if friendly_name:
        speak_text(f"added {friendly_name}")
    else:
        speak_text("added")


# --- Window & Browser Tab Isolation Helpers ---

def get_process_name_for_hwnd(hwnd):
    try:
        _, pid = win32process.GetWindowThreadProcessId(hwnd) #get active process ID
        return psutil.Process(pid).name().lower() #extract name from ID
    except Exception:
        return None


def _get_process_exe_path(hwnd):
    """Gets the full executable path (e.g., C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe)."""
    try:
        _, pid = win32process.GetWindowThreadProcessId(hwnd) #get full execution path
        return psutil.Process(pid).exe() #extract only the .exe for re-launching as a minimized tab
    except Exception:
        return None


def get_browser_url_for_hwnd(hwnd):
    """Reads the browser address bar quickly using bounded search depth (preserving case for Doc IDs)."""
    if not hwnd:
        return None
    initializer = auto.UIAutomationInitializerInThread() #initailize automation
    try:
        window = auto.ControlFromHandle(hwnd) 
        if not window:
            return None

        # Bound searchDepth to 12 so UI Automation only checks browser chrome, not the entire webpage DOM
        address_bar = window.EditControl(Name="Address and search bar", searchDepth=12)
        if not address_bar.Exists(0, 0):
            address_bar = window.EditControl(Name="Address and search bar")
        if not address_bar.Exists(0, 0):
            address_bar = window.EditControl(searchDepth=12, foundIndex=1)

        if not address_bar.Exists(0, 0):
            return None

        if address_bar.HasKeyboardFocus:
            try:
                text_pattern = address_bar.GetTextPattern()
                if text_pattern:
                    selections = text_pattern.GetSelection()
                    if selections and len(selections) > 0 and selections[0].GetText(-1):
                        return None
            except Exception:
                pass

        url = address_bar.GetValuePattern().Value
        if not url:
            return None

        url_clean = url.strip()
        if address_bar.HasKeyboardFocus and " " in url_clean and not url_clean.lower().startswith(("http://", "https://")):
            return None

        return url_clean
    except Exception:
        return None
    finally:
        del initializer


def _refresh_foreground_browser_cache():
    """Keeps the foreground browser's URL & title warm in memory so Win+Shift+A speaks in 0ms."""
    try:
        fg = win32gui.GetForegroundWindow() #get front window
        if not fg:
            return
        proc_name = get_process_name_for_hwnd(fg) 
        if proc_name not in BROWSERS:
            return
        title = win32gui.GetWindowText(fg).strip() #get window title
        url = get_browser_url_for_hwnd(fg)
        if url:
            _fg_browser_cache["hwnd"] = fg
            _fg_browser_cache["url"] = url
            _fg_browser_cache["title"] = title
            _fg_browser_cache["ts"] = time.time()

            # Proactively cache title while window is active
            site_id = extract_site_identifier(url)
            if _extract_doc_id(site_id):
                remember_google_doc_title(site_id, hwnd=fg)
    except Exception:
        pass


def minimize_window(hwnd):
    """Minimizes the specified window handle if it is visible and not already minimized."""
    try:
        if win32gui.IsWindowVisible(hwnd) and not win32gui.IsIconic(hwnd):
            win32gui.ShowWindow(hwnd, win32con.SW_MINIMIZE)
            return True
    except Exception:
        pass
    return False


def _confirm_tab_group_delete_modal(hwnd):
    """
    Finds and clicks Chrome/Edge's 'Delete group' button whether it is rendered
    inside the browser HWND or as a separate top-level child dialog window.
    """
    initializer = auto.UIAutomationInitializerInThread() #ui automation
    try:
        window = auto.ControlFromHandle(hwnd)
        if window:
            delete_btn = window.ButtonControl(Name="Delete group")
            if delete_btn.Exists(0.15, 0.03):
                try:
                    delete_btn.GetInvokePattern().Invoke()
                except Exception:
                    delete_btn.Click(simulateMove=False)
                return True

        _, target_pid = win32process.GetWindowThreadProcessId(hwnd) #get process we're trying to close
        root = auto.GetRootControl()
        for child in root.GetChildren(): #if child dialgoue block
            try:
                if child.ProcessId == target_pid:
                    btn = child.ButtonControl(Name="Delete group") #specific handling for chrome tab groups
                    if btn.Exists(0.05, 0.02):
                        try:
                            btn.GetInvokePattern().Invoke()
                        except Exception:
                            btn.Click(simulateMove=False)
                        return True
            except Exception:
                continue

        fg = win32gui.GetForegroundWindow()
        if fg and fg != hwnd:
            _, fg_pid = win32process.GetWindowThreadProcessId(fg)
            if fg_pid == target_pid:
                title = win32gui.GetWindowText(fg).lower()
                if "delete group" in title or "close tab" in title or title == "":
                    pyautogui.press("enter")
                    return True
    except Exception:
        pass
    finally:
        del initializer
    return False


def _close_active_tab_cleanly(hwnd):
    """Closes ONLY the currently active tab in hwnd, including inside Chrome tab groups."""
    try:
        win32gui.SetForegroundWindow(hwnd) #set foreground window to active window
        time.sleep(0.03)

        deadline = time.time() + 0.45
        while time.time() < deadline and (keyboard.is_pressed('shift') or keyboard.is_pressed('windows')):
            time.sleep(0.02)

        pyautogui.hotkey('ctrl', 'w') #close tab
        time.sleep(0.10)

        if _confirm_tab_group_delete_modal(hwnd):
            time.sleep(0.08)

        return True
    except Exception:
        return False


def isolate_and_minimize_browser_tab(hwnd, url=None, site_id=None):
    """
    Moves ONLY the active blocked tab into its own minimized window without
    minimizing or closing the other tabs in the original browser window.
    """
    if not url:
        url = get_browser_url_for_hwnd(hwnd)
    if not url:
        return minimize_window(hwnd)

    if not site_id:
        site_id = extract_site_identifier(url)

    remember_google_doc_title(site_id, hwnd=hwnd)

    cooldown_key = site_id.lower()
    now = time.time()
    if now - recently_isolated_sites.get(cooldown_key, 0.0) < 6.0:
        return False
    recently_isolated_sites[cooldown_key] = now

    full_url = url if url.startswith(("http://", "https://")) else "https://" + url
    proc_name = get_process_name_for_hwnd(hwnd)
    exe_path = _get_process_exe_path(hwnd)
    if not exe_path or not os.path.exists(exe_path):
        return minimize_window(hwnd)

    _close_active_tab_cleanly(hwnd)
    time.sleep(0.1)

    before_hwnds = set()
    win32gui.EnumWindows(
        lambda h, _: before_hwnds.add(h) if win32gui.IsWindowVisible(h) else None,
        None
    ) #check visibility of window

    try:
        subprocess.Popen(
            [exe_path, "--new-window", full_url], #open new window to move tab into
            close_fds=True
        )

        minimized_target = False
        watch_deadline = time.time() + 2.0 #prevent script hang
        while time.time() < watch_deadline:
            time.sleep(0.04)
            current_hwnds = []
            win32gui.EnumWindows(
                lambda h, _: current_hwnds.append(h) if win32gui.IsWindowVisible(h) else None,
                None
            ) #save current visible windows
            for new_hwnd in current_hwnds:
                if new_hwnd not in before_hwnds: #ignore all previously open windows and only look at recently opened ones
                    if get_process_name_for_hwnd(new_hwnd) == proc_name:
                        left, top, right, bottom = win32gui.GetWindowRect(new_hwnd) #get location of the window
                        if (right - left) > 100 and (bottom - top) > 100:
                            isolated_window_handles.add(new_hwnd)
                            if not win32gui.IsIconic(new_hwnd) and minimize_window(new_hwnd): #check if already minimized
                                minimized_target = True
                            recently_isolated_sites[cooldown_key] = time.time() #set cooldown time so the action isn't spamed
            if minimized_target:
                time.sleep(0.15)
                recently_isolated_sites[cooldown_key] = time.time()
                return True
    except Exception:
        pass

    return False


# --- Hotkey Blocker Functions ---

def block_current_window():
    global last_add_hotkey_time
    now = time.time()
    if now - last_add_hotkey_time < 0.8:
        return
    last_add_hotkey_time = now

    hwnd = win32gui.GetForegroundWindow() #get active window
    if not hwnd:
        return

    proc_name = get_process_name_for_hwnd(hwnd)
    if not proc_name:
        return

    if proc_name in ["cmd.exe", "windowsterminal.exe", "powershell.exe", "explorer.exe"]:
        print("Safety block prevented: Cannot block system/terminal windows.") #don't block core system fucntions
        return

    if proc_name in BROWSERS:
        # Use cached URL if valid for this window and current title matches, for 0ms speech latency
        current_title = win32gui.GetWindowText(hwnd).strip()
        if (
            _fg_browser_cache["hwnd"] == hwnd
            and _fg_browser_cache["url"]
            and _fg_browser_cache["title"] == current_title
            and (time.time() - _fg_browser_cache["ts"]) < 2.0
        ):
            url = _fg_browser_cache["url"]
        else:
            url = get_browser_url_for_hwnd(hwnd)

        if not url:
            print("Could not read URL from browser address bar.")
            return

        site_id = extract_site_identifier(url)
        if not site_id:
            return

        with blocklist_lock:
            already_blocked = site_id in blocklist["sites"]

        if not already_blocked:
            friendly_name = format_friendly_site_name(site_id, hwnd=hwnd)
            # Fire spoken confirmation immediately
            play_add_audio(friendly_name)

            with blocklist_lock:
                if site_id not in blocklist["sites"]:
                    blocklist["sites"].append(site_id)
                    if site_id.lower() not in PROTECTED_SITES:
                        blocklist["history"].append(f"site:{site_id}")
                    _write_files_unlocked(blocklist)
            print(f"[HOTKEY] Added to blocklist: '{site_id}' ({friendly_name})")

            if is_window_on_external_monitor(hwnd):
                with block_action_lock:
                    isolate_and_minimize_browser_tab(hwnd, url, site_id)
    else:
        with blocklist_lock:
            already_blocked = proc_name in blocklist["apps"]

        if not already_blocked:
            friendly_name = format_friendly_app_name(proc_name)
            play_add_audio(friendly_name)

            with blocklist_lock:
                if proc_name not in blocklist["apps"]:
                    blocklist["apps"].append(proc_name)
                    if proc_name.lower() not in PROTECTED_APPS:
                        blocklist["history"].append(f"app:{proc_name}")
                    _write_files_unlocked(blocklist)
            print(f"[HOTKEY] Added app to blocklist: '{proc_name}' ({friendly_name})")

            if is_window_on_external_monitor(hwnd):
                minimize_window(hwnd)


def undo_last_block():
    with blocklist_lock:
        removed_log = None
        removed_spoken = None
        while blocklist["history"]:
            last_entry = blocklist["history"].pop()
            if ":" not in last_entry:
                continue
            item_type, item_name = last_entry.split(":", 1)

            if item_type == "site" and item_name.lower() not in PROTECTED_SITES:
                if item_name in blocklist["sites"]:
                    blocklist["sites"].remove(item_name)
                removed_spoken = format_friendly_site_name(item_name)
                removed_log = f"website/doc '{item_name}' ({removed_spoken})"
                break
            elif item_type == "app" and item_name.lower() not in PROTECTED_APPS:
                if item_name in blocklist["apps"]:
                    blocklist["apps"].remove(item_name)
                removed_spoken = format_friendly_app_name(item_name)
                removed_log = f"app '{item_name}' ({removed_spoken})"
                break

        if not removed_log:
            play_empty_audio()
            print("[UNDO] No removable items left in undo history (core defaults are protected).")
            return

        # Speak immediately before writing files to disk
        play_undo_audio(removed_spoken)
        _write_files_unlocked(blocklist)
        print(f"[UNDO] Removed {removed_log} from blocklist.")


def exit_program():
    """Cleanly stops the background loop and says 'Closing blocker' before exiting."""
    if stop_event.is_set():
        return
    print("\n[EXIT] Windows + Shift + X pressed. Closing blocker...")
    stop_event.set()
    speak_text("Closing blocker", wait_done=True)


# --- Unified Low-Level Hotkey Handler (No Typed Letters, Windows Key Intact) ---

HOTKEY_ACTIONS = {
    "a": lambda: threading.Thread(target=block_current_window, daemon=True).start(),
    "u": lambda: threading.Thread(target=undo_last_block, daemon=True).start(),
    "q": lambda: threading.Thread(target=describe_open_screens, daemon=True).start(),
    "b": lambda: threading.Thread(target=read_blocklist_aloud, daemon=True).start(),
    "i": lambda: threading.Thread(target=read_shortcuts_aloud, daemon=True).start(),
    "x": exit_program,
}


def _handle_hotkey_event(event):
    """
    Dispatches Win + Shift + <letter> directly and swallows ONLY the letter key
    so it never gets typed into active text fields, while allowing Windows and
    Shift keys to pass through normally.
    """
    if not event.name:
        return True

    key = event.name.lower()
    if key in HOTKEY_ACTIONS:
        win_down = (
            keyboard.is_pressed("windows")
            or keyboard.is_pressed("left windows")
            or keyboard.is_pressed("right windows")
        )
        shift_down = (
            keyboard.is_pressed("shift")
            or keyboard.is_pressed("left shift")
            or keyboard.is_pressed("right shift")
        )
        if win_down and shift_down:
            if event.event_type == keyboard.KEY_DOWN:
                HOTKEY_ACTIONS[key]()
            return False

    return True


# --- Background Monitor ---

def check_and_block():
    global last_minimize_time
    if not block_action_lock.acquire(blocking=False):
        return

    try:
        reload_blocklist_if_modified()
        _refresh_foreground_browser_cache()

        with blocklist_lock:
            blocked_apps = set(blocklist["apps"])
            blocked_sites = set(blocklist["sites"])
            blocked_sites_lower = {s.lower() for s in blocked_sites}

        spoken_this_cycle = set()
        fg_hwnd = win32gui.GetForegroundWindow()

        def announce_minimized_immediately(friendly_name):
            global last_minimize_time
            if friendly_name not in spoken_this_cycle:
                spoken_this_cycle.add(friendly_name)
                last_minimize_time = time.time()
                play_minimized_audio(friendly_name)

        def enum_external_windows(hwnd, _):
            if not win32gui.IsWindowVisible(hwnd) or win32gui.IsIconic(hwnd):
                return True

            left, top, right, bottom = win32gui.GetWindowRect(hwnd)
            if (right - left) <= 50 or (bottom - top) <= 50 or left <= -10000:
                return True

            ex_style = win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE)
            if ex_style & win32con.WS_EX_TOOLWINDOW:
                return True

            if hwnd in isolated_window_handles:
                if hwnd != fg_hwnd:
                    return True
                isolated_window_handles.discard(hwnd)

            if not is_window_on_external_monitor(hwnd):
                return True

            proc_name = get_process_name_for_hwnd(hwnd)
            if not proc_name:
                return True

            # Case 1: Blocked Desktop App on External Monitor
            if proc_name in blocked_apps:
                friendly_name = format_friendly_app_name(proc_name)
                if minimize_window(hwnd):
                    print(f"[EXTERNAL MONITOR] Minimized blocked app: {friendly_name} ({proc_name})")
                    announce_minimized_immediately(friendly_name)
                return True

            # Case 2: Browser with Blocked Site / All Sheets / Specific Google Doc on External Monitor
            if proc_name in BROWSERS:
                url = get_browser_url_for_hwnd(hwnd)
                if url:
                    clean_full_url = url.removeprefix("https://").removeprefix("http://").removeprefix("www.").rstrip("/")
                    current_site_id = extract_site_identifier(url)

                    if time.time() - recently_isolated_sites.get(current_site_id.lower(), 0.0) < 6.0:
                        return True

                    is_blocked = (
                        current_site_id in blocked_sites
                        or current_site_id.lower() in blocked_sites_lower
                        or clean_full_url.lower() in blocked_sites_lower
                    )

                    if is_blocked:
                        friendly_name = format_friendly_site_name(current_site_id, hwnd=hwnd)
                        # Speak immediately before running the tab isolation loop, prevent feedback lag
                        announce_minimized_immediately(friendly_name)
                        if isolate_and_minimize_browser_tab(hwnd, url, current_site_id):
                            print(f"[EXTERNAL MONITOR] Isolated & minimized tab: {friendly_name} ({current_site_id})")

            return True

        try:
            win32gui.EnumWindows(enum_external_windows, None)
        except Exception:
            pass
    finally:
        block_action_lock.release()


if __name__ == "__main__":
    auto.UIAutomationInitializerInThread()

    keyboard.hook(_handle_hotkey_event, suppress=True)
    speak_text("Running Blocker", wait_done=True)
    print("Blocker is running!")
    print(f"Blocklist saved at: {BLOCKLIST_FILE}")
    print("  [Windows + Shift + A] -> Add active app, website, or specific Google Doc to blocklist")
    print("  [Windows + Shift + U] -> Undo last removable add (protected defaults cannot be removed)")
    print("  [Windows + Shift + Q] -> Query laptop and monitor screens for active applications")
    print("  [Windows + Shift + B] -> Read all items currently on the blocklist")
    print("  [Windows + Shift + I] -> Read all available shortcuts and what they do")
    print("  [Windows + Shift + X] -> Exit script cleanly")

    try:
        while not stop_event.is_set():
            check_and_block()
            stop_event.wait(0.35)
    except KeyboardInterrupt:
        print("\n[EXIT] Ctrl + C pressed. Closing blocker...")
    finally:
        keyboard.unhook_all()
        _speech_queue.put(None)
        _speech_thread.join(timeout=2.0)
        print("Blocker stopped.")