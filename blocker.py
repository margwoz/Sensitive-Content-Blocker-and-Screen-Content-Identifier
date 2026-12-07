#required packages
import time
import os
import ctypes
import threading
import winsound
import psutil
import pyautogui
import keyboard
import win32gui
import win32process
import win32api
import win32con
import pythoncom
import uiautomation as auto
from urllib.parse import urlparse
import pyttsx3
import numpy as np #builds the chime tones
import sounddevice as sd #plays the chimes on a chosen audio device

pyautogui.FAILSAFE = False

# Blocking directories & constants
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
BLOCKLIST_FILE = os.path.join(SCRIPT_DIR, "blocklist.txt")
HISTORY_FILE = os.path.join(SCRIPT_DIR, "history.txt")
BROWSERS = ["chrome.exe", "msedge.exe", "firefox.exe"] #need to update to have exact .exe for firefox
AUDIO_DEVICE_NAME = "airpods" #this script's voice + chimes play on the output device whose name contains this (case-insensitive), all other audio stays on the Windows default device; falls back to the default device if not connected

DEFAULT_APPS = ["whatsapp.root.exe", "discord.exe"] #start with just discord and WhatsApp blocked, can adjust as needed
DEFAULT_SITES = [
    "mail.google.com",
    "docs.google.com/spreadsheets",
    "chat.google.com",
    "slack.com",
    "whatsapp.com",
    "discord.com" 
] #start with Gmail, Google Sheets, Google Chat, Slack, WhatsApp, and Discord webpages blocked

last_blocklist_mtime = 0 #track time between block actions to prevent concurrent/accidental blocks
stop_event = threading.Event() #var for stop thread
blocklist_lock = threading.Lock() #var for lock thread to prevent overwriting/incorrect read from the blocklist
audio_lock = threading.Lock() #var for lock thread to prevent concurrent/blended audio
exit_thread = None #default exit thread to none, assign only when actively exiting the program
block_action_lock = threading.Lock() #var for block actions to prevent accidental/concurrent blocks
last_tab_close_time = 0.0 #track time betwen close tab actions so only one tab closes at a time
last_add_hotkey_time = 0.0 #track time between hotkey shortcuts to prevent interrupts, MIGHT NEED TO BE UPDATED BASED ON RESULTS OF MORE TESTING

# Special overrides for multi-path services and irregular capitalization
APP_FRIENDLY_NAMES = {
    "chrome.exe": "Google Chrome",
    "msedge.exe": "Microsoft Edge",
    "firefox.exe": "Firefox", #firefox.exe needs to be updated to interface properly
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

#not inclusive, but some revealed to us through testing. More for clarity's sake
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


# --- Dynamic String Formatting Functions ---

def format_friendly_app_name(exe_name):
    """Converts any executable name (e.g., 'whatsapp.root.exe') into a clean spoken name."""
    clean = exe_name.lower().strip() #convert to lowercase and remove any leading/trailing whitespace
    if clean in APP_FRIENDLY_NAMES: #if one of our mappings 
        return APP_FRIENDLY_NAMES[clean] #use mapping dict

    base = clean.removesuffix(".root.exe").removesuffix(".exe") #remove root.exe or .exe to get just the application name, MAY NEED TO BE UPDATED BASED ON .EXE STRUCTURES THAT DON'T MATCH
    return base.replace(".", " ").replace("-", " ").replace("_", " ").title() #replace periods, dashes, and underscores with spaces, convert to title case


def format_friendly_site_name(site_entry):
    """Dynamically converts any domain or URL into a clean display name."""
    clean = site_entry.lower().strip() #convert to lowercase and remove any leading/trailing whitespace
    clean = clean.removeprefix("https://").removeprefix("http://").removeprefix("www.") #remove web prefixes, MIGHT NEED TO UPDATE AS WE ENCOUNTER MORE CASES
    clean = clean.rstrip("/") #remove anything to the right of the first '/' (extract only domain name)

    if clean in SITE_FRIENDLY_OVERRIDES: #if already in our mapping
        return SITE_FRIENDLY_OVERRIDES[clean]

    host = clean.split("/")[0] #gets domain name
    if host in SITE_FRIENDLY_OVERRIDES: #if already in our mapping
        return SITE_FRIENDLY_OVERRIDES[host]

    # Specific UMich subdomains (e.g., atlas.ai.umich.edu -> "Atlas Ai (UMich)")
    if host.endswith(".umich.edu"):
        sub = host.removesuffix(".umich.edu")
        app_label = sub.replace(".", " ").replace("-", " ").replace("_", " ").title()
        return f"{app_label}"

    # Dynamically extract the core brand/domain name
    parts = host.split(".")
    if len(parts) >= 3 and parts[-2] in ("co", "com", "org", "net", "edu", "gov"):
        core = parts[-3]
    elif len(parts) >= 2:
        core = parts[-2]
    else:
        core = host

    return core.replace("-", " ").replace("_", " ").title() #replace periods, dashes, and underscores with spaces, convert to title case


# --- Audio Output Device Routing ---

def _route_to_audio_device(voice):
    """Points a Windows SAPI voice at the AUDIO_DEVICE_NAME output device. Returns True if found, False if it stays on the default device."""
    try:
        outputs = voice.GetAudioOutputs() #list every audio output windows knows about
        for i in range(outputs.Count):
            token = outputs.Item(i)
            name = token.GetDescription().lower() #e.g. "headphones (airpods pro stereo)"
            #bluetooth headphones also show a low-quality "headset ... hands-free" entry for calls, skip it so audio quality doesn't drop
            if AUDIO_DEVICE_NAME in name and "hands-free" not in name and "headset" not in name:
                voice.AudioOutput = token
                return True
    except Exception:
        pass #any problem means we simply keep the default device
    return False


# --- Speech & Window Helpers ---

def _speak_sync(text):
    """Speaks text aloud synchronously with proper Windows COM initialization."""
    pythoncom.CoInitialize() #intialize the windows component object model library on the current thread
    try:
        engine = pyttsx3.init() #intialize the text-to-speech engine
        try:
            _route_to_audio_device(engine.proxy._driver._tts) #send the voice to the airpods (pyttsx3's underlying windows voice object)
        except AttributeError:
            pass #if pyttsx3 ever changes internally, just speak on the default device
        engine.setProperty('rate', 310) #rate set to 310 words per minute, can adjust as needed
        engine.say(text) #provide text to be spoken
        engine.runAndWait() #queue audio playback
    finally:
        pythoncom.CoUninitialize() #halt library for this thread to prevent conflicting access


def speak_text(text):
    """Speaks text aloud in a background thread."""
    threading.Thread(target=_speak_sync, args=(text,), daemon=True).start() #call the speak sync process


def read_shortcuts_aloud():
    """Reads all available keyboard shortcuts and their descriptions aloud."""
    summary = (
        "Available shortcuts: "
        "Windows Shift A, block and close the active app or website. "
        "Windows Shift U, undo the last item added to the blocklist. "
        "Windows Shift Q, read out the active windows on your laptop and external monitor. "
        "Windows Shift B, read out all currently blocked apps and websites. "
        "Windows Shift I, read out this list of shortcuts. "
        "Windows Shift X, exit the blocker."
    ) #hardcoded text for shortcuts, will need to be updated as shortcuts are added/changed
    print(f"[SHORTCUTS READOUT] {summary}") #terminal print for easy debugging
    speak_text(summary) #call speak text func


def format_window_summary(hwnd, raw_title):
    """Formats a window as 'App Name - Brief Summary'."""
    try:
        _, pid = win32process.GetWindowThreadProcessId(hwnd) #retrive the process Id of the application that owns a specific window
        proc_name = psutil.Process(pid).name().lower() #look up a running system process by its process id and convert name to lower case
    except Exception:
        proc_name = ""

    app_name = format_friendly_app_name(proc_name) if proc_name else "Unknown App" #get app name
    parts = [p.strip() for p in raw_title.split(" - ") if p.strip()] #split on '-' and strips leading and trailing whitespace

    # Case 1: Web Browsers -> "Google Chrome - Site Name"
    if proc_name in BROWSERS: #Chrome, MS Edge, Firefox
        if len(parts) > 1 and parts[-1].lower() in (
            "google chrome", "microsoft edge", "mozilla firefox"
        ):
            parts.pop() #remove redunancy (i.e, "Google Chrome - google chrome:site" -> Google Chrome - Site)

        if len(parts) >= 2:
            site_name = parts[-1] #get site name
        elif parts:
            site_name = parts[0]
        else:
            return app_name #if no site open

        if "." in site_name and " " not in site_name:
            site_name = format_friendly_site_name(site_name)

        if len(site_name) > 30:
            site_name = site_name[:30].rsplit(" ", 1)[0] + "..." #only provide the first 30 characters to keep output brief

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

        if not win32gui.IsWindowVisible(hwnd) or win32gui.IsIconic(hwnd): #returns true if a windpw is hidden or minimized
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

        monitor = win32api.MonitorFromWindow(hwnd, win32con.MONITOR_DEFAULTTONEAREST) #identify which monitor is displaying a window
        monitor_info = win32api.GetMonitorInfo(monitor) #get details about the monitor
        is_primary = bool(monitor_info.get("Flags", 0) & win32con.MONITORINFOF_PRIMARY)

        if is_primary and laptop_top is None:
            laptop_top = summary_label
        elif not is_primary and external_top is None:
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

    if external_top: #currently only configured to have one external monitor, can be adjusted as needed
        speech_parts.append(f"External monitor: {external_top}.")
    else:
        speech_parts.append("External monitor has no active window.") 

    summary = " ".join(speech_parts)
    print(f"[SCREEN READOUT] {summary}") #print to terminal for debugging
    speak_text(summary) #send text to be read


# --- Domain Extraction & Live Blocklist File Management ---

def extract_base_domain(url):
    """
    Extracts normalized domain/app path from a URL:
    - https://www.youtube.com/watch?v=123 -> 'youtube.com'
    - https://web.whatsapp.com/ -> 'web.whatsapp.com'
    - https://www.whatsapp.com/ -> 'whatsapp.com'
    - https://mail.google.com/mail/u/0 -> 'mail.google.com'
    - https://docs.google.com/spreadsheets/d/123 -> 'docs.google.com/spreadsheets'
    - https://atlas.ai.umich.edu/courses -> 'atlas.ai.umich.edu'
    """
    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    parsed = urlparse(url) #break into named attributes with tuple style access
    host = parsed.netloc.split(":")[0].lower().removeprefix("www.")
    path_parts = [p for p in parsed.path.lower().split("/") if p]

    # Google ecosystem apps
    if host == "google.com" or host.endswith(".google.com"):
        if host == "docs.google.com" and path_parts:
            for app_type in ("document", "spreadsheets", "presentation", "forms"):
                if app_type in path_parts[:3]:
                    return f"docs.google.com/{app_type}"
        return host

    # Keep full subdomain for UMich web apps
    if host.endswith(".umich.edu"):
        return host


    # Standard domains
    parts = host.split(".")
    if len(parts) >= 3 and parts[-2] in ("co", "com", "org", "net", "edu", "gov"):
        return ".".join(parts[-3:])
    if len(parts) >= 2:
        return ".".join(parts[-2:])
    return host


def normalize_site_entry(raw_site):
    """Preserves path if manually entered with one; otherwise extracts base domain."""
    clean = raw_site.strip().lower()
    if not clean:
        return ""
    stripped = clean.removeprefix("https://").removeprefix("http://").removeprefix("www.").rstrip("/")
    if "/" in stripped:
        return stripped
    return extract_base_domain(clean)


def _write_files_unlocked(data):
    """Writes blocklist.txt and history.txt while blocklist_lock is already held."""
    global last_blocklist_mtime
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
            clean = line.strip().lower()
            if not clean or clean.startswith("#"):
                continue
            if clean == "[apps]":
                current_section = "apps"
            elif clean == "[sites]":
                current_section = "sites"
            elif current_section == "apps":
                if clean not in apps:
                    apps.append(clean)
            elif current_section == "sites":
                normalized = normalize_site_entry(clean)
                if normalized and normalized not in sites:
                    sites.append(normalized)
    return apps, sites


def load_blocklist():
    """Loads blocklist from disk, creating defaults if missing, and syncs history."""
    global last_blocklist_mtime
    data = {"apps": [], "sites": [], "history": []}

    if os.path.exists(HISTORY_FILE):
        with open(HISTORY_FILE, "r", encoding="utf-8") as f:
            data["history"] = [line.strip().lower() for line in f if line.strip()]

    if os.path.exists(BLOCKLIST_FILE):
        apps, sites = _parse_blocklist_file()
        data["apps"] = apps
        data["sites"] = sites
        last_blocklist_mtime = os.path.getmtime(BLOCKLIST_FILE)

        history_updated = False
        for app in apps:
            entry = f"app:{app}"
            if app not in DEFAULT_APPS and entry not in data["history"]:
                data["history"].append(entry)
                history_updated = True
        for site in sites:
            entry = f"site:{site}"
            if site not in DEFAULT_SITES and entry not in data["history"]:
                data["history"].append(entry)
                history_updated = True

        valid_entries = {f"app:{a}" for a in apps} | {f"site:{s}" for s in sites}
        pruned_history = [h for h in data["history"] if h in valid_entries]
        if pruned_history != data["history"]:
            data["history"] = pruned_history
            history_updated = True

        if history_updated:
            with open(HISTORY_FILE, "w", encoding="utf-8") as f:
                for item in data["history"]:
                    f.write(f"{item}\n")
    else:
        data["apps"] = list(DEFAULT_APPS)
        data["sites"] = list(DEFAULT_SITES)
        save_blocklist(data)

    return data


def reload_blocklist_if_modified():
    """Checks if blocklist.txt was edited externally, reloads it, and records new non-default additions in undo history."""
    global blocklist, last_blocklist_mtime
    try:
        if not os.path.exists(BLOCKLIST_FILE):
            return

        current_mtime = os.path.getmtime(BLOCKLIST_FILE)
        if current_mtime == last_blocklist_mtime:
            return

        time.sleep(0.05)
        with blocklist_lock:
            old_apps = set(blocklist["apps"])
            old_sites = set(blocklist["sites"])
            new_apps, new_sites = _parse_blocklist_file() #extract new files
            history = list(blocklist["history"])

            for app in new_apps:
                entry = f"app:{app}"
                if app not in old_apps and app not in DEFAULT_APPS and entry not in history:
                    history.append(entry)
                    print(f"[LIVE RELOAD] Added '{app}' to undo history.") #allows us to remove text added shortcuts

            for site in new_sites:
                entry = f"site:{site}"
                if site not in old_sites and site not in DEFAULT_SITES and entry not in history:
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


blocklist = load_blocklist() #intailize blocklist


def read_blocklist_aloud():
    """Reads all currently blocked apps and websites aloud using dynamic formatting."""
    reload_blocklist_if_modified() #check for changes
    with blocklist_lock:
        apps = list(blocklist.get("apps", []))
        sites = list(blocklist.get("sites", []))

    if not apps and not sites: #if nothing on blocklist, unlikely but could happen if manually edited to be empty
        summary = "Your blocklist is currently empty."
        print(f"[BLOCKLIST READOUT] {summary}")
        speak_text(summary)
        return

    speech_parts = []

    if apps:
        friendly_apps = [format_friendly_app_name(app) for app in apps]
        speech_parts.append("Blocked apps: " + ", ".join(friendly_apps) + ".")
    else:
        speech_parts.append("No blocked apps.")

    if sites:
        friendly_sites = [format_friendly_site_name(site) for site in sites]
        speech_parts.append("Blocked websites: " + ", ".join(friendly_sites) + ".")
    else:
        speech_parts.append("No blocked websites.")

    summary = " ".join(speech_parts)
    print(f"[BLOCKLIST READOUT] {summary}")
    speak_text(summary)


# --- Audio Chimes ---

def _find_chime_device():
    """Returns the sounddevice index of the AUDIO_DEVICE_NAME output device, or None if it isn't connected."""
    try:
        sd._terminate() #refresh the device list so airpods connected after startup are found
        sd._initialize()
        for index, device in enumerate(sd.query_devices()):
            name = device['name'].lower()
            #skip the low-quality bluetooth "headset ... hands-free" entry
            if device['max_output_channels'] > 0 and AUDIO_DEVICE_NAME in name and "hands-free" not in name and "headset" not in name:
                return index
    except Exception:
        pass
    return None


def _play_tone(freq, duration, device):
    """Plays one (freq, duration_ms) tone on the given device, or with winsound.Beep on the default device if that fails."""
    if device is not None:
        try:
            rate = 44100
            t = np.arange(int(rate * duration / 1000)) / rate
            tone = (0.5 * np.sin(2 * np.pi * freq * t)).astype(np.float32) #same pitch + length as winsound.Beep
            sd.play(tone, rate, device=device, blocking=True)
            return
        except Exception:
            pass
    winsound.Beep(freq, duration) #original behavior on the default device


def _play_beep_serialized(tones, gap=0.04):
    """Plays one or more (freq, duration_ms) tones sequentially without overlapping."""
    with audio_lock:
        device = _find_chime_device()
        for i, (freq, duration) in enumerate(tones):
            _play_tone(freq, duration, device)
            if gap > 0 and i < len(tones) - 1:
                time.sleep(gap)


def play_block_chime():
    threading.Thread(target=_play_beep_serialized, args=([(440, 280)],), daemon=True).start()


def play_undo_chime():
    threading.Thread(target=_play_beep_serialized, args=([(878, 300)],), daemon=True).start()


def play_empty_chime():
    threading.Thread(target=_play_beep_serialized, args=([(250, 220)],), daemon=True).start()


def play_add_chime():
    threading.Thread(target=_play_beep_serialized, args=([(2314, 250)],), daemon=True).start()


# --- Window and Process Helpers ---

def get_active_process_name():
    try:
        hwnd = win32gui.GetForegroundWindow() #retrieve the window handle of the currently active window
        _, pid = win32process.GetWindowThreadProcessId(hwnd) #get thread process id for currently active window
        process = psutil.Process(pid) #create a process object for the actve process
        return process.name().lower()
    except Exception:
        return None


def _get_top_browser_control():
    """Gets the top-level browser window control via HWND (never a webpage input box)."""
    hwnd = win32gui.GetForegroundWindow() #retrieve the window handle of the currently active window
    if not hwnd:
        return None
    return auto.ControlFromHandle(hwnd) #returns a UI automiation control object associated with the handle


def get_browser_url():
    """Reads the browser address bar reliably even when focus is inside a webpage login/search box."""
    initializer = auto.UIAutomationInitializerInThread() #start UI automation for active thread
    try:
        window = _get_top_browser_control() #get active browser
        if not window:
            return None

        # Target the actual browser address bar (Chrome/Edge use 'Address and search bar')
        address_bar = window.EditControl(Name="Address and search bar")
        if not address_bar.Exists(0, 0):
            # Fallback for Firefox or non-English locales
            address_bar = window.EditControl(foundIndex=1) #might need to be updated to get firefox working properly

        if not address_bar.Exists(0, 0):
            return None

        # Ignore inline omnibox autocomplete ONLY if the address bar itself currently has focus
        if address_bar.HasKeyboardFocus:
            try:
                text_pattern = address_bar.GetTextPattern()
                if text_pattern:
                    selections = text_pattern.GetSelection()
                    if selections and len(selections) > 0 and selections[0].GetText(-1):
                        return None
            except Exception:
                pass

        url = address_bar.GetValuePattern().Value #get address
        if not url:
            return None

        url_clean = url.strip().lower()
        # Ignore bare search queries with spaces while typing in the omnibox
        if address_bar.HasKeyboardFocus and " " in url_clean and not url_clean.startswith(("http://", "https://")):
            return None

        return url_clean
    except Exception:
        return None
    finally:
        del initializer #stop automation


def close_active_browser_tab():
    """Closes strictly ONE active browser tab, enforcing a cooldown so adjacent tabs are never closed."""
    global last_tab_close_time
    now = time.time()
    if now - last_tab_close_time < 1.0:
        return
    last_tab_close_time = now

    initializer = auto.UIAutomationInitializerInThread()
    try:
        window = _get_top_browser_control()
        if not window:
            return

        tab_item = window.TabItemControl(IsSelected=True) #get active tab
        if not tab_item.Exists(0, 0):
            tab_control = window.TabControl(searchDepth=10)
            if tab_control.Exists(0, 0):
                for item in tab_control.GetChildren():
                    if item.ControlTypeName == "TabItemControl":
                        try:
                            if item.GetSelectionItemPattern().IsSelected:
                                tab_item = item
                                break
                        except Exception:
                            pass

        if tab_item and tab_item.Exists(0, 0):
            close_btn = tab_item.ButtonControl(Name="Close")
            if not close_btn.Exists(0, 0):
                close_btn = tab_item.ButtonControl(SubName="Close")
            if close_btn.Exists(0, 0):
                close_btn.Invoke() #invoke the selected shortcut
                return
    except Exception:
        pass
    finally:
        del initializer

    deadline = time.time() + 1.0
    while time.time() < deadline and (keyboard.is_pressed('shift') or keyboard.is_pressed('windows')): #prevent accidental window closing
        time.sleep(0.03)
    pyautogui.hotkey('ctrl', 'w') #close tab

def kill_app_by_name(target_name):
    for proc in psutil.process_iter(['name']): #for process on our list
        try:
            if proc.info['name'].lower() == target_name:
                proc.kill() #kill app
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass


# --- Hotkey Blocker Functions ---

def block_current_window():
    global last_add_hotkey_time
    now = time.time()
    # Debounce key-repeat if Windows + Shift + A is held down
    if now - last_add_hotkey_time < 0.8:
        return
    last_add_hotkey_time = now

    with block_action_lock:
        reload_blocklist_if_modified()
        proc_name = get_active_process_name()
        if not proc_name:
            return

        if proc_name in ["cmd.exe", "windowsterminal.exe", "powershell.exe", "explorer.exe"]:
            print("Safety block prevented: Cannot block system/terminal windows.")
            return

        if proc_name in BROWSERS:
            url = get_browser_url()
            if url:
                domain = extract_base_domain(url)
                if domain and domain not in blocklist["sites"]:
                    # Close the single tab FIRST so check_and_block() cannot double-close it
                    close_active_browser_tab()
                    blocklist["sites"].append(domain)
                    blocklist["history"].append(f"site:{domain}")
                    save_blocklist(blocklist)
                    print(f"[HOTKEY] Added domain to blocklist: '{domain}' ({format_friendly_site_name(domain)})")
                    play_add_chime()
            else:
                print("Could not read URL from browser address bar.")
        else:
            if proc_name not in blocklist["apps"]:
                blocklist["apps"].append(proc_name)
                blocklist["history"].append(f"app:{proc_name}")
                save_blocklist(blocklist)
                print(f"[HOTKEY] Added app to blocklist: '{proc_name}' ({format_friendly_app_name(proc_name)})")
                play_add_chime()
                kill_app_by_name(proc_name)

def undo_last_block():
    reload_blocklist_if_modified()
    if not blocklist["history"]:
        print("[UNDO] No recently added items to remove.")
        play_empty_chime()
        return

    last_entry = blocklist["history"].pop()
    item_type, item_name = last_entry.split(":", 1)

    if item_type == "site" and item_name in blocklist["sites"]:
        blocklist["sites"].remove(item_name)
        print(f"[UNDO] Removed website from blocklist: '{item_name}' ({format_friendly_site_name(item_name)})")
    elif item_type == "app" and item_name in blocklist["apps"]:
        blocklist["apps"].remove(item_name)
        print(f"[UNDO] Removed app from blocklist: '{item_name}' ({format_friendly_app_name(item_name)})")

    save_blocklist(blocklist)
    play_undo_chime()


def exit_program():
    """Cleanly stops the background loop and says 'Closing blocker' before exiting."""
    global exit_thread
    if stop_event.is_set():
        return
    print("\n[EXIT] Windows + Shift + X pressed. Closing blocker...")
    stop_event.set()
    exit_thread = threading.Thread(target=_speak_sync, args=("Closing blocker",), daemon=False)
    exit_thread.start()


# --- Background Monitor ---

def check_and_block():
    if not block_action_lock.acquire(blocking=False):
        return  # Skip tick if a hotkey block/undo is actively running

    try:
        reload_blocklist_if_modified()

        with blocklist_lock:
            blocked_apps = set(blocklist["apps"])
            blocked_sites = set(blocklist["sites"])

        #Check running desktop applications
        killed_apps = set()
        for proc in psutil.process_iter(['name']):
            try:
                proc_name = proc.info['name'].lower()
                if proc_name in blocked_apps:
                    proc.kill()
                    killed_apps.add(proc_name)
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                pass

        for app_name in killed_apps:
            print(f"Blocked app: {format_friendly_app_name(app_name)} ({app_name})")
            play_block_chime()

        #Check active browser URL
        proc_name = get_active_process_name()
        if proc_name in BROWSERS:
            url = get_browser_url()
            if url:
                clean_full_url = url.removeprefix("https://").removeprefix("http://").removeprefix("www.").rstrip("/")
                current_site = extract_base_domain(url)
                if current_site in blocked_sites or clean_full_url in blocked_sites:
                    print(f"Blocked site detected: {format_friendly_site_name(current_site)} ({current_site})")
                    play_block_chime()
                    close_active_browser_tab()
                    time.sleep(0.4)
    finally:
        block_action_lock.release()


if __name__ == "__main__":
    auto.UIAutomationInitializerInThread()

    keyboard.add_hotkey(
        'shift+windows+a',
        lambda: threading.Thread(target=block_current_window, daemon=True).start(),
        suppress=True
    )
    keyboard.add_hotkey(
        'shift+windows+u',
        lambda: threading.Thread(target=undo_last_block, daemon=True).start(),
        suppress=True
    )
    keyboard.add_hotkey('shift+windows+q', describe_open_screens, suppress=True)
    keyboard.add_hotkey('shift+windows+b', read_blocklist_aloud, suppress=True)
    keyboard.add_hotkey('shift+windows+i', read_shortcuts_aloud, suppress=True)
    keyboard.add_hotkey('shift+windows+x', exit_program, suppress=True)

    print("Blocker is running!")
    print(f"Blocklist saved at: {BLOCKLIST_FILE}")
    print("  [Windows + Shift + A] -> Block & close active app or website")
    print("  [Windows + Shift + U] -> Undo last add (hotkey or manual edit)")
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
        keyboard.unhook_all_hotkeys()
        if exit_thread and exit_thread.is_alive():
            exit_thread.join(timeout=3.0)
        print("Blocker stopped.")