# Sensitive Content Blocker and Screen Content Identifier
A lightweight, hotkey-driven Windows desktop and browser blocker written in Python. It runs quietly in the background, automatically closing blocked desktop applications and browser tabs while offering audio chimes, text-to-speech readouts, live `.txt` blocklist reloading, and one-key undo support.

---

## Features & Functionality

* **Real-Time App & Website Blocking:**
  * Terminates blocked desktop executables (`.exe`) automatically when launched.
  * Detects active URLs in major Chromium/Gecko browsers (`Google Chrome`, `Microsoft Edge`, `Firefox`, `Brave`, `Opera`) via Windows UI Automation and closes strictly the offending tab—leaving the rest of your browser window untouched.
  * Ignores search queries and inline address bar autocomplete suggestions so typing in the search bar never triggers false blocks.
* **Granular URL & Subdomain Handling:**
  * Distinguishes individual Google Workspace apps (`docs.google.com/spreadsheets`, `mail.google.com`, `chat.google.com`, etc.).
  * Preserves specific subdomains for multi-service domains such as `*.umich.edu` (e.g., `atlas.ai.umich.edu` vs. `canvas.umich.edu`) and `web.whatsapp.com`.
  * Supports full URL path blocking when pasted directly into `blocklist.txt` (e.g., blocking a specific article path without blocking the entire domain).
* **Live Blocklist Editing (`blocklist.txt`):**
  * Automatically watches `blocklist.txt` for file modifications and reloads changes immediately without restarting the script.
  * Dynamically formats domain and executable names into clean spoken names (e.g., `youtube.com` → `YouTube`, `whatsapp.root.exe` → `WhatsApp`).
* **Full Undo History (`history.txt`):**
  * Tracks items added via hotkey **or** manually added to `blocklist.txt` (excluding initial defaults), allowing instant one-key removal.
  * Prevents the removal of baseline "always block" applications and websites (i.e., Slack, Google Chat, etc.)
* **Session Carry Over (`blocklist.txt`, `history.txt`):**
  * After closing a session, any changes made to `blocklist.txt` and `history.txt` are preserved, meaning changes carry over between sessions.
* **Audio Chimes & Text-to-Speech (TTS) Feedback:**
  * Distinct audio chimes for blocking, adding, undoing, and empty-history events.
  * Offline Windows SAPI5 voice readouts (`pyttsx3`) for active windows across primary and external monitors, current blocklist contents, available shortcuts, and shutdown confirmation.
* **Keystroke Suppression:**
  * Global hotkeys suppress key pass-through so shortcut letters are never typed into active text fields or search bars.

---

## Keyboard Shortcuts

| Shortcut | Action |
| :--- | :--- |
| **`Windows + Shift + A`** | Add the active desktop app or browser website to the blocklist and close it immediately |
| **`Windows + Shift + U`** | Undo the most recently added app or website (works for both hotkey and manual `.txt` additions) |
| **`Windows + Shift + Q`** | Speak aloud the frontmost active window on your primary laptop screen and external monitor |
| **`Windows + Shift + B`** | Speak aloud all apps and websites currently on the blocklist |
| **`Windows + Shift + I`** | Speak aloud all available keyboard shortcuts and what they do |
| **`Windows + Shift + X`** | Cleanly unhook all hotkeys, speak `"Closing blocker"`, and exit the program |

> **Safety Safeguard:** System-critical processes (`cmd.exe`, `windowsterminal.exe`, `powershell.exe`, `explorer.exe`) cannot be added to the blocklist via `Windows + Shift + A`.

---

## Prerequisites

* **Operating System:** Windows 10 or Windows 11 (required for `win32gui`, `uiautomation`, `winsound`, and SAPI5 TTS).
* **Python:** Python 3.10 or newer (recommended for native `.removeprefix()` / `.removesuffix()` support).

---

## Local Setup & Installation (Windows PowerShell)

### 1. Open Windows PowerShell
1. Press **`Windows + X`** and select **Terminal** or **Windows PowerShell** *(run as Administrator if you want global hotkeys to work even when elevated/admin windows are in focus)*.
2. Navigate to your project folder:
   ```powershell
   cd C:\path\to\your\project
   ```

### 2. Create and Activate a Virtual Environment
Creating a virtual environment keeps your dependencies isolated:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

> **Note:** If PowerShell blocks script execution with an `ExecutionPolicy` error, allow local scripts for the current session and re-run the activation command:
> ```powershell
> Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope Process
> .\.venv\Scripts\Activate.ps1
> ```

### 3. Install Required Packages
Install all third-party libraries via `pip`:

```powershell
python -m pip install --upgrade pip
pip install psutil pyautogui keyboard pywin32 uiautomation pyttsx3 numpy sounddevice
```

*(Optional)* Save a `requirements.txt` file for future installs:
```powershell
pip freeze > requirements.txt
```

### 4. Run the Blocker
Start the script from PowerShell (replace `blocker.py` with your main Python filename if different):

```powershell
python blocker.py
```

On first launch, the script automatically creates `blocklist.txt` and `history.txt` in the same directory as the script.

---

## Project Structure & Data Files

```text
project-folder/
├── blocker.py        # Main background monitor, UIA browser detector, hotkeys, and TTS engine
├── blocklist.txt     # Auto-generated & live-reloaded list of blocked [APPS] and [SITES]
├── history.txt       # Persistent stack of added items used by the Undo shortcut
└── README.md         # Project documentation
```

### Manual Editing Format (`blocklist.txt`)
You can open `blocklist.txt` in any text editor while the program is running and add or remove entries under `[APPS]` or `[SITES]`. Saving the file applies your changes immediately:

```ini
[APPS]
whatsapp.root.exe
discord.exe

[SITES]
mail.google.com
docs.google.com/spreadsheets
chat.google.com
slack.com
whatsapp.com
discord.com
```

---

## Audio Output (AirPods vs. External Display)

The blocker's voice readouts and chimes play on the output device whose name contains `AUDIO_DEVICE_NAME` (default `"airpods"`, set near the top of `blocker.py`). All other audio (videos, demos, etc.) stays on the Windows default device.

1. In **Settings → System → Sound**, set the default **Output** to the external display (e.g. "NVIDIA/Intel Display Audio" or the monitor's name).
2. Pair the AirPods. If Windows switches the default output to them on connect, switch it back to the display.
3. If the AirPods have a custom name, change `AUDIO_DEVICE_NAME` to part of that name (as shown in Sound settings).

If the device isn't connected, the blocker falls back to the default device exactly as before. The low-quality "Headset … Hands-Free" Bluetooth entry is skipped automatically.

---

## Troubleshooting

* **Hotkeys don't trigger over certain apps:** Windows prevents non-elevated scripts from intercepting keystrokes when an Administrator window (such as Task Manager or an admin terminal) is focused. Launch PowerShell via **Run as Administrator** before running `python blocker.py`.
* **`pywin32` DLL import error:** If Python raises a `win32api` or `pythoncom` import error after installation, run the `pywin32` post-install script inside your active virtual environment:
  ```powershell
  python .\.venv\Scripts\pywin32_postinstall.py -install
  ```
* **`Windows + Alt + I` conflicts with Xbox Game Bar:** If Windows Game Bar intercepts `Windows + Alt + I`, either disable Game Bar shortcuts in **Windows Settings → Gaming → Game Bar** or change `'windows+alt+i'` in `blocker.py` to `'shift+windows+i'`.
