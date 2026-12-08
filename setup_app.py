"""First-run setup for WSR Automation. Standard library only, so it can run before anything is installed.

Run by "Start WSR.bat" when the app has not been set up yet (no .venv or no .env). It is safe to run again: every
step is skipped if it is already done, and it only asks for what is missing.

    python setup_app.py                  # the normal first run
    python setup_app.py --reconfigure    # change the key / gateway / model (also: "Change WSR settings.bat")
    python setup_app.py --shortcut       # recreate the Desktop icon
    python setup_app.py --no-test        # skip the connection test

Steps: check Python -> create .venv -> install requirements -> write .env (asks once) -> test the connection
-> create the Desktop shortcut.
"""
import argparse
import getpass
import hashlib
import os
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).parent
VENV = HERE / ".venv"
VENV_PY = VENV / "Scripts" / "python.exe"
ENV_FILE = HERE / ".env"
DEFAULT_MODEL = "claude-opus-5-5"
GATEWAY_MODEL_HINT = "claude-sonnet-5-5"
SHORTCUT_NAME = "WSR Automation.lnk"

# tests replace these two to script the answers
_input = input
_getpass = getpass.getpass


def say(text: str = "") -> None:
    print(text, flush=True)


def yes(question: str, default: bool = True) -> bool:
    hint = "Y/n" if default else "y/N"
    while True:
        answer = _input(f"{question} [{hint}] ").strip().lower()
        if not answer:
            return default
        if answer in ("y", "yes"):
            return True
        if answer in ("n", "no"):
            return False
        say("  Please answer y or n.")


# ------------------------------------------------------------------ python, venv, packages
def check_python() -> bool:
    if sys.version_info < (3, 10):
        say(f"Python 3.10 or newer is needed; this is {sys.version.split()[0]}. "
            "Install it from https://www.python.org/downloads/ and run this again.")
        return False
    return True


def ensure_venv() -> bool:
    if VENV_PY.exists():
        return True
    say("Creating the Python environment (one time, about a minute)...")
    try:
        subprocess.check_call([sys.executable, "-m", "venv", str(VENV)])
    except (subprocess.CalledProcessError, OSError) as e:
        say(f"Could not create the environment: {e}")
        return False
    return True


def sync_requirements(python_exe, req: Path | None = None, force: bool = False) -> bool:
    """pip-install requirements.txt into the environment `python_exe` belongs to, but only when the file has changed
    since the last time (so a git pull that adds a package is picked up automatically on the next start)."""
    req = req or HERE / "requirements.txt"
    marker = Path(python_exe).resolve().parent.parent / ".requirements.sha256"
    digest = hashlib.sha256(req.read_bytes()).hexdigest()
    if not force and marker.exists() and marker.read_text().strip() == digest:
        return True
    say("Installing the packages the app needs (first time: a few minutes; needs internet)...")
    code = subprocess.call([str(python_exe), "-m", "pip", "install", "--disable-pip-version-check", "-r", str(req)])
    if code != 0:
        say("The package install failed. Check your internet connection (or proxy), then run this again.")
        return False
    marker.parent.mkdir(parents=True, exist_ok=True)
    marker.write_text(digest)
    return True


# ------------------------------------------------------------------ .env
def read_env(path: Path = ENV_FILE) -> dict:
    values = {}
    if path.exists():
        for line in path.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                values[k.strip()] = v.strip().strip('"').strip("'")
    return values


def write_env(values: dict, path: Path = ENV_FILE) -> None:
    lines = ["# WSR Automation settings. One setting per line, no quotes, no spaces around '='.",
             "# Private: this file is never uploaded to GitHub. Restart the app after changing it."]
    lines += [f"{k}={v}" for k, v in values.items() if v]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def clean_key(raw: str) -> str:
    return raw.strip().strip('"').strip("'").strip()


def clean_url(raw: str) -> str:
    def tidy(u: str) -> str:                       # quotes, spaces and trailing slashes in any order, until stable
        prev = None
        while prev != u:
            prev = u
            u = u.strip().strip('"').strip("'").rstrip("/")
        return u
    url = tidy(raw)
    for tail in ("/v1/messages", "/v1"):          # the app adds this part itself
        if url.endswith(tail):
            url = tidy(url[: -len(tail)])
    return url


def has_credentials(values: dict) -> bool:
    return bool(values.get("ANTHROPIC_API_KEY") or values.get("ANTHROPIC_AUTH_TOKEN"))


def ensure_env(reconfigure: bool = False, path: Path = ENV_FILE) -> bool:
    """Make sure .env holds working-looking credentials. Returns True if the file was (re)written."""
    current = read_env(path)
    if has_credentials(current) and not reconfigure:
        say("Settings: found your saved .env, keeping it.")
        return False
    say("")
    say("Connect to Claude (asked once; saved in the private .env file next to the app).")
    say("  1) Anthropic directly: I have a key that starts with sk-ant-")
    say("  2) My company's AI gateway: I have a key and a gateway address")
    default_mode = "2" if current.get("ANTHROPIC_BASE_URL") else "1"
    while True:
        mode = _input(f"Choose 1 or 2 [{default_mode}]: ").strip() or default_mode
        if mode in ("1", "2"):
            break
        say("  Please type 1 or 2.")

    keep_key = current.get("ANTHROPIC_API_KEY") if reconfigure else None
    while True:
        prompt = "Paste your key (it will not show as you type" + (", Enter to keep the saved one" if keep_key else "") + "): "
        key = clean_key(_getpass(prompt))
        if not key and keep_key:
            key = keep_key
        if not key:
            say("  A key is needed.")
            continue
        if any(ch.isspace() for ch in key):
            say("  That contains spaces; a key is one unbroken string. Paste it again.")
            continue
        if mode == "1" and not key.startswith("sk-ant-"):
            say("  Anthropic keys start with sk-ant-. Yours doesn't, so it is probably a gateway key.")
            if not yes("  Use it anyway?", default=False):
                continue
        break

    values = {k: v for k, v in current.items()}          # keep any other settings the user added by hand
    values.pop("ANTHROPIC_AUTH_TOKEN", None)
    values["ANTHROPIC_API_KEY"] = key
    if mode == "2":
        while True:
            default_url = current.get("ANTHROPIC_BASE_URL", "")
            url = clean_url(_input(f"Gateway address (the API address, e.g. https://gateway.yourcompany.com){' [' + default_url + ']' if default_url else ''}: ")
                            or default_url)
            if url.startswith(("http://", "https://")):
                break
            say("  The address must start with https:// (it is the API address, not the website you log into).")
        values["ANTHROPIC_BASE_URL"] = url
        default_model = current.get("CLAUDE_MODEL") or GATEWAY_MODEL_HINT
        model = _input(f"Model name your gateway allows [{default_model}]: ").strip() or default_model
        values["CLAUDE_MODEL"] = model
    else:
        values.pop("ANTHROPIC_BASE_URL", None)
        default_model = current.get("CLAUDE_MODEL") or DEFAULT_MODEL
        model = _input(f"Model [{default_model}] (Enter for the default): ").strip() or default_model
        if model == DEFAULT_MODEL:
            values.pop("CLAUDE_MODEL", None)
        else:
            values["CLAUDE_MODEL"] = model
    write_env(values, path)
    say(f"Saved your settings to {path.name}.")
    return True


# ------------------------------------------------------------------ connection test
_CHECK = r'''
from dotenv import load_dotenv
load_dotenv(r"{env}")
import anthropic, claude_service as cs
try:
    cs.client().messages.create(model=cs.MODEL, max_tokens=16, messages=[{{"role": "user", "content": "Reply with the word OK."}}])
    print("OK")
except anthropic.AuthenticationError:
    print("AUTH")
except anthropic.APIConnectionError:
    print("CONNECT")
except anthropic.NotFoundError:
    print("MODEL")
except anthropic.APIStatusError as e:
    print("STATUS", e.status_code, str(e.message)[:300].replace("\n", " "))
except TypeError:
    print("NOKEY")
'''

_CHECK_MESSAGES = {
    "OK": "Connected to Claude. The key and settings work.",
    "AUTH": "The server rejected the key. Check the key (and the gateway address if you use one).",
    "CONNECT": "Could not reach the server. Check your internet connection, VPN, and the gateway address.",
    "MODEL": "The server doesn't know that model name. Use the exact model name your account or gateway allows.",
    "NOKEY": "No key was found in .env.",
}


def test_connection(python_exe=VENV_PY, env: Path = ENV_FILE) -> tuple[bool, str]:
    """One tiny request (a few tokens). Returns (worked, plain-language message)."""
    try:
        out = subprocess.run([str(python_exe), "-c", _CHECK.format(env=str(env))], cwd=HERE, capture_output=True,
                             text=True, timeout=90).stdout.strip().splitlines()
    except (subprocess.TimeoutExpired, OSError) as e:
        return False, f"The test could not run: {e}"
    result = out[-1] if out else ""
    if result in _CHECK_MESSAGES:
        return result == "OK", _CHECK_MESSAGES[result]
    if result.startswith("STATUS"):
        return False, f"The server answered with an error: {result[7:]}"
    return False, "The test gave no answer. Run the app and try Compile with Claude to see the message."


# ------------------------------------------------------------------ desktop shortcut
def _powershell(script: str, **env) -> str:
    return subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script], capture_output=True, text=True,
                          env={**os.environ, **env}, timeout=60).stdout.strip()


def desktop_dir() -> Path:
    return Path(_powershell("[Environment]::GetFolderPath('Desktop')") or Path.home() / "Desktop")


def ensure_shortcut(desktop: Path | None = None, force: bool = False) -> str:
    """Create the Desktop icon. Returns 'created', 'exists', 'skipped' or 'unsupported'."""
    if sys.platform != "win32":
        return "unsupported"
    desktop = desktop or desktop_dir()
    lnk = desktop / SHORTCUT_NAME
    target = HERE / "Start WSR.bat"
    if lnk.exists() and not force:
        current = _powershell("(New-Object -ComObject WScript.Shell).CreateShortcut($env:WSR_LNK).TargetPath", WSR_LNK=str(lnk))
        if Path(current).resolve() == target.resolve():
            say("Desktop icon: already there.")
            return "exists"
        say("A 'WSR Automation' icon exists on your Desktop but points to a different copy of the app.")
        if not yes("Point it at this copy?"):
            return "skipped"
    elif not yes("Create a 'WSR Automation' icon on your Desktop?"):
        return "skipped"
    _powershell("$s=(New-Object -ComObject WScript.Shell).CreateShortcut($env:WSR_LNK);$s.TargetPath=$env:WSR_TARGET;"
                "$s.WorkingDirectory=$env:WSR_DIR;$s.IconLocation=$env:WSR_ICON;$s.WindowStyle=7;"
                "$s.Description='Start WSR Automation and open it in your browser';$s.Save()",
                WSR_LNK=str(lnk), WSR_TARGET=str(target), WSR_DIR=str(HERE), WSR_ICON=str(HERE / "static" / "icon.ico") + ",0")
    ok = lnk.exists()
    say("Desktop icon created." if ok else "Could not create the Desktop icon (you can still use Start WSR.bat).")
    return "created" if ok else "skipped"


# ------------------------------------------------------------------ main
def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--reconfigure", action="store_true", help="change the key, gateway or model")
    ap.add_argument("--shortcut", action="store_true", help="recreate the Desktop icon")
    ap.add_argument("--no-test", action="store_true", help="skip the connection test")
    args = ap.parse_args(argv)

    say("WSR Automation setup")
    say("--------------------")
    if not check_python():
        return 1
    if not ensure_venv() or not sync_requirements(VENV_PY):
        return 1
    say("Environment and packages: ready.")

    for attempt in range(3):
        wrote = ensure_env(reconfigure=args.reconfigure and attempt == 0 or attempt > 0)
        if not wrote or args.no_test:
            break
        if not yes("Test the connection now? (sends one tiny request)"):
            break
        ok, message = test_connection()
        say("  " + message)
        if ok or not yes("Enter the settings again?"):
            break

    ensure_shortcut(force=args.shortcut)
    say("")
    say("Setup finished.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
