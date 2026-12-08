"""Starts WSR Automation like a normal app: serves it, then opens your browser.

    python run_app.py                 # http://127.0.0.1:5000
    python run_app.py --port 8080     # another port
    python run_app.py --no-browser    # don't open a browser window

If the app is already running on that port it just opens the browser, so double-clicking the icon twice is harmless.
Uses waitress (a real server); `python app.py` is still there for development (auto-reload, debug).
"""
import argparse
import socket
import sys
import threading
import time
import urllib.request
import webbrowser
from pathlib import Path

HERE = Path(__file__).parent


def _port_open(host: str, port: int) -> bool:
    with socket.socket() as s:
        s.settimeout(0.5)
        return s.connect_ex((host, port)) == 0


def _is_ours(host: str, port: int) -> bool:
    try:
        with urllib.request.urlopen(f"http://{host}:{port}/help", timeout=2) as r:
            return b"WSR Automation" in r.read(4000)
    except Exception:
        return False


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=5000)
    ap.add_argument("--no-browser", action="store_true")
    args = ap.parse_args()
    # after a git pull that added a package, install it before the app imports it (only inside a virtual environment)
    if sys.prefix != sys.base_prefix:
        try:
            import setup_app
            setup_app.sync_requirements(sys.executable)
        except Exception as e:   # offline or pip trouble: carry on, the app may well still start
            print(f"(Could not check for new packages: {e})")
    host, url = "127.0.0.1", f"http://127.0.0.1:{args.port}/"   # this computer only: nobody else on the network can reach it

    if _port_open(host, args.port):
        if _is_ours(host, args.port):
            print(f"WSR Automation is already running at {url}")
            if not args.no_browser:
                webbrowser.open(url)
            return 0
        print(f"Port {args.port} is used by something else. Start with:  python run_app.py --port 5001")
        return 1

    import app as wsr          # imported after the checks so a second launch is instant
    from waitress import serve

    if not args.no_browser:
        def _open():
            for _ in range(60):
                if _port_open(host, args.port):
                    webbrowser.open(url)
                    return
                time.sleep(0.25)
        threading.Thread(target=_open, daemon=True).start()

    print(f"WSR Automation is running at {url}\nClose this window (or press Ctrl+C) to stop it.")
    serve(wsr.app, host=host, port=args.port, threads=8, channel_timeout=900)   # Claude calls can take minutes
    return 0


if __name__ == "__main__":
    sys.exit(main())
