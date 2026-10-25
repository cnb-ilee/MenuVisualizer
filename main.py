"""
main.py
=======
Desktop Application Launcher for the POS Menu Visualizer & Audit Tool.

Launches the application as a standalone native Windows desktop application
using PyWebView (powered by Microsoft Edge WebView2 runtime).

MODES:
------
1. Desktop Mode (Default):
   Opens a native desktop window with no browser address bar or tabs.
   When the user clicks the 'X' button, the application exits cleanly.
       .\\.venv\\Scripts\\python main.py

2. Browser Mode:
   Starts the local server and automatically pops open the default web browser.
       .\\.venv\\Scripts\\python main.py --browser

3. Server Mode:
   Runs as a headless HTTP service (useful for remote access or testing).
       .\\.venv\\Scripts\\python main.py --server
"""

import os
import sys
import argparse

# Ensure project root is in sys.path
if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
    BASE_DIR = sys._MEIPASS
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE_DIR)

# Guard against None stdout/stderr when launched with pythonw.exe (windowed mode without console)
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

from app.app import app


def run_desktop():
    """
    Launch the application inside a native desktop window using pywebview.
    Uses Microsoft Edge WebView2 runtime for crisp zero-truncation rendering.
    """
    try:
        import webview
        window = webview.create_window(
            title="POS Menu Visualizer & Audit Tool",
            url=app,
            width=1360,
            height=860,
            min_size=(960, 600),
            text_select=True,
        )
        webview.start()
    except Exception as exc:
        print(f"Native desktop window unavailable ({exc}). Falling back to browser mode...")
        run_browser()


def run_browser():
    """
    Start the local Flask server and automatically launch the default web browser.
    """
    import threading
    import webbrowser

    port = 5000
    url = f"http://127.0.0.1:{port}"

    def _open_url():
        webbrowser.open(url)

    # Delay browser opening slightly to ensure server socket is listening
    threading.Timer(1.25, _open_url).start()

    print("=" * 60)
    print("POS MENU VISUALIZER & AUDIT TOOL")
    print(f"Launching in default browser: {url}")
    print("=" * 60)
    app.run(host="127.0.0.1", port=port, debug=False)


def run_server_only():
    """
    Run as a headless HTTP service.
    """
    port = 5000
    print("=" * 60)
    print("POS MENU VISUALIZER — Server Mode")
    print(f"Listening at: http://127.0.0.1:{port}")
    print("=" * 60)
    app.run(host="127.0.0.1", port=port, debug=False)


def main():
    parser = argparse.ArgumentParser(description="POS Menu Visualizer Desktop Launcher")
    parser.add_argument(
        "--server",
        action="store_true",
        help="Run as headless web server without opening a GUI window",
    )
    parser.add_argument(
        "--browser",
        action="store_true",
        help="Run web server and auto-open in default web browser",
    )
    parser.add_argument(
        "--samples",
        "--dev",
        "--test",
        "--demo",
        action="store_true",
        dest="load_samples",
        help="Preload test/sample POS systems (Clover, KwickPOS) for development and testing",
    )
    args = parser.parse_args()

    if args.load_samples:
        os.environ["LOAD_SAMPLES"] = "1"
        app.config["LOAD_SAMPLES"] = True
    else:
        os.environ["LOAD_SAMPLES"] = "0"
        app.config["LOAD_SAMPLES"] = False

    if args.server:
        run_server_only()
    elif args.browser:
        run_browser()
    else:
        run_desktop()


if __name__ == "__main__":
    main()
