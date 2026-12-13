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
       menu-visualizer  (or: python -m menu_visualizer)

2. Browser Mode:
   Starts the local server and automatically pops open the default web browser.
       menu-visualizer --browser

3. Server Mode:
   Runs as a headless HTTP service (useful for remote access or testing).
       menu-visualizer --server
"""

import os
import sys
import argparse

# Ensure src/ is in sys.path when invoked directly as a script or frozen bundle
if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
    BASE_DIR = sys._MEIPASS
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    _SRC_DIR = os.path.dirname(BASE_DIR)
    if _SRC_DIR not in sys.path:
        sys.path.insert(0, _SRC_DIR)

# Guard against None stdout/stderr when launched with pythonw.exe (windowed mode without console)
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

from menu_visualizer.core.version import __version__
from menu_visualizer.app.app import app
from menu_visualizer.core.cleanup import register_exit_cleanup

# Register cleanup handler: automatically purge imports/exports older than 1 month upon exit
register_exit_cleanup()


def run_desktop():
    """
    Launch the application inside a native desktop window using pywebview.
    Uses Microsoft Edge WebView2 runtime for crisp zero-truncation rendering.
    """
    try:
        if sys.platform == "win32":
            try:
                import ctypes
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("MenuVisualizer.POSAuditTool.App")
            except Exception:
                pass

        import webview
        window = webview.create_window(
            title=f"POS Menu Visualizer & Audit Tool v{__version__}",
            url=app,
            width=1360,
            height=860,
            min_size=(960, 600),
            text_select=True,
        )
        icon_path = os.path.join(BASE_DIR, "menu_visualizer", "app", "static", "img", "app_icon.ico")
        if not os.path.exists(icon_path):
            icon_path = os.path.join(BASE_DIR, "app", "static", "img", "app_icon.ico")
        if not os.path.exists(icon_path):
            icon_path = None
        webview.start(icon=icon_path)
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
    print(f"POS MENU VISUALIZER & AUDIT TOOL v{__version__}")
    print(f"Launching in default browser: {url}")
    print("=" * 60)
    app.run(host="127.0.0.1", port=port, debug=False)


def run_server_only():
    """
    Run as a headless HTTP service.
    """
    port = 5000
    print("=" * 60)
    print(f"POS MENU VISUALIZER v{__version__} — Server Mode")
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
