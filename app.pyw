# Local launcher — opens browser automatically
# Run this file to use the app on your own machine.
# Colleagues on the same machine can also use http://localhost:5000

from app import app
import webbrowser
import threading

if __name__ == "__main__":
    url = "http://localhost:5000"
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    print("=" * 45)
    print("  Open Project — TPM  (Local)")
    print("=" * 45)
    print(f"  Open in browser : {url}")
    print("  Press Ctrl+C to stop")
    print("=" * 45)
    app.run(host="127.0.0.1", port=5000, debug=False)
