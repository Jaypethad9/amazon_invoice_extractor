"""Start Django with automatic reload, or reuse the running Folio dashboard."""
import http.client
from pathlib import Path
import subprocess
import sys
import threading
import time
import webbrowser

ADDRESS = "127.0.0.1:8000"
URL = "http://localhost:8000/"


def dashboard_ready():
    connection = http.client.HTTPConnection(ADDRESS, timeout=2)
    try:
        connection.request("GET", "/login/", headers={"Host": "localhost:8000"})
        response = connection.getresponse()
        if response.status == 200 and b"<title>Folio" in response.read(4096):
            return True
        return None
    except ConnectionRefusedError:
        return False
    except (OSError, http.client.HTTPException):
        return None
    finally:
        connection.close()


def open_when_ready():
    for _ in range(60):
        if dashboard_ready():
            webbrowser.open(URL)
            return
        time.sleep(0.5)
    print(f"Dashboard not ready. Check the server output and open {URL} manually.")


def main():
    ready = dashboard_ready()
    if ready:
        webbrowser.open(URL)
        return 0
    if ready is None:
        print(f"Cannot reach Folio on {URL}. Check the process using port 8000.")
        return 1
    threading.Thread(target=open_when_ready, daemon=True).start()
    return subprocess.call(
        [sys.executable, "manage.py", "runserver", ADDRESS],
        cwd=Path(__file__).resolve().parent,
    )


if __name__ == "__main__":
    sys.exit(main())
