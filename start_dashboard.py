"""Run the dashboard locally with a dedicated loopback port."""
import http.client
import os
import threading
import webbrowser

os.environ.setdefault("DJANGO_SETTINGS_MODULE", "portal.settings")

import django
from django.core.servers.basehttp import ThreadedWSGIServer, WSGIRequestHandler
from django.contrib.staticfiles.handlers import StaticFilesHandler
from django.core.wsgi import get_wsgi_application


def open_dashboard(port):
    with_connection = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
    try:
        with_connection.request("GET", "/")
        response = with_connection.getresponse()
        if response.status == 200 and b"Folio" in response.read():
            webbrowser.open(f"http://127.0.0.1:{port}/")
    finally:
        with_connection.close()


if __name__ == "__main__":
    app = StaticFilesHandler(get_wsgi_application())
    with ThreadedWSGIServer(("127.0.0.1", 0), WSGIRequestHandler) as server:
        server.set_app(app)
        port = server.server_port
        print(f"Dashboard: http://127.0.0.1:{port}/  Keep this terminal open. Ctrl+C to stop.")
        threading.Thread(target=open_dashboard, args=(port,), daemon=True).start()
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
