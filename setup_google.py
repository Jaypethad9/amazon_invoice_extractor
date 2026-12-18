"""Save the public Google web client ID for local Folio development."""
from pathlib import Path
import re

if __name__ == "__main__":
    print("Create a Web application client at https://console.cloud.google.com/auth/clients")
    print("Authorized JavaScript origins: http://localhost and http://localhost:8000")
    print("Also add http://127.0.0.1:8000 if using that address.")
    value = input("Paste the public client ID only (never a secret): ").strip()
    if not re.fullmatch(r"[0-9]+-[a-zA-Z0-9_-]+\.apps\.googleusercontent\.com", value):
        raise SystemExit("Invalid Google web client ID. No changes saved.")
    Path(__file__).with_name(".google-client-id").write_text(value, encoding="ascii")
    print("Refresh http://localhost:8000/login/ to continue.")
