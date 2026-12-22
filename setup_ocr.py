"""Install the English Tesseract model once, before starting Folio."""

import os
from hashlib import sha256
from pathlib import Path
from urllib.request import urlopen

MODEL = Path(__file__).resolve().parent / ".tessdata" / "eng.traineddata"
URL = "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/4.1.0/eng.traineddata"
DIGEST = "7d4322bd2a7749724879683fc3912cb542f19906c83bcc1a52132556427170b2"


def install():
    if MODEL.exists() and sha256(MODEL.read_bytes()).hexdigest() == DIGEST:
        return
    with urlopen(URL, timeout=60) as response:
        data = response.read()
    if sha256(data).hexdigest() != DIGEST:
        raise SystemExit("English model verification failed. Check the download and retry.")
    MODEL.parent.mkdir(exist_ok=True)
    MODEL.write_bytes(data)


if __name__ == "__main__":
    install()
    print("English OCR model ready.")
    # This command already runs in the live Render service's build pipeline.
    if os.getenv("DJANGO_SETTINGS_MODULE") == "portal.render":
        from portal.render_build import prepare

        prepare()
