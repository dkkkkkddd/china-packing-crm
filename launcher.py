import os
import sys
import time
import socket
import threading
import webbrowser
from pathlib import Path

import uvicorn

BASE_DIR = Path(getattr(sys, '_MEIPASS', Path(__file__).parent))
os.chdir(BASE_DIR)

HOST = '127.0.0.1'
PORT = 8000
URL = f'http://{HOST}:{PORT}'


def wait_and_open():
    for _ in range(60):
        try:
            with socket.create_connection((HOST, PORT), timeout=1):
                webbrowser.open(URL)
                return
        except OSError:
            time.sleep(0.5)


if __name__ == '__main__':
    threading.Thread(target=wait_and_open, daemon=True).start()
    uvicorn.run('main:app', host=HOST, port=PORT, reload=False)
