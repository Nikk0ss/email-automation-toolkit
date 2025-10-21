"""
run_loop_commented.py
----------------------
Ejecuta `classify_emails_commented.py` en un bucle cada N minutos.
"""

import time
import subprocess
import sys

INTERVAL_MINUTES: int = 5

def run_once() -> None:
    """Lanza el clasificador una vez en un subproceso independiente."""
    print("Running classify_emails_commented.py...")
    subprocess.call([sys.executable, "classify_emails_commented.py"])

if __name__ == "__main__":
    while True:
        run_once()
        time.sleep(INTERVAL_MINUTES * 60)
