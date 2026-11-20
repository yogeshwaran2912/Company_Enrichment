"""
Start-up banner shown by every Company Enrichment script.
"""
import os

VERSION = "0.1"
AUTHOR = "YOGESHWARAN TL"

BANNER = r"""
               ____   ___   __  __  ____      _     _   _ __   __
              / ___| / _ \ |  \/  ||  _ \    / \   | \ | |\ \ / /
             | |    | | | || |\/| || |_) |  / _ \  |  \| | \ V /
             | |___ | |_| || |  | ||  __/  / ___ \ | |\  |  | |
              \____| \___/ |_|  |_||_|    /_/   \_\|_| \_|  |_|
     _____  _   _  ____   ___   ____  _   _  __  __  _____  _   _  _____
    | ____|| \ | ||  _ \ |_ _| / ___|| | | ||  \/  || ____|| \ | ||_   _|
    |  _|  |  \| || |_) | | | | |    | |_| || |\/| ||  _|  |  \| |  | |
    | |___ | |\  ||  _ <  | | | |___ |  _  || |  | || |___ | |\  |  | |
    |_____||_| \_||_| \_\|___| \____||_| |_||_|  |_||_____||_| \_|  |_|
"""


def print_banner():
    # main.py already showed it before starting this script
    if os.getenv("COMPANY_ENRICHMENT_NO_BANNER"):
        return
    print(BANNER)
    print("=" * 78)
    print(f"By {AUTHOR}".center(78))
    print(f"Version {VERSION}".center(78))
    print("=" * 78)
