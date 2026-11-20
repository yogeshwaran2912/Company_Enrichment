# Created by YOGESHWARAN TL
"""
Company Enrichment - every script in one menu.

  1. Website & No of Employees (DuckDuckGo)     -> enrich_website_and_employees.py
  2. Website, Phone & No of Employees           -> enrich_company_details.py
  3. Core Business                              -> enrich_core_business.py
  4. CEO, HR Head, Headquarters, Admin/Support  -> enrich_companies.py
  5. Shorten existing Core Business (no Chrome) -> shorten_existing_core_business.py

Usage
  python main.py                          # menu
  python main.py website  [--limit 5] [--headless] [--file x.xlsx] ...
  python main.py details  [--limit 5] [--headless] ...
  python main.py core     [--limit 5] [--headless] ...
  python main.py leaders  [--limit 5] [--headless] ...
  python main.py shorten  [x.xlsx]

  Anything after the task name goes straight to that script.
"""
import os
import subprocess
import sys
from pathlib import Path

from banner import print_banner

HERE = Path(__file__).resolve().parent

# task -> (script, menu text, uses Chrome)
TASKS = {
    "website": ("enrich_website_and_employees.py", "Website & No of Employees (DuckDuckGo)", True),
    "details": ("enrich_company_details.py", "Website, Phone & No of Employees", True),
    "core": ("enrich_core_business.py", "Core Business", True),
    "leaders": ("enrich_companies.py", "CEO, HR Head, Headquarters, Admin", True),
    "shorten": ("shorten_existing_core_business.py", "Shorten existing Core Business", False),
}
MENU_KEYS = {"1": "website", "2": "details", "3": "core", "4": "leaders", "5": "shorten", "0": "exit"}


def ask_task():
    print()
    for key, task in MENU_KEYS.items():
        if task == "exit":
            continue
        script, text, chrome = TASKS[task]
        print(f"   {key}. {text:<36} {'' if chrome else '(no Chrome)'}")
    print("   0. Exit\n")
    while True:
        task = MENU_KEYS.get(input(">>> Choose 1-5 or 0: ").strip())
        if task:
            return task
        print("    Please type a number from the menu")


def ask_options(task):
    """Questions for a task chosen from the menu -> extra arguments for its script."""
    args = []
    if task == "shorten":
        path = input(">>> Excel file (Enter = default files): ").strip().strip('"')
        return [path] if path else []

    path = input(">>> Excel file (Enter = default): ").strip().strip('"')
    if path:
        args += ["--file", path]
    limit = input(">>> How many companies (Enter = all): ").strip()
    if limit:
        if not limit.isdigit():
            print("    Not a number - running all companies")
        else:
            args += ["--limit", limit]
    if input(">>> Hide Chrome / headless? (y/N): ").strip().lower() == "y":
        args.append("--headless")
    return args


def main():
    print_banner()

    if len(sys.argv) > 1 and sys.argv[1] in ("-h", "--help"):
        print(__doc__)
        return 0
    if len(sys.argv) > 1:
        task, extra = sys.argv[1], sys.argv[2:]
        if task not in TASKS:
            print(f"Unknown task '{task}'. Choose one of: {', '.join(TASKS)}")
            return 2
    else:
        task = ask_task()
        if task == "exit":
            return 0
        extra = ask_options(task)

    script, text, _ = TASKS[task]
    path = HERE / script
    if not path.exists():  # locked by secure_vault.py: only the compiled .pyc is left
        path = path.with_suffix(".pyc")
    print(f"\n>>> {text}  ({path.name})\n", flush=True)
    env = dict(os.environ, COMPANY_ENRICHMENT_NO_BANNER="1")
    return subprocess.call([sys.executable, str(path), *extra], cwd=HERE, env=env)


if __name__ == "__main__":
    sys.exit(main())
