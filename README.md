<!-- Created by YOGESHWARAN TL -->
<div align="center">

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:1a002e,50:6a00f4,100:ff00e5&height=210&section=header&text=Company%20Enrichment&fontSize=52&fontColor=ffffff&animation=fadeIn&fontAlignY=36&desc=AI-style%20company%20intelligence%20%E2%80%A2%20live%20Chrome%20%E2%80%A2%20Excel&descAlignY=58&descSize=17" width="100%"/>

<img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=600&size=22&pause=1000&color=FF00E5&center=true&vCenter=true&width=760&lines=%3E+Loading+company+list...;%3E+Finding+CEO+%2B+HR+Head+%E2%9C%94;%3E+Website%2C+phone%2C+headcount+%E2%9C%94;%3E+Core+business+classified+%F0%9F%A7%A0" alt="typing"/>

<br/>

![Python](https://img.shields.io/badge/Python-3-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Selenium](https://img.shields.io/badge/Selenium-4.20-43B02A?style=for-the-badge&logo=selenium&logoColor=white)
![DuckDuckGo](https://img.shields.io/badge/DuckDuckGo-Search-DE5833?style=for-the-badge&logo=duckduckgo&logoColor=white)
![Chrome](https://img.shields.io/badge/Chrome-Live%20Desktop-4285F4?style=for-the-badge&logo=googlechrome&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-openpyxl-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)

</div>

```text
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
                                       >> by YOGESHWARAN TL  v0.1
```

## 🧠 What it does

Give it an Excel sheet with **company names** and it fills in the rest. It drives a **real, visible Chrome window** on your desktop, so you can watch every search live.

| Column | Filled by |
|---|---|
| 👔 CEO Name + LinkedIn URL | `leaders` |
| 🧑‍💼 HR Head Name + LinkedIn URL | `leaders` |
| 🏙️ Headquarters (City, State, Country) | `leaders` |
| 🛠️ Admin / Support Person + LinkedIn | `leaders` |
| 🧠 Core Business (short tags, e.g. *IT Infrastructure*) | `core` |
| 🌐 Company Website | `website` / `details` |
| ☎️ Company Phone Number | `details` |
| 👥 No of Employees | `website` / `details` |

```mermaid
flowchart LR
    X[(📊 Excel<br/>Company Name)] --> M{main.py menu}
    M -->|1 website| W[🦆 DuckDuckGo<br/>website + employees]
    M -->|2 details| D[🌐 website + phone<br/>+ employees]
    M -->|3 core| C[🧠 Core Business]
    M -->|4 leaders| L[👔 CEO / HR / HQ / Admin]
    M -->|5 shorten| S[✂️ shorten tags<br/>no Chrome]
    W & D & C & L & S --> O[(📊 Excel<br/>saved every 5 rows)]
    style M fill:#6a00f4,color:#fff
    style O fill:#0b3d2e,stroke:#00ff9c,color:#fff
```

## 🛡️ Built-in safety

- 💾 **Saves every 5 rows.** If Excel has the file open, it saves to `companies_sample_updated.xlsx` instead, so no data is lost.
- ⏯️ **Safe resume.** Rows already done are skipped.
- 🔐 **Secure vault.** `lock.bat` / `unlock.bat`.

## ⚙️ Setup

1. Install **Python 3** + **Google Chrome**, then:
   ```bat
   pip install -r requirements.txt
   ```
2. Copy `.env.example` to `.env` and fill it in (optional settings / keys).
3. Put your company list in `companies_sample.xlsx` (column **Company Name**), or pass `--file your.xlsx`.
4. **Close the Excel file** before running.

> ⚠️ **Never upload `.env`, your Excel files or the `chrome_*_profile\` folders to GitHub.** The Chrome profiles hold saved logins.

## 🚀 How to use

Double-click **`run_main.bat`** for the menu, or:

```bat
python main.py                          :: menu
python main.py website  --limit 5       :: test on 5 companies first
python main.py details  --headless      :: run without showing Chrome
python main.py core
python main.py leaders  --file my_companies.xlsx
python main.py shorten  my_companies.xlsx
```

Anything after the task name goes straight to that script.

## 📁 Files

```text
main.py                            menu
enrich_website_and_employees.py    1. website + employees (DuckDuckGo)
enrich_company_details.py          2. website + phone + employees
enrich_core_business.py            3. core business
core_business_extractor.py         core business tag logic
enrich_companies.py                4. CEO / HR / HQ / admin
shorten_existing_core_business.py  5. shorten tags (offline)
generate_sample.py                 makes a sample Excel file
banner.py                          start-up banner
```

<div align="center">

## 👨‍💻 Created by

<a href="https://github.com/yogeshwaran2912"><img src="https://img.shields.io/badge/YOGESHWARAN%20TL-Automation%20Engineer-ff00e5?style=for-the-badge&logo=github&logoColor=white"/></a>

**Yogeshwaran** · *A company name in, a full company profile out* 🧠

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:ff00e5,50:6a00f4,100:1a002e&height=120&section=footer" width="100%"/>

</div>
