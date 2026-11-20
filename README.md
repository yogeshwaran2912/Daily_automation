<!-- Created by YOGESHWARAN TL -->
<div align="center">

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:000000,50:003300,100:00ff41&height=210&section=header&text=Daily%20Automation&fontSize=52&fontColor=ffffff&animation=fadeIn&fontAlignY=36&desc=Midnight%20exam%20reports%20%E2%9E%9C%20Excel%20%E2%9E%9C%20WhatsApp%2C%20fully%20hands-free&descAlignY=58&descSize=17" width="100%"/>

<img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=600&size=22&pause=1000&color=00FF41&center=true&vCenter=true&width=760&lines=%24+wake+up+at+00%3A00;%24+fetch+today's+exams...+OK;%24+build+report.xlsx...+OK;%24+send+to+WhatsApp...+DELIVERED+%E2%9C%94%E2%9C%94" alt="typing"/>

<br/>

![Python](https://img.shields.io/badge/Python-3.11-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Selenium](https://img.shields.io/badge/Selenium-4-43B02A?style=for-the-badge&logo=selenium&logoColor=white)
![WhatsApp](https://img.shields.io/badge/WhatsApp%20Web-Auto%20Send-25D366?style=for-the-badge&logo=whatsapp&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-Report-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Scheduler](https://img.shields.io/badge/Runs-Every%20Midnight-000000?style=for-the-badge&logo=clockify&logoColor=00ff41)

</div>

```text
 ____    _    ___ _  __   __      _   _   _ _____ ___  __  __    _  _____ ___ ___  _   _
|  _ \  / \  |_ _| | \ \ / /     / \ | | | |_   _/ _ \|  \/  |  / \|_   _|_ _/ _ \| \ | |
| | | |/ _ \  | || |  \ V /     / _ \| | | | | || | | | |\/| | / _ \ | |  | | | | |  \| |
| |_| / ___ \ | || |___| |     / ___ \ |_| | | || |_| | |  | |/ ___ \| |  | | |_| | |\  |
|____/_/   \_\___|_____|_|    /_/   \_\___/  |_| \___/|_|  |_/_/   \_\_| |___\___/|_| \_|
                                                            >> by YOGESHWARAN TL  v0.1
```

## 🧠 What it does

Every night, while the centre is closed, two bots make **today's exam list** as an Excel file and **send it on WhatsApp** to the team.

| Folder | Task | Time | What it sends |
|---|---|:-:|---|
| 📘 `pearsonvue\` | **PearsonVUE Daily 12AM** | 00:00 | Pearson VUE roster (start time ➜ accommodations) ➜ `reports\PearsonVUE_Exams_DD-MM-YYYY.xlsx` |
| 🟥 `Redhat\` | **RedHat Daily 1206AM** | 00:06 | Red Hat Exam Deliveries (Scheduled, your locations, your time zone) ➜ `reports\RedHat_Exams_DD-MM-YYYY.xlsx` |
| 🩺 `Repair\` | — | by hand | Repair tool for both bots |

With **0 exams**, only a short *"No exam found"* message is sent, with no file.

```mermaid
sequenceDiagram
    participant T as ⏰ Task Scheduler
    participant B as 🤖 Daily bot
    participant P as 🌐 Exam portal
    participant X as 📊 Excel
    participant W as 💬 WhatsApp Web
    T->>B: 00:00 / 00:06 start
    B->>B: wait for Chrome lock
    B->>P: log in + read today's exams
    P-->>B: exam rows
    B->>X: build report.xlsx
    B->>W: message + file to each contact
    W-->>B: ✔✔ delivered
```

## 🛡️ Built-in safety ("cyber" mode)

- 🔒 **Chrome lock** (`.chrome_in_use.lock`), so the two bots never use Chrome at the same time.
- ⏱️ **Watchdog + retry** around the Chrome attach and the scraping.
- 🧹 **Safety filters.** Rows from other locations, dates or statuses are dropped (the Red Hat search returns extras).
- 🔐 **Secure vault** (`lock.bat` / `unlock.bat`) to protect the source.
- 🔑 **Login race fix.** `run_daily.py` waits for the auto-login extension instead of failing.

## ⚙️ Setup (do it in each of `pearsonvue\` and `Redhat\`)

1. Install **Python 3.11** and **Google Chrome**, then `pip install -r requirements.txt`.
2. Open `config.ini` and set:
   | Section | What to set |
   |---|---|
   | `[chrome]` | `chrome.exe` path, debug port, Chrome shortcut (signed in to WhatsApp Web) |
   | `[pearson]` / `[redhat]` | Portal URL, login, site / location IDs, time zone |
   | `[excel]` | Report folder / file name |
   | `[whatsapp]` | Chat names (one per line), `message`, `no_exam_message` |
3. Sign in to **WhatsApp Web** once in that Chrome profile.
4. Run **`install_schedule.bat`** (as the same Windows user) to create the midnight task.

> ⚠️ **Never upload `config.ini`, `reports\` or `logs\` to GitHub.**

## 🚀 How to use

| Want to… | Do this |
|---|---|
| Make + send today's report now | Double-click **`run.bat`** |
| Test without WhatsApp | **`run_test.bat`** (makes the Excel file only) |
| Make it run every night | **`install_schedule.bat`** |
| Fix problems | **`Repair\Repair.bat`** |

```bat
:: Pearson VUE
py -3.11 run_daily.py [--date DD-MM-YYYY] [--no-whatsapp] [--nightly]
:: Red Hat
python redhat_daily.py [--date DD-MM-YYYY] [--no-whatsapp] [--nightly]
```

Logs ➜ `logs\` · Reports ➜ `reports\`

<div align="center">

## 👨‍💻 Created by

<a href="https://github.com/yogeshwaran2912"><img src="https://img.shields.io/badge/YOGESHWARAN%20TL-Automation%20Engineer-00ff41?style=for-the-badge&logo=github&logoColor=black"/></a>

**Yogeshwaran** · *The report is on WhatsApp before anyone wakes up* 🌙

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:00ff41,50:003300,100:000000&height=120&section=footer" width="100%"/>

</div>
