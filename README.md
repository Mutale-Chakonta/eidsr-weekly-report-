# eIDSR Weekly Report Automation

## Set Up Manual

Installation and configuration on a Windows laptop

**By:** Mutale Chakonta
**Date:** November 2026

---

## Document Information

| Item | Detail |
|---|---|
| Document | eIDSR Weekly Report Automation: Set Up Manual |
| Version | 1.0 (December 2026) |
| Applies to | `updated_eidsr_weekly_report.py` and `run_eidsr.ps1` |
| Platform | Windows 10 or Windows 11 laptop |
| Intended users | District surveillance and health information staff who need to install the weekly report on a laptop |
| Time needed | About 30 minutes |

## Contents

| No. | Section |
|---|---|
| 1 | [About this manual](#1-about-this-manual) |
| 2 | [Install Python](#2-install-python) |
| 3 | [Install the required packages](#3-install-the-required-packages) |
| 4 | [Create the folder and copy the files](#4-create-the-folder-and-copy-the-files) |
| 5 | [Point the run file at this laptop's Python](#5-point-the-run-file-at-this-laptops-python) |
| 6 | [Save your DHIS2 login on this laptop](#6-save-your-dhis2-login-on-this-laptop) |
| 7 | [Test the setup by hand](#7-test-the-setup-by-hand) |
| 8 | [Schedule the weekly task](#8-schedule-the-weekly-task) |
| 9 | [Test the scheduled task](#9-test-the-scheduled-task) |
| 10 | [Routine use and maintenance](#10-routine-use-and-maintenance) |
| 11 | [Troubleshooting](#11-troubleshooting) |
| 12 | [Good practice](#12-good-practice) |
| 13 | [Setup checklist](#13-setup-checklist) |
| A | [Appendix A: Files and folders](#appendix-a-files-and-folders) |

---

## 1. About this manual

This manual explains how to set up the automated weekly eIDSR report on a Windows laptop. Once it is done, the laptop builds a Word report from DHIS2 every Tuesday afternoon, with no manual steps.

> **Important:** run the report on only one laptop at a time, or keep the laptops on different reports folders. Two laptops writing reports for the same week leave you with two versions and no way to tell which one was reviewed.

### How to read this manual

- Work through chapters 2 to 9 in order. Each chapter depends on the one before it.
- Code boxes contain commands. Type them exactly as shown into PowerShell and press **Enter**.
- Words in **bold** are buttons, menus, tabs or file names you click or look for.
- Chapters 10 to 13 are for reference after the setup is finished.

### What you need before you start

- A Windows laptop with permission to install software.
- Internet access to your DHIS2 server.
- Your own DHIS2 username and password.
- Two files from the first laptop: **`updated_eidsr_weekly_report.py`** and **`run_eidsr.ps1`**. Copy them with a USB drive or email them to yourself.
- Optional: an Anthropic API key, if you want Claude to draft the report narrative. Without it, the report uses a standard template.

### Settings inside the script

These settings are at the top of the script file. The server address, district ID, dataset ID, district name and report author are shown as placeholders. **Replace them with your own values before the first run.** The facility level and the disease list are already set.

| Setting | Value |
|---|---|
| DHIS2 server | `https://your-dhis2-server.org` (replace with your server address, with no `/` at the end) |
| District organisation unit ID | `REPLACE_DISTRICT_ID` (replace with your district's ID) |
| District name | `Your District` (replace with your district name, which is printed on the report) |
| Facility level | `6` (health facilities). Confirm that this matches your DHIS2 hierarchy. |
| eIDSR dataset (ND2 weekly) | `REPLACE_DATASET_ID` (replace with your weekly eIDSR dataset ID) |
| Report author | `Your Name, Your Office` (replace with the name and office shown as the report author) |
| Diseases reported | 11: malaria, non-bloody diarrhoea, bilharzia, scabies, chicken pox, typhoid, dog bite, tuberculosis, pneumonia, anthrax and bloody diarrhoea |

### How to find the IDs

- **District ID:** In DHIS2, open the **Maintenance** app, choose **Organisation unit**, search for your district and open its details. The ID is the 11-character code shown there.
- **Dataset ID:** In **Maintenance**, choose **Data set**, search for the weekly eIDSR form and open its details to see the ID.
- **Facility level:** In **Maintenance**, choose **Organisation unit level** and note the number for health facilities.

Enter each value between the quotation marks on its line in the settings section, and keep the quotation marks.

---

## 2. Install Python

1. Go to python.org and download the latest Python 3 installer for Windows.
2. Run the installer. On the first screen, tick **Add Python to PATH**, then choose **Install Now**.
3. When it finishes, open PowerShell (click Start, type PowerShell, open Windows PowerShell) and check the installation:

```powershell
python --version
```

A version number such as Python 3.13 means it worked. If Windows says Python is not recognised, close PowerShell and open it again. If the message remains, reinstall Python and make sure the PATH box is ticked.

## 3. Install the required packages

In PowerShell, run this once. It downloads the libraries the script uses and may take a few minutes.

```powershell
python -m pip install requests pandas matplotlib python-docx anthropic
```

When it finishes without red error text, the packages are installed.

## 4. Create the folder and copy the files

1. Open File Explorer and go to **Local Disk (C:)**.
2. Right-click an empty space, choose **New**, then **Folder**, and name it **eIDSR** (no spaces).
3. Copy **`updated_eidsr_weekly_report.py`** and **`run_eidsr.ps1`** into **`C:\eIDSR`**.
4. Do not put the files in a subfolder such as a reports folder. The script creates its own **reports** folder next to itself.

## 5. Point the run file at this laptop's Python

The run file contains the location of Python on the first laptop. That location is different on the new laptop, so it must be updated. This is the step most often missed.

First, find where Python is installed on this laptop. Run this in PowerShell:

```powershell
python -c "import sys; print(sys.executable)"
```

1. Copy the path it prints, for example `C:\Users\Name\AppData\Local\Programs\Python\Python313\python.exe`.
2. Right-click **`run_eidsr.ps1`** in `C:\eIDSR` and choose **Edit** (or open it with Notepad).
3. Find the line that begins with `$python =` and replace the path between the quotation marks with the path you copied. Keep the quotation marks.
4. Save the file and close it.

## 6. Save your DHIS2 login on this laptop

The script needs your DHIS2 login, which is stored in an encrypted file. The encryption is tied to your Windows account and this laptop, so **a login file copied from the first laptop will not work**. Create it fresh:

```powershell
Get-Credential | Export-Clixml C:\eIDSR\dhis2_login.xml
```

A small window opens. Type your DHIS2 username and password into it with no quotation marks, then click OK. Nothing is printed when it succeeds.

Create this file while signed in to the same Windows account that will run the scheduled task. If your DHIS2 password changes later, run the same command again.

## 7. Test the setup by hand

### Quick check with demo data (optional)

This confirms Python and the packages work, without contacting DHIS2:

```powershell
cd C:\eIDSR
python updated_eidsr_weekly_report.py --demo
```

> **Warning:** the demo report is saved in the same reports folder as real reports, using made-up numbers. Delete the **reports** folder in `C:\eIDSR` before the first real run so a demo report is never mistaken for a real one.

### Real test with your DHIS2 login

```powershell
cd C:\eIDSR
powershell -ExecutionPolicy Bypass -File C:\eIDSR\run_eidsr.ps1
type C:\eIDSR\last_run.log
```

Nothing appears while the script runs, and the first run can take several minutes because it reads five years of weekly data. The last command prints the log. A successful run ends with the line "Report saved", and a new folder appears in `C:\eIDSR\reports` containing the Word report.

If the log shows an error, see the troubleshooting table in [chapter 11](#11-troubleshooting) before going further.

## 8. Schedule the weekly task

1. Click Start, type **Task Scheduler** and open it.
2. In the right panel, click **Create Task**. Do not choose Create Basic Task.

### General tab

- Name: **eIDSR Weekly Report**.
- Leave **Run only when user is logged on** selected.

### Triggers tab

- Click **New**, choose **Weekly**, tick **Tuesday** only, and set the time to **14:00**. Click OK.

Tuesday afternoon is used so that facilities have time to submit their weekly reports. Running on Monday usually returns zeros for the latest week.

### Actions tab

Click **New** and fill in the three boxes exactly as shown:

| Box | Value |
|---|---|
| Program/script | `powershell.exe` |
| Add arguments | `-NoProfile -ExecutionPolicy Bypass -File "C:\eIDSR\run_eidsr.ps1"` |
| Start in | `C:\eIDSR` (no quotation marks and no backslash at the end) |

### Conditions tab

- Untick **Start the task only if the computer is on AC power**, and untick **Stop if the computer switches to battery power**.
- Tick **Start only if the following network connection is available** and choose **Any connection**.

### Settings tab

- Tick **Run task as soon as possible after a scheduled start is missed**, so the report still runs if the laptop was off on Tuesday afternoon.

Click OK to save. If Windows asks for your Windows password, enter it.

## 9. Test the scheduled task

1. In Task Scheduler, click **Task Scheduler Library**, right-click **eIDSR Weekly Report** and choose **Run**.
2. Wait a few minutes, then press **F5**. **Last Run Result** should show `0x0`.
3. Open `C:\eIDSR\last_run.log`. It should end with "Report saved".
4. Open `C:\eIDSR\reports` and confirm that a folder for the last completed week contains a new Word report. Check the modified time to be sure it is new.

A result of `0x0` alone is not proof of success, because the task can report success even when the script stopped with an error message. The log and the new Word file are the reliable checks.

## 10. Routine use and maintenance

### Where the reports are

Each run creates a folder named for the year and week, for example `C:\eIDSR\reports\2026_W48`. It holds the Word report, the chart images, and two CSV files (`disease_summary.csv` and `alerts.csv`). `C:\eIDSR\last_run.log` shows what the latest run printed and is replaced each time the task runs.

### Run a specific week by hand

Use this to produce a report for an earlier week. Replace 45 with the week number you want:

```powershell
cd C:\eIDSR
$cred = Import-Clixml C:\eIDSR\dhis2_login.xml
$env:DHIS2_USERNAME = $cred.UserName
$env:DHIS2_PASSWORD = $cred.GetNetworkCredential().Password
python updated_eidsr_weekly_report.py --week 45
```

### Running a week again

Running the report again for the same week replaces the earlier Word file in that week's folder. If you edited a report, save a copy under another name or in another folder first.

### Change the day or time

In Task Scheduler, right-click **eIDSR Weekly Report**, choose **Properties**, open the **Triggers** tab, select the trigger and click **Edit**.

### After a DHIS2 password change

Repeat [chapter 6](#6-save-your-dhis2-login-on-this-laptop) to save the new password. Until you do, scheduled runs fail with a login error.

### Update the script

Rename the old script to `updated_eidsr_weekly_report_old.py`, copy the new file into `C:\eIDSR` with the original name, then repeat the hand test in [chapter 7](#7-test-the-setup-by-hand). The scheduled task needs no change because it uses the same file name.

## 11. Troubleshooting

| What you see | Likely cause | What to do |
|---|---|---|
| Python is not recognised | Python was not added to PATH, or PowerShell was open during installation | Close and reopen PowerShell. If it persists, reinstall Python with the PATH box ticked. |
| `ModuleNotFoundError` in the log | A package is missing | Run the pip install command in [chapter 3](#3-install-the-required-packages) again. |
| `Import-Clixml` error, or a file not found message for `dhis2_login.xml` | The login file is missing or was created on another laptop or account | Create the login file again on this laptop ([chapter 6](#6-save-your-dhis2-login-on-this-laptop)). |
| DHIS2 rejected the username or password (401) | Wrong login, expired password or a locked account | Log in to DHIS2 in a browser to check, then recreate the login file. |
| DHIS2 returned HTTP 409 or another server message | A DHIS2 server problem | Read the full server message in `last_run.log`. Contact the DHIS2 administrator if it names a server setting. |
| Last Run Result `0x2` | The task cannot find the file | Check that the files are in `C:\eIDSR` and that Start in is exactly `C:\eIDSR`. |
| Report shows zeros for the latest week | Facilities have not submitted yet | Run the task later in the week, or use the `--week` option for an earlier week. |
| No report was created on Tuesday | The laptop was off, or nobody was signed in | Switch the laptop on and sign in. The missed-start setting then runs the task. |

## 12. Good practice

- Use your own DHIS2 account on each laptop so activity in DHIS2 can be traced to you.
- Never type your password into the script or the run file, and never copy the login file between laptops.
- Only set this up on a laptop you control and that is protected with a Windows password.
- Treat every report as a draft. Verify the alerts against DHIS2 before the report is shared.
- Keep reports on the laptop secure, since they contain facility-level case counts.

## 13. Setup checklist

- [ ] Python installed, and `python --version` works
- [ ] Packages installed with pip
- [ ] `C:\eIDSR` created with the script and `run_eidsr.ps1` inside
- [ ] Python path updated in `run_eidsr.ps1`
- [ ] DHIS2 login saved with `Get-Credential` on this laptop
- [ ] Demo reports folder deleted, and a hand test ended with "Report saved"
- [ ] Scheduled task created: Tuesday 14:00, `powershell.exe`, Start in `C:\eIDSR`
- [ ] Task run from Task Scheduler and a new Word report confirmed

## Appendix A: Files and folders

| File or folder | Purpose |
|---|---|
| `C:\eIDSR` | Main folder. Everything the report needs is kept here. |
| `updated_eidsr_weekly_report.py` | The report script. It reads DHIS2, checks for alerts and writes the Word report. |
| `run_eidsr.ps1` | The run file. It loads your saved login, starts the script and writes the log. |
| `dhis2_login.xml` | Your DHIS2 login, stored encrypted. Created on each laptop and never copied between laptops. |
| `last_run.log` | What the latest run printed. Check it first when something fails. |
| `reports\YYYY_Wnn` | One folder per week, holding the Word report, charts and CSV files. |
