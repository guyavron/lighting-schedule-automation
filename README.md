<h1 align="center">Lighting Schedule Automation</h1>

<p align="center">
  <b>Turns manufacturer spec-sheet PDFs and a bank of past fixtures into a lighting schedule in the studio's fixed Excel format,</b><br/>
  for an architectural lighting design studio. AI reads the PDF; plain Python code writes the file.<br/>
  Anything the PDF doesn't settle is marked orange for a person to check. Nothing is guessed.
</p>

<p align="center">
  <a href="https://guyavron.github.io/lighting-schedule-automation/"><b>🔗 Live demo: the fixture picker</b></a> ·
  <img src="https://img.shields.io/badge/Python-3.10+-3776AB?style=flat&logo=python&logoColor=white" alt="Python"/>
  <img src="https://img.shields.io/badge/openpyxl-Excel-217346?style=flat&logo=microsoftexcel&logoColor=white" alt="openpyxl"/>
  <img src="https://img.shields.io/badge/Claude-Agent_Skill-D97757?style=flat&logo=anthropic&logoColor=white" alt="Claude skill"/>
  <a href="https://github.com/guyavron/lighting-schedule-automation/actions/workflows/tests.yml"><img src="https://github.com/guyavron/lighting-schedule-automation/actions/workflows/tests.yml/badge.svg" alt="Tests on Linux and Windows"/></a>
</p>

<p align="center">
  <img src="docs/pdf-to-legend.png" alt="A spec-sheet PDF on the left, and the lighting schedule row it became on the right, with two values flagged orange" width="900"/>
  <br/><sub>A spec sheet becomes a row in the schedule. The PDF says "2700K, other K please consult" and lists three finishes, so those two values are marked orange instead of picked.</sub>
</p>

<p align="center">
  <img src="docs/picker-demo.gif" alt="The fixture picker: filtering the bank, selecting fixtures and generating the export command" width="760"/>
  <br/><sub>The picker page: search and filter the bank, pick fixtures, get the command that builds the schedule. <b>All data in this repository is fictional</b>: invented brands, products and projects, and product images drawn in code.</sub>
</p>

---

## The problem

A **lighting schedule** (in Hebrew, *mikra*) is the table of every light fixture in a project: what it is, who makes it, voltage and dimming, finish, a product photo, quantities and prices. The studio writes it in a **fixed Excel format**: Hebrew, right-to-left, three blocks (ceiling / wall / floor), merged headers and colour bars.

Until now, each schedule was built by hand:

- **Re-typing from PDFs.** For each fixture, someone opens the manufacturer's spec sheet and copies the values into the right cells, in the studio's own writing style.
- **Searching old projects.** The same fixtures come back project after project, but the only way to reuse one was to find it in an old Excel file and copy it over.
- **About 1–4 hours per schedule** by my own estimate (a flat vs. an office building), plus corrections as the project moves on.

The rule that shaped everything: **a wrong value in a schedule is worse than an empty cell.** A schedule goes to clients and contractors, and an invented value looks exactly like a real one.

## What it does

- **PDF → schedule row.** Claude reads the spec sheet, writes the row in the studio's style, and **marks orange every value the PDF doesn't settle**, with a comment. When a sheet offers options ("38° / 72°"), it asks, and it collects the questions from several PDFs into one round.
- **A bank of past fixtures.** Old project schedules were merged into one searchable Excel table. Repeats are combined, and every fixture remembers which projects it came from.
- **Pick from the bank → new schedule.** A web page (search, filters, click to select) gives a command, and Python builds the schedule in the exact format.
- **New fixtures go back into the bank.** Every fixture added from a PDF is compared with the bank: *already there*, *maybe the same* (a person decides), or *new*. When the reviewed file comes back, new fixtures join the bank, **but only once nothing in the row is still orange.**
- **Safe in a shared folder.** Only one person can update the bank at a time, and a copy is saved before every change.

## How it works

The one rule: **AI decides, code writes.** Reading a spec sheet takes judgment, because every manufacturer lays it out differently. Writing the Excel file has to come out exactly the same every time.

```mermaid
flowchart LR
    PDF[/"Spec-sheet PDF"/] --> AI{{"Claude reads it:<br/>fill the value, ask,<br/>or mark orange"}}
    AI --> W["Python writes the row<br/>in the fixed format"]
    OLD[/"Old project schedules"/] --> BANK[("Fixture bank<br/>(Excel, shared folder)")]
    BANK --> PICK["Picker page:<br/>choose fixtures"]
    PICK --> W
    W --> LEG[/"Project schedule<br/>(Excel)"/]
    LEG --> REV["Person reviews<br/>the orange cells"]
    REV -- "new fixtures,<br/>nothing orange left" --> BANK
```

| Folder | What's inside |
|---|---|
| [`skill/`](skill) | `SKILL.md`: the instructions Claude follows (never invent a value, when to ask, the writing style), and the scripts it runs |
| [`bank/`](bank) | Scripts for the bank: import old schedules, compare, export, add returned fixtures, lock and backup |
| [`pages/`](pages) | The picker page and the script that builds it from the bank |
| [`examples/`](examples) | Scripts that create **all** the fictional data: template, 3 old projects, spec sheets (including broken ones) |
| [`tests/`](tests) | 64 tests for things that go wrong in real use |

## Key decisions

| Decision | Why |
|---|---|
| **AI reads, Python writes** | Spec sheets are too different for one fixed reader, but the Excel layout (merged cells, colour bars, photos in place) must be identical every time. If the AI edited the spreadsheet itself, every run would come out slightly different. |
| **Mark, don't guess** | The studio's rule: an invented value is worse than an empty cell. Unsure values are marked orange with a comment, and an empty value is marked too, so nothing is skipped silently. |
| **Columns found by their title, not their position** | Real project files add, remove and rename columns. The code reads the title row and leaves columns it doesn't know (quantities, prices) untouched. |
| **The picker page only selects** | A web page can't produce the studio's Excel format reliably. The page gives a command, and the same Python code used for PDFs builds the file. The page needs no account or server. |
| **Returning the reviewed file is the approval**, except for orange rows | No extra round of "are you sure?", but a value nobody confirmed must not spread into every future project through the shared bank. |
| **Excel in a shared folder, not a database** | The team already works in Excel. A lock and automatic backups protect it, instead of a new system they'd have to learn. |

## Challenges & how they were solved

**1. "It works" isn't "it fails safely"**

I asked Claude to test the tool against what goes wrong in real life (a scanned PDF, a broken download, a file open in Excel, two people at once, a run stopped halfway) and to reproduce each problem before fixing it. Some of what turned up:

| What happened | Why | Fix |
|---|---|---|
| A **scanned PDF** "succeeded" with no text | A scan is just a picture, so there's no text to read, but no error either. That's exactly when values get invented | The tool now stops with a clear message, and every value read from the picture is marked orange |
| A new floodlight was reported as **"already in the bank"** | The comparison also looked at the LED details line, which looks alike in every fixture | Compare model names only. Similar products now come back as "maybe" and a person decides |
| A **damaged bank** overwrote all the backups with damaged copies | The backup copied whatever file was there | A backup is taken only if the bank opens as a valid file |
| After a crash, the bank stayed **locked for 10 minutes** | A crashed run can't unlock anything | A running job keeps renewing the lock, so after a crash it frees itself in about two minutes |
| An **old picker page** exported the wrong fixture after someone sorted the bank | The page remembered row numbers, and row 31 was now a different fixture | Every fixture has a short code (`31:8e7c`), and the export stops if row 31 no longer matches |
| Two projects added the **same new fixture** to the bank twice | Each one was compared with the bank as it was earlier | Each fixture is compared again with the current bank right before it's added |

Every fix has a test, and the tests run automatically on Linux and Windows on every update.

**2. "Same fixture?" is a judgment call, so a person makes it**

The same fixture is written differently across years (the real bank has brand names spelled two or three ways). The tool gives three answers, and "maybe" always goes to a person. The first cut-off for "maybe" was a guess, and on the real bank it sent **every** new fixture to a person. It was raised to sit in the clear gap between real "new" and real "similar" scores.

**3. The photo that wasn't a photo**

At first, the largest image in the PDF was used as the product photo, and twice it was a technical diagram. Now Claude looks at the page images and chooses, and a person can mark bad photos in the bank.

## Results

- **266 fixtures in the real bank**, from **37 of the 91** old project files (the other 54 were full repeats or had a different layout).
- The PDF → row flow was checked from start to finish on **8 real spec sheets from 5 manufacturers**.
- **Honest status:** the studio's team hasn't started using it yet, so there is **no measured time saving**. The 1–4 hours above is the manual baseline it's meant to cut.
- A **2.5-minute training video**, made by Claude at my request (desktop and phone versions), for a team that doesn't use AI tools, showing the three ways in: from the bank, adding to an existing project, and a new fixture from a PDF.
- `python demo.py` runs the whole flow on fictional data in about 20 seconds.

## How I built it

I built this with an **AI-assisted workflow: Claude wrote the code and the tests**, and Claude also runs the skill day to day. My part:

- **Defined the problem with the studio**: what a schedule must contain, the writing style of the description (confirmed field by field), what counts as the same fixture, what must never be automated
- **Set the rules**: mark instead of guess, ask when a sheet offers options, one row per fixture, the returned file is the approval
- **Made the main decisions**: AI reads and code writes, a simple picker page, Excel in a shared folder instead of a database
- **Asked for failure-focused testing on real files** (old projects and spec sheets) and checked the results
- **Planned the handover**: decided the team needs an install guide and a short training video, so nothing depends on me personally

## Limitations & next steps

- **"Same fixture?" is a best guess.** Brand names that merely look alike can still score as similar, and the cut-off was set once, on one bank of 266 fixtures. Unclear cases go to a person, so nothing is lost. Next: adjust it using the cases the team decides.
- **The AI step needs Claude.** `demo.py` replays recorded decisions ([`claude_decisions.json`](examples/data/claude_decisions.json)) so the demo runs without it.
- **The photo review still uses plain row numbers.** Don't sort the bank while a photo review is open.
- **Close the files while the tool runs.** With OneDrive AutoSave on, Excel can save its own changes to the same file at the same moment.
- **Excel is a choice for this team, not for scale.** Past a few thousand fixtures or many users, a real database becomes worth it.
- **Next:** measure the real time per schedule once the team starts.

## Tech stack

| Part | Technology |
|---|---|
| AI | Claude, as an Agent Skill (`SKILL.md` + scripts) |
| Excel | Python 3, openpyxl, Pillow |
| PDF | poppler |
| Picker page | Plain HTML/CSS/JS on GitHub Pages |
| Demo data | reportlab (spec sheets), Pillow (product images drawn in code) |
| Tests | Python `unittest`, run automatically on GitHub |

## Run locally

```bash
git clone https://github.com/guyavron/lighting-schedule-automation.git
cd lighting-schedule-automation
pip install -r requirements.txt     # also needs poppler-utils (pdftotext) on PATH
python demo.py                      # writes everything to examples/out/
python -m unittest discover -s tests -v
```

Then open `examples/out/מקרא - דירת דמו.xlsx` in Excel and `examples/out/picker.html` in a browser.
Ready-made outputs are also in [`docs/sample-output/`](docs/sample-output).

---

<p align="center"><i>Built by <a href="https://github.com/guyavron">Guy Avron</a> · Industrial Engineering & Management, Ben-Gurion University</i></p>
