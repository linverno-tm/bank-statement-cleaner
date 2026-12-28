# SoddaHisobot

A Windows desktop app that turns raw Uzbek bank statements into short, grouped Excel reports for bookkeeping.

The interface is in Uzbek. It is built for statements exported from Hamkorbank Client-Bank.

**[Download the latest release](https://github.com/linverno-tm/bank-statement-cleaner/releases/latest)**

## What it does

- Reads `.xlsx` statements, and the HTML files that the bank exports with an `.xls` name.
- Groups payments by counterparty and purpose, for example card terminals and bank fees.
- Asks once about a counterparty it does not know and remembers the answer for later files.
- Writes one simplified workbook per statement, plus a text file that lists low-confidence rows to check by hand.
- Processes several files in one run.

## Use it

1. Download `SoddaHisobot.zip` from the latest release and unpack it.
2. Run `SoddaHisobot.exe`. No installation is needed.
3. Choose the statement files and an output folder, then press **Boshlash** (Start).

Keep `persist_dictionary.json` next to the `.exe`. It stores the group names you have entered.

## What is sent over the network

Bank statements are sensitive, so here is everything the app sends:

| When | What | Where |
|---|---|---|
| On start | Computer name and app version | The project's Cloudflare Worker |
| After an error | Computer name, app version and the error text (up to 1,000 characters) | The same Worker |
| When it meets unknown counterparties and AI suggestions are on | Computer name, counterparty names, payment descriptions, and any rules or past corrections you have saved | Google Gemini, through the same Worker |

AI suggestions are **on by default**. Clear the **AI takliflari** checkbox to turn them off; the app then asks you to enter the group yourself. The Worker counts AI requests but does not store their text. Its code is in [`telemetry/`](telemetry/).

## How updates work

`SoddaHisobot.exe` is a small launcher. On every start it downloads `core.py` from the `master` branch and runs it. If that fails, it uses the last version that worked, and then the copy built into the `.exe`.

This means that **a push to `master` reaches every user the next time they open the app**.

## Development

Requires Windows and Python 3.12.

```powershell
pip install -r requirements.txt
python core.py              # run the app from source
python tests/sintetik.py    # test with a generated statement, also run in CI
```

`tests/golden.py` compares results with real statements. Those files are private client data and are never committed.

| File | Purpose |
|---|---|
| `core.py` | Parsing, grouping, Excel output and the interface |
| `launcher.py` | Downloads and starts `core.py`; compiled into the `.exe` |
| `telemetry/` | Cloudflare Worker for version pings, error reports and AI requests |
| `UI_QOLLANMA.md` | Notes on the Tkinter interface, in Uzbek |

Pushing a tag such as `v2.2.0` builds the `.exe` and publishes a release.
