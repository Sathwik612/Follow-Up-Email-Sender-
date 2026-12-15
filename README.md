# SGVPS Lead Mailer

Send one email per row of the CSV your Claude artifact exports, through your
SGVPS / SiteGround mail account — attaching the matching **quote file from your
Downloads folder**, and saving a copy to your **Sent** folder.

For each row it uses:

| CSV column                     | Used as                                             |
|--------------------------------|-----------------------------------------------------|
| `Email`                        | the recipient                                       |
| `Subject`                      | the subject line                                    |
| `Email HTML (paste into Brevo)`| the HTML body                                       |
| `Preheader`                    | hidden inbox-preview text (injected into the body)  |
| `Quote #`                      | searched for in Downloads → the attachment          |
| `Status`                       | optional, for `--skip-sent` and `--status`          |

Columns are matched by name, so extra columns and order don't matter.

Pure Python standard library — nothing to install.

## Why a script (and not the artifact)

A browser artifact can't open a mail-server connection or read files off your
disk. So the artifact exports the CSV, and this script — run on the computer that
has your Downloads — does the sending.

```
your artifact  ->  leads.csv  ->  send_leads.py  ->  SMTP (send) + IMAP (save to Sent)
                                        ^
                                 ~/Downloads  (quote files, matched by Quote #)
```

## Three accounts

You send three separate CSVs, one from each of your three mail accounts. All
three accounts live in `config.json` under `accounts` (`account1`, `account2`,
`account3`), and you pick one per run with `--account`. If all three mailboxes
are on the same SGVPS server, only the username / password / from address differ
between them.

## One-time setup

1. Install **Python 3** (3.8+): `python3 --version`.
2. Copy the config and fill in your three accounts:
   ```bash
   cp config.example.json config.json
   ```
   For each account set its SGVPS mail `host`, `username` (full email address)
   and `password`. Set `downloads_dir` if your downloads aren't at `~/Downloads`.
3. See the accounts and check every login + Sent folder:
   ```bash
   python3 send_leads.py --list-accounts
   python3 send_leads.py --test-connection          # tests all three accounts
   ```
   Leave `sent_folder` as `"auto"` and it detects it (SiteGround/cPanel is
   usually `INBOX.Sent`).

## Sending

Put each exported CSV next to the script, then run one per account:

```bash
# preview (sends nothing) — shows each row + the quote file it matched
python3 send_leads.py set1.csv --account account1
python3 send_leads.py set2.csv --account account2
python3 send_leads.py set3.csv --account account3

# first live test: just one row from one account
python3 send_leads.py set1.csv --account account1 --row 1 --send

# send a whole set from its account
python3 send_leads.py set1.csv --account account1 --send
python3 send_leads.py set2.csv --account account2 --send
python3 send_leads.py set3.csv --account account3 --send
```

**A plain run never sends** — it previews and tells you which quote file each row
matched. Add `--send` when the preview looks right. (You can also set
`default_account` in the config and drop `--account` when sending that one.)

### Options

| Flag                | Effect                                                     |
|---------------------|------------------------------------------------------------|
| `--account NAME`    | which account to send from (`account1`/`2`/`3`, or its email) |
| `--list-accounts`   | show the accounts in your config                           |
| `--send`            | actually send (otherwise dry run)                          |
| `--send-missing`    | send no-file rows without attachment, no prompt            |
| `--skip-missing`    | skip no-file rows, no prompt                               |
| `--row N`           | process only row N (1-based) — great for a first test      |
| `--limit N`         | process at most N rows                                      |
| `--status TEXT`     | only rows whose `Status` contains TEXT                     |
| `--skip-sent`       | skip rows whose `Status` is sent / done / complete         |
| `--test-connection` | log in to SMTP + IMAP and list folders (all accounts, or one with `--account`) |
| `--config PATH`     | use a different config file                                |

Every run writes **`send_log.csv`** next to your CSV: one line per row with the
recipient, quote, matched attachment, and result.

## How the quote file is matched

The `Quote #` value (e.g. `Q-10432`) is reduced to its number (`10432`) and the
script looks in Downloads for a file whose name contains it — so
`Quote-10432 Lincoln High.pdf` matches, but `104320....pdf` does **not** (it won't
match a number sitting inside a longer number). Subfolders are searched too.

- If several files match, it prefers a PDF, then the most recently modified.
- If **no** file matches: the first time it happens in a run, the script **asks
  you once** — "send this and every other no-file email in this run without an
  attachment? [y/N]". Your answer applies to the whole run (i.e. once per
  account, since you run one account at a time):
  - **y** → every no-file lead in that run is sent **without** an attachment, and
    leads that *do* have a file still get it attached.
  - **n** (default) → no-file leads are skipped and logged, as before.

  To answer up front without the prompt, pass `--send-missing` or
  `--skip-missing`. In a dry run the prompt doesn't appear — no-file rows show as
  `ASK`, and the summary tells you how many you'll be asked about on `--send`.
  Headless/scheduled runs (no terminal) default to skipping; use `--send-missing`
  there if you want them sent. Setting `"require_quote": false` in `config.json`
  makes `--send-missing` the permanent default.

## Config reference

| Key                 | Meaning                                                  |
|---------------------|----------------------------------------------------------|
| `smtp.security`     | `ssl` for port 465, or `starttls` for port 587           |
| `imap.sent_folder`  | `"auto"` to detect, or a name like `INBOX.Sent`          |
| `downloads_dir`     | where quote files live (default `~/Downloads`)           |
| `search_subfolders` | also look inside Downloads subfolders                    |
| `require_quote`     | skip a row if its quote file isn't found (default true)  |
| `inject_preheader`  | add the Preheader as hidden inbox-preview text           |
| `save_to_sent`      | save each sent message to the IMAP Sent folder           |

## Notes

- `config.json` holds your password — keep it private.
- One SMTP and one IMAP connection are kept open for the whole batch, so large
  CSVs send quickly.
- Failures are per-row: one bad address or missing file won't stop the rest.
- See `leads.example.csv` for the exact column layout.
