#!/usr/bin/env python3
"""
send_leads.py — send one email per row of the lead CSV exported by your Claude
artifact, through your SGVPS / SiteGround mail account.

For each row it:
  * takes the recipient from the "Email" column,
  * the subject from "Subject",
  * the body from "Email HTML (paste into Brevo)" (with the Preheader injected),
  * searches your Downloads folder for the quote file matching "Quote #",
    attaches it,
  * sends via SMTP, then saves a copy to your Sent folder (one IMAP connection
    kept open for the whole batch, so it stays fast).

Pure standard library — nothing to install.

SAFETY: a plain run is a DRY RUN (nothing is sent). Add --send to actually send.

Examples:
  python3 send_leads.py leads.csv                 # preview every row, send nothing
  python3 send_leads.py leads.csv --row 2         # preview just row 2
  python3 send_leads.py leads.csv --row 2 --send  # send only row 2 (good first test)
  python3 send_leads.py leads.csv --send          # send them all
  python3 send_leads.py --test-connection         # check SMTP/IMAP login + Sent folder
"""

import argparse
import csv
import html as html_mod
import io
import imaplib
import mimetypes
import os
import re
import smtplib
import ssl
import sys
import time
from email.message import EmailMessage
from email.utils import formatdate, make_msgid, formataddr


# --------------------------------------------------------------------------- #
# config
# --------------------------------------------------------------------------- #

def load_config(path):
    import json
    if not os.path.exists(path):
        sys.exit(f"ERROR: config file not found: {path}\n"
                 f"Copy config.example.json to config.json and fill it in.")
    with open(path, "r", encoding="utf-8") as f:
        try:
            cfg = json.load(f)
        except json.JSONDecodeError as e:
            sys.exit(f"ERROR: config.json is not valid JSON: {e}")
    cfg.setdefault("downloads_dir", "~/Downloads")
    cfg.setdefault("save_to_sent", True)
    cfg.setdefault("require_quote", True)
    cfg.setdefault("inject_preheader", True)
    cfg.setdefault("search_subfolders", True)
    return cfg


def req(cfg, *keys):
    node = cfg
    for k in keys:
        if not isinstance(node, dict) or k not in node:
            sys.exit(f"ERROR: config is missing: {' -> '.join(keys)}")
        node = node[k]
    return node


# --------------------------------------------------------------------------- #
# multiple accounts
# --------------------------------------------------------------------------- #

SHARED_KEYS = ("downloads_dir", "search_subfolders", "require_quote",
               "inject_preheader", "save_to_sent")


def has_accounts(cfg):
    return isinstance(cfg.get("accounts"), dict) and len(cfg["accounts"]) > 0


def resolve_account(cfg, name):
    """Return (effective_single_account_config, label).

    Works with a multi-account config ({"accounts": {...}}) or an old-style
    single-account config (smtp/imap/from at the top level).
    """
    if not has_accounts(cfg):
        if name:
            print(f"(note: config has a single account; ignoring --account {name})")
        return cfg, cfg.get("from", {}).get("email", "single account")

    accounts = cfg["accounts"]
    key = None
    if name:
        if name in accounts:
            key = name
        else:
            low = name.strip().lower()
            for k, v in accounts.items():
                if (k.lower() == low
                        or str(v.get("label", "")).lower() == low
                        or v.get("from", {}).get("email", "").lower() == low):
                    key = k
                    break
        if key is None:
            sys.exit(f"ERROR: account '{name}' not found. Available: {', '.join(accounts)}")
    else:
        key = cfg.get("default_account")
        if not key:
            sys.exit("ERROR: this config has multiple accounts — pick one with "
                     f"--account NAME.\n  Available: {', '.join(accounts)}")
        if key not in accounts:
            sys.exit(f"ERROR: default_account '{key}' is not one of: {', '.join(accounts)}")

    acc = accounts[key]
    eff = {k: cfg[k] for k in SHARED_KEYS if k in cfg}   # shared settings
    eff.update(acc)                                       # account overrides/adds
    for k in SHARED_KEYS:
        eff.setdefault(k, cfg.get(k))
    label = acc.get("label") or key
    return eff, label


# --------------------------------------------------------------------------- #
# CSV column mapping (robust to order / extra columns / trailing tabs)
# --------------------------------------------------------------------------- #

def norm(s):
    return (s or "").strip().strip('﻿').lower()


def resolve_columns(headers):
    cols = {}
    clean = [h for h in headers if h is not None]

    def exact(name):
        for h in clean:
            if norm(h) == name:
                return h
        return None

    def contains(*words):
        for h in clean:
            hl = norm(h)
            if all(w in hl for w in words):
                return h
        return None

    cols["email"]     = exact("email") or contains("email", "address")
    cols["subject"]   = exact("subject")
    cols["html"]      = contains("email", "html") or contains("html")
    cols["quote"]     = contains("quote")
    cols["preheader"] = contains("preheader")
    cols["firstname"] = exact("firstname") or exact("first name") or contains("first", "name")
    cols["status"]    = exact("status")
    return cols


# --------------------------------------------------------------------------- #
# quote -> file matching in Downloads
# --------------------------------------------------------------------------- #

PREFERRED_EXT = {".pdf": 0, ".docx": 1, ".doc": 1, ".xlsx": 2, ".png": 3, ".jpg": 3, ".jpeg": 3}


def quote_candidates(quote_value):
    """Return search tokens derived from a Quote # value, longest/most-specific first."""
    raw = (quote_value or "").strip()
    cands = []
    if not raw:
        return cands
    # the full token with separators collapsed, e.g. "Q-10432" -> "q10432" and "q-10432"
    compact = re.sub(r"\s+", "", raw)
    if len(compact) >= 3:
        cands.append(compact)
    # the longest run of digits (usually the real number)
    digit_runs = re.findall(r"\d+", raw)
    if digit_runs:
        longest = max(digit_runs, key=len)
        if len(longest) >= 3 and longest not in cands:
            cands.append(longest)
    # de-dup, keep order, longest first
    cands = sorted(set(cands), key=lambda t: (-len(t), t))
    return cands


def token_in_name(token, name):
    """True if token appears in name; digit tokens must not be flanked by other digits."""
    name_l = name.lower()
    tok_l = token.lower()
    if tok_l.isdigit():
        return re.search(r"(?<!\d)" + re.escape(tok_l) + r"(?!\d)", name_l) is not None
    return tok_l in name_l


def find_quote_file(quote_value, downloads_dir, recursive=True):
    """Return (best_path, all_matches). best_path is None if nothing matched."""
    cands = quote_candidates(quote_value)
    if not cands:
        return None, []
    root = os.path.expanduser(downloads_dir)
    if not os.path.isdir(root):
        return None, []

    matches = []  # (specificity, ext_rank, mtime, path)
    walker = os.walk(root) if recursive else [(root, [], os.listdir(root))]
    for dirpath, _dirs, files in walker:
        for fn in files:
            if fn.startswith("."):
                continue
            for rank, tok in enumerate(cands):      # rank 0 = most specific
                if token_in_name(tok, fn):
                    path = os.path.join(dirpath, fn)
                    ext = os.path.splitext(fn)[1].lower()
                    try:
                        mtime = os.path.getmtime(path)
                    except OSError:
                        mtime = 0
                    matches.append((rank, PREFERRED_EXT.get(ext, 9), -mtime, path))
                    break
    if not matches:
        return None, []
    # best = most specific token, then preferred extension, then most recent
    matches.sort()
    best = matches[0][3]
    all_paths = [m[3] for m in matches]
    return best, all_paths


# --------------------------------------------------------------------------- #
# message building
# --------------------------------------------------------------------------- #

def html_to_text(html):
    s = html or ""
    s = re.sub(r"(?i)<\s*br\s*/?>", "\n", s)
    s = re.sub(r"(?i)</\s*(p|div|tr|li|h[1-6])\s*>", "\n", s)
    s = re.sub(r"(?s)<[^>]+>", "", s)
    s = html_mod.unescape(s)
    s = re.sub(r"[ \t]+\n", "\n", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s.strip()


def inject_preheader(html, preheader):
    if not preheader:
        return html
    hidden = (
        '<div style="display:none;max-height:0;overflow:hidden;'
        'mso-hide:all;opacity:0;color:transparent;height:0;width:0;">'
        + html_mod.escape(preheader) +
        '</div>'
    )
    return hidden + (html or "")


def build_message(cfg, to_addr, subject, body_html, preheader, attachment_path):
    from_name = cfg.get("from", {}).get("name", "")
    from_email = req(cfg, "from", "email")

    msg = EmailMessage()
    msg["From"] = formataddr((from_name, from_email))
    msg["To"] = to_addr
    reply_to = cfg.get("from", {}).get("reply_to")
    if reply_to:
        msg["Reply-To"] = reply_to
    msg["Subject"] = subject or ""
    msg["Date"] = formatdate(localtime=True)
    domain = from_email.split("@")[-1] if "@" in from_email else None
    msg["Message-ID"] = make_msgid(domain=domain)

    html = body_html or ""
    if cfg.get("inject_preheader", True):
        html = inject_preheader(html, preheader)
    text = html_to_text(body_html or "") or "Please view this message in an HTML-capable client."
    msg.set_content(text)
    if html.strip():
        msg.add_alternative(html, subtype="html")

    if attachment_path:
        ctype, enc = mimetypes.guess_type(attachment_path)
        if ctype is None or enc is not None:
            ctype = "application/octet-stream"
        maintype, subtype = ctype.split("/", 1)
        with open(attachment_path, "rb") as fh:
            msg.add_attachment(fh.read(), maintype=maintype, subtype=subtype,
                               filename=os.path.basename(attachment_path))
    return msg


# --------------------------------------------------------------------------- #
# mailer (keeps SMTP + IMAP connections open for the batch)
# --------------------------------------------------------------------------- #

def _parse_folder_name(line):
    if isinstance(line, bytes):
        line = line.decode("utf-8", "replace")
    if line.rstrip().endswith('"'):
        return line.rstrip()[:-1].rsplit('"', 1)[-1]
    return line.split()[-1].strip('"')


def detect_sent_folder(M):
    typ, data = M.list()
    if typ != "OK" or not data:
        return "Sent"
    lines = [d.decode("utf-8", "replace") if isinstance(d, bytes) else d for d in data]
    for line in lines:
        if "\\Sent" in line:
            return _parse_folder_name(line)
    for line in lines:
        name = _parse_folder_name(line)
        if name.lower().split(".")[-1] == "sent":
            return name
    return "Sent"


class Mailer:
    def __init__(self, cfg):
        self.cfg = cfg
        s = req(cfg, "smtp")
        ctx = ssl.create_default_context()
        if s.get("security", "ssl").lower() == "ssl":
            self.smtp = smtplib.SMTP_SSL(req(cfg, "smtp", "host"), int(s.get("port", 465)),
                                         context=ctx, timeout=30)
        else:
            self.smtp = smtplib.SMTP(req(cfg, "smtp", "host"), int(s.get("port", 587)), timeout=30)
            self.smtp.ehlo(); self.smtp.starttls(context=ctx); self.smtp.ehlo()
        self.smtp.login(req(cfg, "smtp", "username"), req(cfg, "smtp", "password"))

        self.imap = None
        self.sent_folder = None
        if cfg.get("save_to_sent", True):
            i = req(cfg, "imap")
            self.imap = imaplib.IMAP4_SSL(req(cfg, "imap", "host"), int(i.get("port", 993)),
                                          ssl_context=ctx, timeout=30)
            self.imap.login(req(cfg, "imap", "username"), req(cfg, "imap", "password"))
            folder = i.get("sent_folder", "auto")
            self.sent_folder = detect_sent_folder(self.imap) if (not folder or folder == "auto") else folder

    def send(self, msg, to_addr):
        self.smtp.send_message(msg, from_addr=req(self.cfg, "from", "email"), to_addrs=[to_addr])
        if self.imap is not None:
            typ, _ = self.imap.append(self.sent_folder, "(\\Seen)",
                                      imaplib.Time2Internaldate(time.time()), msg.as_bytes())
            if typ != "OK":
                return f"sent, but IMAP APPEND returned {typ}"
            return f"sent + saved to {self.sent_folder}"
        return "sent"

    def close(self):
        for conn, fn in ((self.smtp, "quit"), (self.imap, "logout")):
            if conn is not None:
                try:
                    getattr(conn, fn)()
                except Exception:
                    pass


# --------------------------------------------------------------------------- #
# main run
# --------------------------------------------------------------------------- #

def read_rows(csv_path):
    """Read the CSV no matter how it was saved (UTF-8, UTF-8 BOM, UTF-16, or
    Windows-1252 / ANSI from Excel). Never crashes on a stray byte."""
    with open(csv_path, "rb") as f:
        raw = f.read()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):          # UTF-16 byte-order mark
        text = raw.decode("utf-16")
    else:
        text = None
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:                                # last resort, can't fail
            text = raw.decode("latin-1", errors="replace")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    reader = csv.DictReader(io.StringIO(text))
    headers = reader.fieldnames or []
    rows = list(reader)
    return headers, rows


def test_connection(cfg):
    print("SMTP ...")
    try:
        m = Mailer({**cfg, "save_to_sent": False})
        m.smtp.noop(); m.close(); print("  login OK")
    except Exception as e:
        print(f"  FAILED: {e}")
    print("IMAP ...")
    try:
        i = req(cfg, "imap")
        ctx = ssl.create_default_context()
        M = imaplib.IMAP4_SSL(req(cfg, "imap", "host"), int(i.get("port", 993)), ssl_context=ctx, timeout=30)
        M.login(req(cfg, "imap", "username"), req(cfg, "imap", "password"))
        typ, data = M.list()
        print("  login OK. Mailboxes:")
        for d in (data or []):
            print("    -", _parse_folder_name(d))
        print("  Detected Sent folder:", detect_sent_folder(M))
        M.logout()
    except Exception as e:
        print(f"  FAILED: {e}")


def decide_missing(state, n, name, email, quote, do_send, missing_mode):
    """Whether to send a row that has no attachment.
    Returns True (send without attachment), False (skip), or None (dry run,
    undecided — caller marks it 'ASK'). In 'ask' mode it prompts at most once
    per run and reuses that answer for every later no-file row."""
    if missing_mode == "send":
        return True
    if missing_mode == "skip":
        return False
    if state["answer"] is not None:          # already decided this run
        return state["answer"]
    if not do_send:                          # dry run: never prompt
        return None
    if not sys.stdin.isatty():               # headless/scheduled: safe default
        print("  (no quote file and not an interactive terminal — skipping these; "
              "use --send-missing to send them without attachment)")
        state["answer"] = False
        return False
    print(f"\n  ! Row {n}: {name} <{email}> (Quote {quote}) has no quote file in Downloads.")
    try:
        ans = input("    Send this AND every other no-file email in THIS run "
                    "without an attachment? [y/N]: ").strip().lower()
    except EOFError:
        ans = ""
    state["answer"] = ans in ("y", "yes")
    print("    -> " + ("sending no-file emails WITHOUT attachment for this run"
                       if state["answer"] else "skipping no-file emails for this run") + "\n")
    return state["answer"]


def run(cfg, csv_path, do_send, only_row, limit, only_status, skip_sent, missing_mode):
    headers, rows = read_rows(csv_path)
    cols = resolve_columns(headers)

    missing = [k for k in ("email", "html") if not cols.get(k)]
    if missing:
        sys.exit(f"ERROR: could not find column(s) for {missing} in CSV headers:\n  {headers}")

    dl = cfg.get("downloads_dir", "~/Downloads")
    recursive = cfg.get("search_subfolders", True)

    def cell(row, key):
        col = cols.get(key)
        return (row.get(col, "") or "").strip() if col else ""

    log = []
    mailer = None
    processed = 0
    state = {"answer": None}     # the once-per-run "send without attachment?" decision
    try:
        for n, row in enumerate(rows, 1):
            if only_row and n != only_row:
                continue
            email = cell(row, "email")
            status = cell(row, "status")
            subject = cell(row, "subject")
            quote = cell(row, "quote")
            body_html = cell(row, "html")
            preheader = cell(row, "preheader")
            name = cell(row, "firstname")

            if not email:
                log.append((n, "", quote, "", "skip", "no email in row"))
                print(f"[row {n}] SKIP — no email");  continue
            if only_status and only_status.lower() not in status.lower():
                continue
            if skip_sent and status.lower() in ("sent", "done", "complete", "sent ✓"):
                log.append((n, email, quote, "", "skip", f"status={status}"))
                print(f"[row {n}] SKIP — status '{status}'");  continue

            # find the quote attachment
            att_path, all_matches = find_quote_file(quote, dl, recursive) if quote else (None, [])
            att_name = os.path.basename(att_path) if att_path else ""
            att_note = ""

            if att_path is None:
                reason = (f"no file in Downloads for Quote # {quote}" if quote
                          else "no Quote # in row")
                dec = decide_missing(state, n, name, email, quote or "—", do_send, missing_mode)
                if dec is None:          # dry run, ask mode: would prompt on --send
                    print(f"[row {n}] ASK  {name} <{email}>  quote={quote or '—'}  "
                          f"[{reason} — will ask on --send]")
                    log.append((n, email, quote, "", "ask", reason))
                    continue
                if dec is False:
                    print(f"[row {n}] SKIP — {reason}  ({name} <{email}>)")
                    log.append((n, email, quote, "", "skip", reason))
                    continue
                att_note = f"{reason} — sending WITHOUT attachment"
            elif len(all_matches) > 1:
                att_note = f"{len(all_matches)} matches, using {att_name}"

            processed += 1
            desc = f"{name} <{email}>  subj={subject!r}  quote={quote or '—'}  file={att_name or '—'}"
            if att_note:
                desc += f"  [{att_note}]"

            if not do_send:
                print(f"[row {n}] DRY  {desc}")
                log.append((n, email, quote, att_name, "dry-run", att_note))
            else:
                if mailer is None:
                    mailer = Mailer(cfg)
                try:
                    msg = build_message(cfg, email, subject, body_html, preheader, att_path)
                    result = mailer.send(msg, email)
                    print(f"[row {n}] OK   {desc} -> {result}")
                    log.append((n, email, quote, att_name, "sent", result))
                except Exception as e:
                    print(f"[row {n}] FAIL {desc} -> {e}")
                    log.append((n, email, quote, att_name, "fail", str(e)))

            if limit and processed >= limit:
                break
    finally:
        if mailer is not None:
            mailer.close()

    # write a log next to the CSV
    log_path = os.path.join(os.path.dirname(os.path.abspath(csv_path)), "send_log.csv")
    with open(log_path, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["row", "email", "quote", "attachment", "result", "note"])
        w.writerows(log)

    sent = sum(1 for r in log if r[4] == "sent")
    fail = sum(1 for r in log if r[4] == "fail")
    skip = sum(1 for r in log if r[4] == "skip")
    asked = sum(1 for r in log if r[4] == "ask")
    print("\n" + "-" * 52)
    if do_send:
        print(f"sent: {sent}   failed: {fail}   skipped: {skip}")
    else:
        extra = f"   no-file (will ask on --send): {asked}" if asked else ""
        print(f"DRY RUN — would send: {processed}   skipped: {skip}{extra}   (add --send to send)")
    print(f"log written to: {log_path}")
    return 1 if fail else 0


def main():
    ap = argparse.ArgumentParser(description="Send the lead CSV through SGVPS, attaching quote files from Downloads.")
    ap.add_argument("csv", nargs="?", default="leads.csv", help="the lead CSV from your artifact (default leads.csv)")
    ap.add_argument("--config", default="config.json")
    ap.add_argument("--send", action="store_true", help="actually send (otherwise dry run)")
    ap.add_argument("--row", type=int, help="process only this row number (1-based)")
    ap.add_argument("--limit", type=int, help="process at most N rows")
    ap.add_argument("--status", help="only rows whose Status contains this text")
    ap.add_argument("--skip-sent", action="store_true", help="skip rows whose Status is sent/done/complete")
    ap.add_argument("--send-missing", action="store_true",
                    help="send rows with no quote file, without attachment (no prompt)")
    ap.add_argument("--skip-missing", action="store_true",
                    help="skip rows with no quote file (no prompt)")
    ap.add_argument("--account", help="which configured account to send from (see --list-accounts)")
    ap.add_argument("--list-accounts", action="store_true", help="show the accounts in your config")
    ap.add_argument("--test-connection", action="store_true")
    args = ap.parse_args()

    cfg = load_config(args.config)

    if args.list_accounts:
        if has_accounts(cfg):
            print("Configured accounts (use the name with --account):")
            for k, v in cfg["accounts"].items():
                mark = "  *default" if cfg.get("default_account") == k else ""
                email = v.get("from", {}).get("email", "?")
                lbl = v.get("label", "")
                print(f"  {k:12} {email}  {lbl}{mark}")
        else:
            print("Single account:", cfg.get("from", {}).get("email", "?"))
        return

    if args.test_connection:
        if has_accounts(cfg) and not args.account:
            for k in cfg["accounts"]:
                eff, label = resolve_account(cfg, k)
                print(f"== {label} ({k}) ==")
                test_connection(eff)
        else:
            eff, label = resolve_account(cfg, args.account)
            print(f"== {label} ==")
            test_connection(eff)
        return

    if not os.path.exists(args.csv):
        sys.exit(f"ERROR: CSV not found: {args.csv}")

    if args.send_missing and args.skip_missing:
        sys.exit("ERROR: use only one of --send-missing / --skip-missing")

    eff, label = resolve_account(cfg, args.account)
    if args.send_missing:
        missing_mode = "send"
    elif args.skip_missing:
        missing_mode = "skip"
    elif not eff.get("require_quote", True):   # config says a quote isn't required
        missing_mode = "send"
    else:
        missing_mode = "ask"                   # default: ask once per run

    mode = "SEND" if args.send else "DRY RUN"
    print(f"[{mode}]  account: {label}   csv: {args.csv}\n")
    sys.exit(run(eff, args.csv, args.send, args.row, args.limit,
                 args.status, args.skip_sent, missing_mode))


if __name__ == "__main__":
    try:
        main()
    except BrokenPipeError:
        try:
            sys.stdout.close()
        except Exception:
            pass
        os._exit(0)
    except KeyboardInterrupt:
        sys.exit(130)
