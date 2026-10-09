# Outlook Export Tool — User Manual

**Script:** `outlook_export.py`
**Audience:** End users running exports for their own reference or LLM ingestion needs
**Last updated:** 2026-08-22

---

## 1. What This Tool Does

Pulls emails from your Outlook Inbox and/or Sent Items and saves each one as a separate markdown file. Each file includes the sender, date, subject, and other details at the top, followed by the full message text. This format is designed to be easy for an LLM to read and reference.

You can narrow what gets exported by date range, sender, or subject, run it repeatedly (it only pulls new messages each time), and optionally clean up the message text by removing signatures, disclaimers, quoted reply chains, signature images, and tracking pixels.

---

## 2. Before You Start

- This only runs on a Windows computer with Outlook installed and set up.
- Someone with admin access needs to install it once (see the Admin Manual). After that, you can run it yourself using the commands below.
- Ask your admin where your export files are being saved (`OUTPUT_DIR`), that is where you will find your results.

---

## 3. Basic Commands

Run these from a command prompt or PowerShell window, in the folder where the script is saved.

### Export everything from the last 30 days (default)

```bash
python outlook_export.py
```

### Export a specific date range

```bash
python outlook_export.py --start 2026-08-01 --end 2026-08-18
```

### Export only messages from a specific person

```bash
python outlook_export.py --sender morgan
```

This matches partial names or email addresses, so `morgan` will catch `Taylor Morgan` or `taylor.morgan@example.com`.

### Export only messages with a certain word in the subject

```bash
python outlook_export.py --subject Atlas
```

### Export from Inbox only, or Sent Items only

```bash
python outlook_export.py --folders inbox
python outlook_export.py --folders sent
```

### Combine filters

You can combine any of the above in one command. For example, last 7 days, Inbox only, from Morgan:

```bash
python outlook_export.py --start 2026-08-11 --end 2026-08-18 --folders inbox --sender morgan
```

---

## 4. Cleaning Up the Message Text

By default, the exported text is the full, unmodified message body. If you'd rather have cleaner text for LLM use, without signatures, legal disclaimers, quoted reply chains, embedded signature logos, or tracking pixels, you can turn on any of these:

| Flag | Removes |
|---|---|
| `--strip-signature` | Sign-off blocks at the end like "Best regards, Name" or "Sent from my iPhone" |
| `--strip-disclaimer` | Legal/confidentiality paragraphs often auto-added at the bottom of corporate email |
| `--strip-quoted-header` | The quoted prior message below a reply (the "-----Original Message-----" or "On ... wrote:" section). Forwarded messages, bottom-posted replies and inline replies are left alone |
| `--strip-signature-images` | Embedded logo/signature images from the attachments list (these aren't real attachments, just graphics in someone's signature) |
| `--strip-tracking-pixels` | Invisible 1x1 tracking images sometimes embedded in marketing or newsletter-style emails |

Turn on just what you want:

```bash
python outlook_export.py --strip-signature --strip-quoted-header
```

Or turn everything on at once:

```bash
python outlook_export.py --strip-all
```

These can be combined with your date/sender/subject filters like any other flag:

```bash
python outlook_export.py --start 2026-08-11 --end 2026-08-18 --sender morgan --strip-all
```

**These are off by default** and stay off unless you specifically add them to your command (or your admin has set one on permanently). Nothing changes about your existing exports unless you use these flags.

**A note on accuracy:** by default (`conservative` mode) the cleanup only removes things it is sure about. If it is unsure, for example a "Thanks," followed by more text, a reply typed below the quoted message, or a forwarded email, it leaves the text in and notes why under `body_cleaning` > `warnings` in the file's header (see Section 6). The usual mistake is therefore a signature left in, not content deleted. Add `--cleaning-mode aggressive` for a more thorough cleanup if you are willing to review the results. When something is removed with less than full certainty, the original body is saved next to the file as `<name>.raw.txt`; use `--keep-raw always` to save it every time. If the exact original wording matters, leave these options off.

---

## 5. Running It Regularly

If your admin has scheduled this to run automatically, you do not need to do anything, new mail will be picked up on its own on the configured schedule.

If you are setting this up yourself for the first time, run `python outlook_export.py --check` once. It confirms Outlook is reachable and that the output folders can be written, and it exports nothing.

If you want to run it yourself on demand between scheduled runs, just run:

```bash
python outlook_export.py
```

with no extra flags. It will automatically pick up only what has arrived since the last run, you will not get duplicate files.

**Note:** if you use `--start`, `--end`, `--sender` or `--subject` to pull something specific on demand (like a one-off request), that does not count as your "regular" sync. The files are written, but the tool's record of what it already exported is not changed, so the automatic recurring run is unaffected. (`--end` includes the whole end date.) If a run reports failures (exit code 2), re-run it; the messages that failed are retried automatically.

---

## 6. Understanding Your Output Files

Each exported email becomes one file, named like:

```
20260815_091200_inbox_re_atlas_blocker_review.md
```

That's the date and time, which folder it came from, and a short version of the subject line.

Opening one of these files, you'll see something like this at the top:

```yaml
---
date: "2026-08-15T09:12:00-04:00"
folder: "inbox"
sender: "taylor.morgan@example.com"
sender_name: "Taylor Morgan"
sender_smtp_source: "message_property"
to: "Alex Rivera"
cc: ""
bcc: ""
subject: "RE: Atlas blocker review"
conversation_id: "AAQkAG..."
conversation_topic: "Atlas blocker review"
attachments:
  - filename: "blocker_summary.docx"
    size_bytes: 48213
cleaning_applied:
  - strip_quoted_header
  - strip_signature
---
```

followed by the full message text below the line.

- **`date`** is the local time the message was received (Inbox) or sent (Sent Items), followed by your computer's offset from UTC, for example `-04:00` in New York during summer time.
- **`sender`** is the sender's email address when Outlook could provide one, otherwise their name. `sender_smtp_source` says which: if it shows `unresolved`, `sender` is a name, and a `sender_x500` line holds the internal Exchange address. Add `--resolve-recipients` to also get the recipients' email addresses in a `recipients` list.
- **`conversation_id`** lets you (or a tool) group all messages in the same email thread together, even if the subject line changed slightly over time.
- **`attachments`** lists what was attached, by name and size. The attachment files themselves are not exported, just this list.
- **`body_cleaning`** appears when you used a text cleanup flag. It lists each thing removed (which rule, how confident, how many characters, a short preview), any text the cleanup considered removing but kept, and the name of the `.raw.txt` copy if one was saved.
- **`cleaning_applied`** only appears with content if you used one of the cleanup flags from Section 4, and lists exactly which ones actually changed something in that specific message. If you didn't use any cleanup flags, or a flag was on but found nothing to remove in that message, this will show as empty (`[]`).

---

## 7. Frequently Asked Questions

**Q: I ran the export and got zero files. What happened?**
Check the message printed in the command window after it finishes, it will tell you how many messages were found, filtered out, or already exported. Most often this means your filter (sender/subject) didn't match anything in the date range checked, or everything in that range was already exported previously.

**Q: Will running this twice create duplicate files?**
No. It keeps track of what it already exported and skips those automatically. Each file name ends with a short code taken from the message's Outlook ID, so two messages with the same subject and time never overwrite each other.

**Q: Can I get emails from a folder other than Inbox or Sent Items?**
Not currently. Only those two are supported. Ask your admin if you need another folder covered.

**Q: Does this export attachments themselves, or just the list of attachment names?**
Just the list, names and file sizes. The actual attachment content is not pulled out.

**Q: A popup appeared in Outlook asking if a program can access my email. Should I click yes?**
Check with your admin first, this is a normal Outlook security prompt, but whether it's expected depends on your organization's settings. Do not click through an unexpected prompt without confirming first.

**Q: Can I search across all my exported files at once?**
Yes, since they are plain text markdown files, any text search tool (including feeding them to an LLM) can search across the whole folder at once. That's the intended use of this format.

**Q: I turned on `--strip-signature` but the signature is still there. Why?**
The cleanup only recognizes common signature patterns (things like "Best regards," or "Sent from my iPhone"). If someone's sign-off doesn't match one of those patterns, it won't be caught. This is a known limitation, not a bug, let your admin know the specific wording if you'd like it added to the recognized list.

**Q: Will cleanup options ever remove something I actually wanted to keep?**
It is much less likely in the default conservative mode, which skips anything it is unsure about, but no pattern-based cleanup is perfect. Check `body_cleaning` in the file (Section 6) to see exactly what was removed, open the `.raw.txt` copy when one exists, or don't use the cleanup flags for that run and keep the full original text.

**Q: Do cleanup options change anything in Outlook itself?**
No. They only affect the markdown copy this tool creates. Your original email in Outlook is never modified.

---

## 8. Getting Help

If a command doesn't work as expected, or you're not sure which flags to use for a specific pull, contact your admin with:
- The exact command you ran
- The full text of what printed in the command window
- What you expected to see versus what happened
