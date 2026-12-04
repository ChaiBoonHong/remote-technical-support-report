---
name: remote-technical-support-report
description: 'Create the Nocoly Remote Technical Support Report after a remote support session for a HAP customer: a branded Word .docx plus a PDF for signing, with the man-day balance (Purchased, Used, Current Session, Remaining) carried in a per-contract ledger, each person''s enquiries as Question 1 / Answer 1, Question 2 / Answer 2... (numbered again for every person) marked Solved / Partially solved / Pending follow-up / Escalated, a follow-up actions table, and sign-off blocks for Partner, Technical (Nocoly Sdn. Bhd.) and End-User. Use when the user asks for a support report, remote or technical support session report, man-day report or RTS report, wants to record a support session, top up purchased man-days, or check a customer''s remaining man-days. Design follows the nocoly-brand-design skill.'
---

# Remote Technical Support Report (Nocoly)

One deliverable per remote support session: an A4 Nocoly-branded report as an editable Word file
plus a PDF for signing, saved in the customer's folder, with the contract's man-day ledger updated.

The report holds, page by page:

1. **Page 1, Cover** (ink blue, full page): Nocoly logo, "PRIVATE AND CONFIDENTIAL" at the top
   right, title, the end-user company, and at the foot the report number, session date and time,
   remote channel, partner, contract / PO reference and "Prepared by". A fact with no value is
   left out, never printed empty.
2. **Page 2, one full page**:
   - **Man-day Summary**: Purchased, Used, Current Session, Remaining (28 pt), a usage bar, and
     the **Man-day Statement** (every purchase and report on the contract with the running
     balance, ending at Remaining; older rows fold into "Balance brought forward").
   - **Session Summary**: Persons, Enquiries, Solved, Follow-ups (28 pt), a by-person table (up
     to 5 persons), then the written summary and attendees when given.
   - The build renders twice: it measures the free space under page 2 and spreads it between
     the blocks, so the page always reaches the bottom. If page 2 would overflow, it drops the
     by-person table and shortens the statement before filling.
3. **Page 3 onwards, Session Record**:
   - **Person Enquiries**: one table, a row per person, then that person's Question 1 /
     Answer 1, Question 2 / Answer 2... Numbering starts again at Question 1 for each person.
     Every answer has a status.
   - **Follow-up Actions** for anything not solved, referenced as Person n / Question n.
   - **Next Steps** (optional).
4. **Sign-off** for Partner, Technical and End-User: a signature line, then name, designation
   and date (no lines under these). The Technical party is always **Nocoly Sdn. Bhd.**

Every page shows "PRIVATE AND CONFIDENTIAL" at the top right (on the cover beside the logo, on
inner pages in the header). Inner pages carry the footer "<report no> · Remote Technical Support
Report" and "Page x of y".

Scripts live in `scripts/`; run them as `python <skill>/scripts/rts.py ...`.

## 0. Design authority: nocoly-brand-design

- Invoke the `nocoly-brand-design` skill once per session before the first build. Route it as:
  Nocoly brand (English), Word / DOCX document with a PDF export. Its rules decide every visual
  question about this report.
- `scripts/rts_brand.py` holds the values taken from it (colours, Inter, type scale, A4 page,
  table style, cover, logo size) and `references/design.md` maps each one to its source rule. The
  logo is read from the brand skill's `assets/common/logos/png/nocoly_dark.png` (official reversed
  version, for the ink-blue cover) at build time: never copy, redraw or recolour it.
- The cover colour was confirmed by the user as ink blue `#082C5E` (brand rule: confirm the cover
  colour once). Do not ask again for each report; change it only when the user asks, in
  `COVER_BG` in `rts_brand.py`, with the matching logo version and text colours.
- If the brand skill and `rts_brand.py` disagree, the brand skill wins: update `rts_brand.py` and
  `references/design.md`, rebuild `examples/sample-session.json`, and repeat the visual check.
- Never add decoration (icons, colour blocks, extra borders, shadows). Status stays a text label:
  no green / amber / red, because the brand does not use functional colours by default.

## 1. First run on a PC: check, then help install what is missing

Do this on first use, and whenever a command reports a missing package, font, logo or PDF engine.
The user may have installed the skill without any of its requirements; get them working instead of
stopping.

1. **Python.** Run `python --version` (or `python3 --version`). If it is missing or older than 3.10,
   tell the user and offer to install it: Windows `winget install -e --id Python.Python.3.12`,
   macOS `brew install python@3.12`, Linux `sudo apt install -y python3 python3-pip`. Run it only
   after they agree, then open a new shell.
2. **Check.** `python scripts/rts.py doctor` lists each requirement as OK or MISSING, with the fix.
   It installs nothing.
3. **Ask once, then install.** If anything is missing, tell the user in one message what is
   missing and what you will install, and ask once. With their OK run
   `python scripts/rts.py setup`. For the current user only, with no admin rights, it installs:
   - the Python packages `python-docx`, `pymupdf`, `fonttools`, `lxml` (pip);
   - the Inter fonts bundled in `assets/fonts/inter` (SIL OFL 1.1, checksums in `SOURCE.json`;
     an existing different version is never overwritten);
   - the `nocoly-brand-design` skill (git clone of github.com/mingdaocom/mingdao-brand-skill),
     linked into Claude Code and Antigravity. It supplies the logo and the design rules.
4. **System programs** that setup does not install: a PDF engine (LibreOffice, or Word) and Git.
   Give the command `doctor` prints (Windows: `winget install -e --id TheDocumentFoundation.LibreOffice`)
   and run it only after the user agrees. If the installer asks to accept a licence or approve an
   admin prompt, the user does that themselves.
5. Run `doctor` again and continue when it says **Ready**.

Then:

- `python scripts/rts.py root` prints the reports folder: `<OneDrive for Business>\Remote Support
  Reports` by default. Override with `--root <folder>` or the `RTS_REPORTS_ROOT` variable.
- Default Technical signer: ask the user once for their name and designation, then
  `rts.py settings --technical-name "..." --technical-designation "..."`.

## 2. Workflow

### Step 1: Contract

Run `rts.py list`. Use the customer's code if it exists (`rts.py show --code X` shows balances,
the last signers and the next report number). For a new customer ask for: end-user company,
partner company, purchased man-days and purchase date, contract / PO reference (optional: when
there is none, omit `--ref` and the cover leaves the line out), man-days already used before this
ledger (opening used, usually 0), and a short code (2-20 of A-Z, 0-9, hyphen).

```
python scripts/rts.py init --code ACME --end-user "Acme Manufacturing Sdn. Bhd." --partner "Northwind Solutions Sdn. Bhd." --purchased 10 --ref PO-2026-0153 --purchase-date 2026-10-01 --opening-used 0
python scripts/rts.py topup --code ACME --man-days 5 --ref PO-2026-0201 --date 2026-12-15
```

### Step 2: Session facts

Ask in one message: date (default today), start and end time (24-hour), break minutes if any,
remote channel. Optional, offered in the same message: attendees and a two-sentence summary.
Empty optional fields are left out of the report, not printed blank.

### Step 3: Person enquiries

1. Ask: **"How many persons made enquiries in this session?"**
2. Take each person in turn: name, then role and company (optional).
3. For that person, collect each question one at a time:
   - the question as they asked it;
   - the answer or solution given;
   - the status: Solved, Partially solved, Pending follow-up, or Escalated (ask the ticket
     number). Use AskUserQuestion for this choice when it is available.
   - for any status except Solved: the follow-up action, its owner, and a due date (or TBC).

   A person can ask more than one question: after each one ask "Any other question from
   <name>?" before moving to the next person.
4. Numbering is automatic and starts again for each person: Person 1 has Question 1 / Answer 1,
   Question 2 / Answer 2; Person 2 starts again at Question 1. There is no limit of six.
   Follow-up actions refer to "Person n, Question n".

**Paste to pre-fill.** If the user pastes notes, a chat log or a meeting transcript (or shares
screenshots), draft persons, questions, solutions and statuses from it, show the draft as a
numbered list, and ask only for what is missing or unclear. Never mark an item Solved unless the
source says so. Keep business content only; leave out small talk and unrelated personal details.

**Writing rules.** Question: the asker's own terms, one or two sentences. Answer: what was done or
advised, past tense, concrete (field, workflow, role, setting), no promises. Never invent steps,
figures, ticket numbers, owners or dates: ask. Write in English. Dates in free text (summary,
answers, next steps) use the report's format, dd MMMM yyyy: 04 December 2026. The session file
itself takes ISO dates (2026-12-04); the report prints them as dd MMMM yyyy.

### Step 4: Signers

Partner and End-User: offer the last signers from `rts.py show`; the user confirms, changes or
leaves them blank for handwriting. Technical: the default from settings. Date lines are always
left blank for signing.

### Step 5: Preview

Write the session file in the scratchpad (format: `references/session-format.md`), then run
`rts.py preview <file>`. Fix any errors it lists. Show the user a short summary: report number,
the four man-day figures, each enquiry with its status, the follow-ups and every WARNING line.
Continue unless the user corrects something; on an OVERRUN warning, wait for the user to confirm.

### Step 6: Build

```
python scripts/rts.py build <session.json> --qa-dir <scratchpad>/rts-qa
```

The build stamps the report number into the session file (rebuilding the same file updates the
same report), writes `RTS-<CODE>-<NNN>_<date>.docx` (Inter embedded) and `.pdf` into
`<root>\<CODE>\`, copies the session file beside them, updates the ledger and the signer defaults,
then runs the automated PDF checks and renders one PNG per page.

### Step 7: Visual check (required)

The brand skill requires every PDF page to be checked before the user sees it. Read every page
image and apply the checklist in `references/design.md`. On any failure, fix the cause (content
or generator), rebuild, and check all pages again. Never hand over a PDF that failed a check or
any `QA PROBLEM` line.

### Step 8: Deliver

Give the DOCX and PDF paths; send the PDF with SendUserFile when it is available. Repeat any
warnings (low balance, overrun, missing ticket) and the open follow-ups in one or two lines.
Do not publish the report or send it to anyone else: it holds customer data.

## 3. Corrections

- Change the session file in the customer folder (`RTS-<CODE>-<NNN>_<date>.json`) and rebuild
  it: the same number is updated and the ledger stays consistent.
- A report made by mistake: `rts.py void --code X --report RTS-X-004 --reason "..."`. It stops
  counting in Used, its number is never reused, and its files stay where they are.
- Wording-only fixes may be made in the DOCX, but then re-export the PDF; anything that touches
  times or man-days goes through the session file.
- Editing an older report prints LATER REPORTS: the later reports were signed with the old
  figures; tell the user.

## 4. Man-day rules

| Figure | Rule |
|---|---|
| Current Session | (end − start − break) ÷ 60 ÷ 8, rounded half-up to 2 decimals: 3.25 h = 0.41 |
| Used | opening used + every earlier report (lower number) that is not void |
| Purchased | every purchase dated on or before the session date |
| Remaining | Purchased − Used − Current Session; a negative value is printed and explained |

Warnings: LOW BALANCE (at or below 20 % of purchased, `--low-balance-ratio` in settings),
OVERRUN, NO PURCHASE, LATER REPORTS, Escalated without a ticket.

## 5. Commands

| Command | Does |
|---|---|
| `rts.py doctor` | check every requirement; installs nothing |
| `rts.py setup` | install the missing packages, fonts and brand skill for the current user |
| `rts.py root` | print the reports folder |
| `rts.py settings [--technical-name --technical-designation --low-balance-ratio]` | show or set defaults (the Technical company is fixed: Nocoly Sdn. Bhd.) |
| `rts.py init --code --end-user --partner --purchased --ref --purchase-date [--opening-used]` | new contract ledger |
| `rts.py topup --code --man-days --ref --date` | add purchased man-days |
| `rts.py list` / `rts.py show --code` | balances / one contract in detail |
| `rts.py preview <session.json>` | validate and show numbering and figures; writes nothing |
| `rts.py build <session.json> [--engine auto\|libreoffice\|word] [--qa-dir] [--no-embed-fonts]` | DOCX + PDF + ledger + QA |
| `rts.py qa <pdf> [--session]` | re-run the PDF checks |
| `rts.py void --code --report --reason` | withdraw a report |

All commands accept `--root` before the command name. `--allow-duplicate` lets two reports share
a date and time. The `word` engine drives whatever is registered as Word.Application, which is
WPS Office on some PCs; LibreOffice is the default.

## 6. Files

```
<root>\settings.json                      technical signer, company, low-balance ratio
<root>\<CODE>\ledger.json                 purchases, sessions, voided reports, last signers
<root>\<CODE>\RTS-<CODE>-<NNN>_<date>.docx / .pdf / .json
```

`examples/sample-session.json` is a complete session (3 persons, 5 enquiries, fictional data) and
`examples/RTS-ACME-002_2026-12-04.docx` / `.pdf` are its output, built on top of one earlier report.

## 7. Source and updates

- This folder is the public GitHub repository `ChaiBoonHong/remote-technical-support-report`,
  cloned at `~/.agents/skills/remote-technical-support-report`. Codex reads `~/.agents/skills`
  directly; Claude Code (`~/.claude/skills`) and Antigravity (`~/.gemini/config/skills`) reach
  it through junctions, so all three see an edit at once.
- The "Skill Repos Sync" task (`~/.claude/skill-sync/Sync-SkillRepos.ps1`) commits and pushes
  local edits and pulls changes from GitHub every 15 minutes.
- **Everything saved in this folder is published.** Never put customer data, real reports,
  ledgers, settings or session files here; they belong in the reports folder (`rts.py root`).
  Examples must stay fictional.
