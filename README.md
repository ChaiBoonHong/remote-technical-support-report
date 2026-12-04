# Remote Technical Support Report (Nocoly)

An agent skill that writes Nocoly's **Remote Technical Support Report** after a remote support
session for a HAP customer: an editable Word file plus a PDF for signing, with a man-day ledger
per contract. Works in Claude Code, Codex and Antigravity (anything that reads `SKILL.md` skills).

| Page | Content |
|---|---|
| 1 | Ink-blue cover: title, end-user, report number, session date and time, partner, contract / PO reference |
| 2 | Man-day Summary (purchased, used, this session, remaining, usage bar, man-day statement) and Session Summary (outcome figures, by person, notes) |
| 3+ | Session Record: each person's Question / Answer pairs with status, follow-up actions, next steps |
| Last | Sign-off: Partner, Technical (Nocoly Sdn. Bhd.), End-User |

"PRIVATE AND CONFIDENTIAL" appears at the top of every page. The design follows the
`nocoly-brand-design` skill.

## Sample report

A complete report built from [`examples/sample-session.json`](examples/sample-session.json):
3 persons, 5 enquiries, the contract's second report. All names and companies are fictional.

Download: [PDF](examples/RTS-ACME-002_2026-12-04.pdf) · [Word (.docx)](examples/RTS-ACME-002_2026-12-04.docx)

| Page 1: Cover | Page 2: Man-day Summary and Session Summary |
|---|---|
| ![Cover page of the sample report](examples/preview/page-1.png) | ![Page 2: man-day figures, usage bar, man-day statement, session outcome](examples/preview/page-2.png) |
| **Page 3: Session Record** | **Page 4: Follow-up Actions, Next Steps, Sign-off** |
| ![Page 3: person enquiries with questions, answers and status](examples/preview/page-3.png) | ![Page 4: follow-up actions, next steps and sign-off blocks](examples/preview/page-4.png) |

## Requirements

- Python 3.10+ with `python-docx`, `PyMuPDF`, `fontTools`, `lxml`
- Static Inter fonts installed (Regular, Medium, Bold)
- LibreOffice (default PDF engine) or Microsoft Word
- The `nocoly-brand-design` skill installed beside this one (the logo is read from it)

You don't have to set these up by hand. On first use the agent runs `python scripts/rts.py doctor`,
tells you what is missing, and with your OK runs `python scripts/rts.py setup`. For your user
account only, with no admin rights, that installs the Python packages, the Inter fonts bundled in
[`assets/fonts/inter`](assets/fonts/inter) (SIL Open Font License, see `OFL.txt`) and the
`nocoly-brand-design` skill. Python and LibreOffice are system programs: the agent shows the install
command (for example `winget install -e --id TheDocumentFoundation.LibreOffice`) and runs it only if
you agree.

```bash
python scripts/rts.py doctor   # what is missing; installs nothing
python scripts/rts.py setup    # install what it can for the current user
```

## Install

Clone once, then point each agent at the same folder so one update reaches all of them.

Windows (PowerShell):

```powershell
git clone https://github.com/ChaiBoonHong/remote-technical-support-report "$HOME\.agents\skills\remote-technical-support-report"
New-Item -ItemType Junction -Path "$HOME\.claude\skills\remote-technical-support-report" -Target "$HOME\.agents\skills\remote-technical-support-report"
New-Item -ItemType Junction -Path "$HOME\.gemini\config\skills\remote-technical-support-report" -Target "$HOME\.agents\skills\remote-technical-support-report"
```

macOS / Linux:

```bash
git clone https://github.com/ChaiBoonHong/remote-technical-support-report ~/.agents/skills/remote-technical-support-report
ln -s ~/.agents/skills/remote-technical-support-report ~/.claude/skills/remote-technical-support-report
ln -s ~/.agents/skills/remote-technical-support-report ~/.gemini/config/skills/remote-technical-support-report
```

| Agent | Reads skills from |
|---|---|
| Claude Code | `~/.claude/skills/` |
| Codex | `~/.agents/skills/` (no link needed) |
| Antigravity | `~/.gemini/config/skills/` |

## Updating

`git -C ~/.agents/skills/remote-technical-support-report pull` brings every agent up to date.
Schedule it to update automatically.

## Use

Ask your agent for a remote support report, for example "make the support report for today's
session with ACME". It asks how many persons made enquiries, collects each person's questions and
answers, previews the man-day figures, then builds the DOCX and PDF. See [SKILL.md](SKILL.md).

## Data

Reports, ledgers and session files are written to a separate reports folder, never to this
repository. Everything in `examples/` is fictional.
