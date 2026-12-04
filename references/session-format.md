# Session file format

One JSON file per report, UTF-8. `rts.py preview` validates it; `rts.py build` stamps
`report_no` into it and keeps a copy beside the report. Full example:
`examples/sample-session.json`.

```json
{
  "code": "ACME",
  "report_no": null,
  "session": {
    "date": "2026-12-04",
    "start": "14:00",
    "end": "17:15",
    "break_minutes": 0,
    "channel": "Microsoft Teams",
    "attendees": ["Tan Mei Ling (Acme)", "Ahmad Faiz (Nocoly)"],
    "summary": "Two or three sentences."
  },
  "persons": [
    {
      "name": "Tan Mei Ling",
      "role": "HR Executive",
      "company": "Acme Manufacturing",
      "enquiries": [
        {"question": "...", "answer": "...", "status": "solved"},
        {"question": "...", "answer": "...", "status": "escalated", "ticket": "MD-58213",
         "follow_up": {"action": "...", "owner": "Ahmad Faiz (Nocoly)", "due": "2026-12-18"}}
      ]
    }
  ],
  "next_steps": ["..."],
  "signers": {
    "partner": {"name": "Lim Wei Jie", "designation": "Project Manager"},
    "technical": {"name": "Ahmad Faiz", "designation": "Solutions Engineer"},
    "end_user": {"name": "", "designation": ""}
  }
}
```

## Fields

| Field | Required | Rule |
|---|---|---|
| `code` | yes | The contract's ledger code. |
| `report_no` | no | Leave `null` for a new report; the build fills it. Set it to rebuild an existing report. |
| `session.date` | yes | `YYYY-MM-DD`. |
| `session.start`, `session.end` | yes | 24-hour `HH:MM`, same day, end after start. |
| `session.break_minutes` | no | Minutes deducted from the session time. |
| `session.channel` | no | Teams, Zoom, Google Meet, AnyDesk, phone... Shown on the cover. |
| `session.attendees` | no | List of "Name (Company)". Shown under Session Summary. |
| `session.summary` | no | Text; a line break starts a new paragraph. Adds the Session Summary section. |
| `persons[]` | yes, 1 or more | In the order the persons spoke. |
| `persons[].name` | yes | Full name as the person gives it. |
| `persons[].role`, `.company` | no | Printed after the name in the person heading. |
| `persons[].enquiries[]` | yes, 1 or more | One object per question, in the order asked. Numbering is computed per person: never write numbers in the text. |
| `.question`, `.answer` | yes | Text or a list of paragraphs. |
| `.status` | yes | `solved`, `partially_solved`, `pending` (Pending follow-up) or `escalated`. |
| `.ticket` | for escalated | Ticket or case number; a warning is shown when missing. |
| `.follow_up` | unless solved | `action` and `owner` required; `due` as `YYYY-MM-DD`, printed as TBC when missing. |
| `next_steps` | no | List of short sentences; adds the Next Steps section. |
| `signers.partner`, `.technical`, `.end_user` | no | `name`, `designation`. A key that is present with empty values prints blank lines; a missing key falls back to the ledger's last signers (partner, end-user) or the settings (technical). |

Companies for the cover and sign-off come from the ledger (`end_user`, `partner`); the Technical
party is always Nocoly Sdn. Bhd. None of them come from the session file. The contract / PO
reference comes from the ledger's purchases; with no reference the cover omits it.

Questions are numbered from the order of `enquiries` inside each person: the first is Question 1
/ Answer 1, and the next person starts again at Question 1.
Session files from before this format may still hold `hap_environment`: it is ignored.
