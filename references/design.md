# Report design and visual checklist

Source: the `nocoly-brand-design` skill. Brand route: Nocoly (English-language material for
Nocoly Sdn. Bhd.), so only `references/brands/nocoly.md` applies, never the Mingdao file. Material
route: Word / DOCX document with a PDF export, so `references/common/document-heading-numbering.md`
governs headings; the A4 page system, cover, table style and PDF acceptance are taken from
`references/materials/whitepaper/layouts.md`, the closest A4 document rules in that skill.

The values are coded in `scripts/rts_brand.py`; layout in `scripts/rts_docx.py`.

## Page sequence

1. Page 1: Cover (no page number).
2. Page 2, one full page: Man-day Summary (figures, usage bar, Man-day Statement as Heading 3),
   then Session Summary (outcome figures, by-person table, written summary, attendees). Nothing
   else. The build renders once, measures the free space under the page-2 content, and renders
   again with that space shared between four gaps (`PAGE2_FILL_WEIGHTS`: bar 15 %, statement
   25 %, between the sections 35 %, before the narrative 25 %), leaving an 8 mm band above the
   bottom margin. On overflow it first drops the by-person table and keeps 4 statement rows.
3. Page 3 onwards: Session Record (Heading 2) with Person Enquiries, Follow-up Actions (only when
   an item is not Solved) and Next Steps (only when given) as Heading 3 sub-sections. Person
   Enquiries is one table: a header row, a group row per person, Question n / Answer n row pairs
   numbered from 1 for each person.
4. Sign-off (Heading 2), after the Session Record.

## Rules applied

| Element | Rule in this report | Brand source |
|---|---|---|
| Page | A4 portrait, 18 mm margins, footer 8 mm from the bottom edge | whitepaper layouts 3.2 |
| Cover colour | Ink blue `#082C5E`, full bleed. Confirmed by the user on 2026-12-04; not asked again per report | generation-checklist 5, design-foundation 1.1 |
| Cover content | One visual centre (title, at one third of the page height); end-user company as subtitle; facts at the foot on the bottom margin; no running footer or page number | whitepaper layouts 4.1 |
| Cover text | Title 36 pt Bold, subtitle 15 pt, facts 10 pt; white (13.71:1) for title, subtitle and values; labels `#9CABBF` = white at 60 % over ink blue (5.85:1) | whitepaper layouts 5.1, design-foundation 1.1 opacity table |
| Logo | Official reversed `nocoly_dark.png` on the ink-blue cover, 29.6 mm wide (the 1/6 end of the band), top left on the margins; not repeated on inner pages | logo.md 2, whitepaper layouts 9 |
| Headings | Native Heading 1 (cover title), Heading 2 (sections), Heading 3 (parts of the Session Record); no heading numbers | document-heading-numbering 1-2 |
| Item labels | "Question 1" / "Answer 1", restarting for each person, in a 26 mm label column (fits "Question 10" bold); follow-ups refer to "Person n / Question n". Item labels, not heading numbers | document-heading-numbering (scope) |
| Sign-off | Party, company, 20 mm signing space over a 0.75 pt line; Name, Designation, Date without lines. Technical is always Nocoly Sdn. Bhd. | user decision, 2026-12-04 |
| Font | Inter static faces ("Inter" or "Inter 18pt"); Chinese characters fall to Noto Sans CJK SC; embedded in DOCX and PDF | nocoly.md 3.1, 3.5 |
| Weights | Regular 400 body; Medium 500 questions, figures and status; Bold 700 headings, item labels, person names | nocoly.md 3.3 |
| Sizes (inner pages) | 20 pt man-day figures; 12 pt sections; 10 pt body, tables, person rows; 7.5 pt labels, captions, table headers, footer. Four sizes, floor 0.7 x 10 pt | design-foundation 1.2 |
| Dominant colour | Ink blue for headings, item labels, person names and figures; no other brand colour as text | design-foundation 1.1 (one dominant colour per page) |
| Text colours | Body `#151A21`; labels and captions `#4E535C` (7.9:1). `#767A80` is not used for text: 4.3:1 fails small text | design-foundation 1.1.1 |
| Brand blue | Not used for text: `#1677FF` on white is 4.10:1, short labels only | design-foundation 1.1 |
| Tables | Full content width, header fill cloud grey `#E0E5EC`, 0.5 pt `#D6DBE2` rule under each enquiry pair, no vertical lines, header row repeats after a page break | whitepaper layouts 7 |
| Status | Text label only; no green / amber / red | design-foundation 1.1 (functional colours) |
| Decoration | None: no icons, colour blocks, card backgrounds, shadows or gradients. Grouping comes from spacing and weight | design-foundation 0.1, 2 |
| Empty facts | Left out (contract / PO reference, remote channel, attendees, summary, next steps), never printed blank | whitepaper layouts 4.1 |
| Dates | One format everywhere, dd MMMM yyyy: 04 December 2026 (cover, follow-up due dates, statement, free text). File names keep ISO dates for sorting | user decision, 2026-12-04 |
| Marking | "PRIVATE AND CONFIDENTIAL" at the top right of every page: on the cover on the logo line (10 pt Medium white), on inner pages as the running header (7.5 pt Medium ink blue, 7 mm from the top); DOCX category property. Small, never a second visual centre | user decision 2026-12-04; whitepaper layouts 3.2, 4.1, 9 |
| Page 2 figures | 28 pt Medium ink blue (core numbers, 2.8 x base); two rows: man-days and session outcome | design-foundation 1.2 |
| Usage bar | 100 % stacked bar of purchased man-days, 4.2 mm high, brand blue ramp: used brand-900 `#082C5E`, this session brand-500 `#1677FF`, remaining brand-100 `#CADFFD`; legend with "■" swatches and whole percentages that add up to 100 | design-foundation 1.1.2 (data visualisation exception) |
| Man-day Statement | Date, Entry, Man-day (+/−), Balance; numbers right-aligned; this report's row in Medium; at most 6 rows (4 when compact) with "Balance brought forward" | whitepaper layouts 7 |

Space above a heading is always larger than below it (Heading 2: 24 / 9 pt, Heading 3: 18 / 6 pt).

## Pagination built into the generator

- The cover is followed by a page break: Man-day Summary always opens page 2.
- Session Record always opens a new page, so page 2 holds only the man-days and the summary.
- A person's group row stays with that person's first question; a question and its answer never
  separate; the table header repeats after a page break.
- Headings keep with the next block; a section heading never ends a page.
- The Sign-off heading and all five sign-off rows stay on one page; a Next Steps list stays
  together.
- An answer longer than about 1,500 characters may break across pages rather than leave a gap.

## Visual checklist (Step 7: every page image)

Cover
1. Ink blue reaches every edge of the page; logo is the reversed (white) version, top left.
2. Title on two lines ("Remote Technical / Support Report"), end-user company below it.
3. Facts at the foot, aligned in two columns, none empty; no page number on the cover.

Inner pages
4. Nothing clipped, overlapping or outside the margins; no blank page; no black boxes.
5. Page 2 holds only Man-day Summary and Session Summary and reaches the bottom of the page with
   even gaps. Purchased − Used − Current Session equals Remaining, equals the last Balance in the
   statement; the bar's three parts match the legend; the caption sits on one line where it can.
6. Session Record opens page 3. Each person's row is followed by Question 1 / Answer 1...,
   numbered from 1 again for each person; each question sits on the same page as its answer;
   every answer has a status; escalations show the ticket.
7. Every item that is not Solved appears in Follow-up Actions as Person n / Question n with an
   owner and a due date or TBC.
8. No heading alone at the bottom of a page.
9. Sign-off: Partner, Technical (Nocoly Sdn. Bhd.), End-User side by side on one page; a line
   only under the signing space; pre-filled names only where known; Date left blank.
10. "PRIVATE AND CONFIDENTIAL" at the top right of every page, cover included. Footer on every
    inner page: report number left, "Page x of y" right (the cover counts as page 1).
11. Ink blue is the only accent colour on inner pages; no added lines, icons or fills.
12. Text matches the session file: names, numbers, statuses, dates.

The automated checks in `scripts/rts_qa.py` already cover A4 size, cover colour at five points,
footer numbering, fonts (Inter or Noto only, all embedded), expected text, Man-day Summary opening
page 2, page 2 at least 85 % filled, Session Record opening page 3, "PRIVATE AND CONFIDENTIAL" in
the top band of every page, the sign-off staying on one page and a page ending in a section
heading. They do not replace looking at the pages.

## Changing the design

1. If the change touches a brand rule (colour, type, logo, spacing system), check it against the
   `nocoly-brand-design` skill first; brand rules are changed there, not here. A new cover colour
   needs the matching logo version (standard on white / cloud grey, reversed on ink blue / brand
   blue) and text colours from design-foundation 1.1.
2. Change `scripts/rts_brand.py` (values) or `scripts/rts_docx.py` (layout), and update the tables
   above.
3. Rebuild `examples/sample-session.json` into a scratch root (`--root`), run the visual
   checklist, and replace the files in `examples/`.
