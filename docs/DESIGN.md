# Design brief

**Purpose:** show how the week went and which orders need a person today.
**Reader:** an operations manager, on a phone for the email and in Excel for the detail.
**Direction:** a printed stock ledger. White sheet, hairline rules, dense rows, no cards or icons.
**Order:** one-sentence answer, then the KPI table, then the action list, then data quality.
**Type:** Calibri for both outputs. It ships with Excel, and its figures line up in columns.
Email fallbacks are Carlito, then Arial. Sizes: 20 title, 14 section, 11 to 16 body.
**Color:** blue-grey neutrals plus one accent, deep harbor blue, for headings and this week's bars.
Grey marks the previous week. Red (high) and amber (medium) mark problems, always with a word.
**Spacing:** 4 px base: 8 inside rows, 24 to 32 between sections. Numbers align right.
**Source of truth:** `src/ops_reporter/theme.py` defines every color and font.
