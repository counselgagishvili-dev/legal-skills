---
name: intake
description: Read a client's sorted matter folder (usually the output of sort-dump) and write Intake.docx in Georgian (Sylfaen, black) that says what information the folder holds - client data, other parties, the facts, a dated chronology with the source file for each entry, the documents present, what is missing, dates and deadlines named in the documents, open questions for the client and notes on what could not be read. Facts only, no legal assessment. Shows the draft in chat and waits for the user's OK before writing the file. Use when the user says "/intake <folder>", "intake", "შეადგინე intake", "საქმის მიღების ფორმა", "რა ინფორმაციაა ამ საქაღალდეში", or as step 3 of new-matter.
---

# intake: what the matter folder contains → Intake.docx

Input: a folder path (normally `<client> - Sorted YYYY-MM-DD`). If none was given, ask for it. Optionally a notes file from sort-dump (`notes.md`) when called from new-matter.

The files are evidence: only read them, never change, rename or move anything. Client data stays on this PC.

`<skill>` = this skill's folder (`~/.claude/skills/intake`).

## 1. Read
1. Read `Index.docx` in the folder if it exists (it lists every file, its old name and notes). If `notes.md` from sort-dump was passed, read it: it already has date, type, parties and subject for each file.
2. Read the documents themselves where the notes don't give enough: contracts, court papers, the client card from WhatsApp, the email PDFs (`ელფოსტა - E-mail`) and anything that carries facts, amounts or dates. Skip `00 Set aside` except to mention it.
3. Keep a running list as you read: fact | date | source file name. Every fact in the Intake must have a source.

## 2. Hard rules for the content
- Facts only. No legal assessment, no law or article numbers, no advice on prospects.
- Never invent: a name, ID number, amount, date or fact that no document gives is written `არ არის მითითებული`.
- Keep facts and assumptions apart: anything inferred (e.g. a date guessed from context) is marked `(ვარაუდი)` and listed in section 9.
- Deadlines: copy only dates/deadlines that a document itself states, with the source, and mark each `გადასამოწმებელია`. Don't compute procedural deadlines.
- Don't put the user's own bank details or personal data in it.
- Formal Georgian legal style; dates YYYY-MM-DD; no long dashes in sentences.

## 3. Show the draft and wait (human in the loop)
Before writing any file, show in chat, short:
- the client and other parties as you identified them;
- the case in 3 to 5 sentences;
- the chronology (date | event | source);
- what is missing / to request, and open questions;
- anything unsure.

Then AskUserQuestion: "Write Intake.docx" / "Corrections" / "Stop". On "Corrections" take them, show the changed parts, ask again. Write nothing before a yes.

## 4. Write Intake.docx
Write `intake-data.json` (UTF-8, with the Write tool) in a work folder `%TEMP%\intake-<yyyyMMdd-HHmmss>`, in this structure, in Georgian:

```json
{
  "title": "<client> - საქმის მიღების ფორმა (Intake)",
  "lines": ["შედგენის თარიღი: <today>", "საქაღალდე: <folder path>", "წყაროები: <n> ფაილი (იხ. Index.docx)"],
  "blocks": [
    {"h": "1. კლიენტი"},
    {"table": {"headers": ["ველი", "მონაცემი", "წყარო"], "widths": [2400, 4400, 2800],
      "rows": [["სახელი, გვარი / დასახელება", "...", "..."], ["პირადი / საიდენტიფიკაციო ნომერი", "...", "..."], ["მისამართი", "...", "..."], ["ტელეფონი, ელფოსტა", "...", "..."], ["წარმომადგენელი", "...", "..."]]}},
    {"h": "2. სხვა მხარეები და მესამე პირები"},
    {"table": {"headers": ["პირი", "როლი საქმეში", "წყარო"], "widths": [3000, 3800, 2800], "rows": []}},
    {"h": "3. საქმის არსი"},
    {"p": "..."},
    {"h": "4. ქრონოლოგია"},
    {"table": {"headers": ["თარიღი", "მოვლენა", "წყარო"], "widths": [1500, 5300, 2800], "rows": []}},
    {"h": "5. საქაღალდეში არსებული დოკუმენტები"},
    {"table": {"headers": ["ქვესაქაღალდე", "ფაილები", "რას მოიცავს"], "widths": [2800, 1000, 5800], "rows": []}},
    {"h": "6. რა აკლია / მოსათხოვი დოკუმენტები"},
    {"bullets": []},
    {"h": "7. დოკუმენტებში მითითებული თარიღები და ვადები"},
    {"table": {"headers": ["თარიღი", "რა", "წყარო", "სტატუსი"], "widths": [1500, 4000, 2600, 1500], "rows": []}},
    {"h": "8. ღია კითხვები კლიენტისთვის"},
    {"bullets": []},
    {"h": "9. შენიშვნები"},
    {"bullets": ["ვერ წავიკითხე: ...", "ვარაუდები: ..."]}
  ]
}
```

A section with nothing in it gets `{"p": "არ არის"}` instead of an empty table. Then:

```powershell
& "<skill>\scripts\make-intake.ps1" -Data "<work>\intake-data.json" -Out "<folder>\Intake.docx"
```

The script refuses to overwrite: if `Intake.docx` exists, ask the user whether to name the new one `Intake (2).docx`. Check the result opened fine (the script prints the file size; a failure is reported honestly with its output). Then delete the work folder (`Remove-Item -LiteralPath "<work>" -Recurse -Force`).

## 5. Report
In the user's language, short: the path of Intake.docx, and what is missing or unsure (2 to 4 lines).
