---
name: sort-dump
description: Sort a client's messy folder of documents (a "dump") into a clean, renamed copy. Reads every file itself - PDFs, scans, phone photos, Word, Excel, e-mails (.msg/.eml), Georgian or English, files with no real name or no extension - then copies them into a new sibling folder "<client> - Sorted <date>" with a few subject folders plus "00 Set aside" (duplicates, old versions, documents not about the client, each with a reason), renames each file "date - document type in Georgian - in English - other party", writes Index.docx (Sylfaen, black) listing every file's new and old name, never touches the originals, and at the end asks whether to delete the old folder. Use whenever the user says /sort-dump <folder>, "sort this folder", "დაალაგე ეს საქაღალდე", "organise the client's documents", "sort the dump", or hands over a folder of a client's files to be put in order.
---

# sort-dump — sort a client's document dump

Input: a folder path. If none was given, ask for it. Resolve it to an absolute path and check it exists.

The originals are evidence. Nothing in this skill writes to, renames, moves or opens for editing anything inside the source folder: the scripts copy each file into a private work folder first, and all reading (Word, Excel, Outlook, image conversion) happens on those copies. Keep it that way if you improvise: never point Word/Excel/any tool that might save at an original.

`<skill>` below means this skill's folder (`~/.claude/skills/sort-dump`).

## 1. Inventory

```powershell
$work = Join-Path $env:TEMP ("sort-dump\" + (Get-Date -Format 'yyyyMMdd-HHmmss')); New-Item -ItemType Directory -Force $work | Out-Null; $work
& "<skill>\scripts\inventory.ps1" -Source "<folder>" -Work $work
```

It lists every file (subfolders too), detects the real type from the bytes, not the name (so `IMG_0034`, `scan`, `document(3)` and files with no extension are identified), hashes each one, flags exact duplicates (`duplicateOf`), unpacks `.zip` archives into extra entries, and writes `inventory.json`. Each entry says how to read it (`howToRead`):

- **PDF and images** (scans, phone photos): Read the `staged` copy. For long PDFs read pages `1-5` first and more if the date, the parties or the document type isn't clear yet. Read photos at full size; Georgian handwriting and stamps need it. Turn a sideways photo in your head, not on disk.
- **TIFF / HEIC / AVIF**: try Read on the staged file; if that fails, `& "<skill>\scripts\convert-image.ps1" -In <staged> -Out "$work\staged\<id>-view.jpg"` and read the JPEG. If HEIC still fails, Windows lacks the HEIF codec: treat it as unreadable.
- **Word, Excel, PowerPoint, RTF, .msg, .eml, HTML**: read the extracted text in `text\<id>.txt`. If it came out empty or garbled (e.g. a Word file that is really a pasted scan), say so and look at what else identifies it.
- **Exact duplicates**: no need to read; they go to Set aside.
- `problem` set, or "Cannot be read automatically" (audio, video, rar/7z, encrypted files, `ppt`): don't guess the contents. They still get copied and indexed, under a name built from what you can tell (`უცნობი - Unknown`, `აუდიოჩანაწერი - Audio recording`), with the reason in the note, and you mention them at the end.

Read every file, one by one. As you go, append one line per file to `$work\notes.md` (id | document date | type ka | type en | other party | who the parties are | subject | version clues such as "draft", "unsigned", "v2", a later date of the same document). With dozens of files this note is what keeps the later decisions accurate; don't rely on memory.

## 2. Decide

**The client.** Usually the person or company that appears across most documents, or the one the user named; the folder's name often says. If after reading you're not sure who the client is, ask the user (one question) before going on.

**Subject folders.** Pick 3–7 that fit what's actually there, numbered and in Georgian with English after a dash, e.g. `01 ხელშეკრულებები - Contracts`, `02 სასამართლო - Court`, `03 მიმოწერა - Correspondence`, `04 პირადი დოკუმენტები - Personal documents`, `05 გადახდები - Payments`. Group by what a lawyer would look for in this case, not by file type. Don't make a folder for one file if it fits elsewhere. Plus:

**`00 Set aside`** for:
- exact duplicates (keep the copy with the better name or the original-format one; the other is set aside: "duplicate of <new name of the kept one>");
- the same document in two forms where one is clearly worse (a blurry photo of a page that is also there as a clean PDF scan): "another, worse copy of <new name>";
- old versions: a draft or unsigned version when the signed or later version is there, an earlier "v1" of something that has a "v2": "older version of <new name>";
- documents not about the client: someone else's contract, invoice, ID, a template or form unrelated to the matter: "not about the client: <whose it is / what it is>".

Be careful with the last one: a document about another person can still be part of the client's case (the opposing party's contract, a co-owner's ID, a related company's extract). Set it aside only when you see no link to the client or the matter. If you're unsure, keep it in a subject folder and say so in the note.

**Names.** `<date> - <type in Georgian> - <type in English> - <other party>`:
- **date** = the document's own date (signing, issue, decision, letter or e-mail date) as `YYYY-MM-DD`; `YYYY-MM` or `YYYY` if that's all it gives. Not the file's modified date or a photo's date, which only say when it was copied. With no date in the document, write `undated`.
- **type**: short and specific, e.g. `სესხის ხელშეკრულება - Loan agreement`, `სარჩელი - Statement of claim`, `პირადობის მოწმობა - ID card`, `ამონაწერი საჯარო რეესტრიდან - Public Registry extract`, `ელფოსტა - E-mail`, `ქვითარი - Receipt`.
- **other party** = from the client's side, who the document is with or from: the counterparty, court, agency, bank, employer, sender or recipient. Write it as it appears in the document (Georgian if the document is Georgian), short: `შპს ალფა`, `თბილისის საქალაქო სასამართლო`, `TBC Bank`. Leave the segment out when there's none (the client's own ID card, a photo of the client's property).
- Pages of one document photographed as separate files stay separate files (don't merge or edit them): add `- გვ. 1`, `- გვ. 2` at the end.
- Don't put the extension in the name; the script adds the right one (a JPEG with no extension becomes `.jpg`).

## 3. Copy

Write `$work\plan.json` with every non-system id from the inventory, exactly once (the script refuses an incomplete plan before copying anything). `note` holds the set-aside reason, or anything worth knowing (unclear date, unreadable, "contents unpacked" for a .zip, "pages 1–3 photographed separately"); empty otherwise.

```json
[
  {"id": "001", "folder": "01 ხელშეკრულებები - Contracts", "name": "2024-03-15 - სესხის ხელშეკრულება - Loan agreement - შპს ალფა", "note": ""},
  {"id": "002", "folder": "00 Set aside", "name": "2024-03-15 - სესხის ხელშეკრულება - Loan agreement - შპს ალფა", "note": "Duplicate of 2024-03-15 - სესხის ხელშეკრულება - Loan agreement - შპს ალფა.pdf"}
]
```

Write the file with the Write tool (UTF-8). The destination is a new folder next to the source, `<client> - Sorted <today as YYYY-MM-DD>`:

```powershell
$dest = Join-Path (Split-Path "<folder>" -Parent) "<client> - Sorted $(Get-Date -Format 'yyyy-MM-dd')"
& "<skill>\scripts\copy-files.ps1" -Work $work -Plan "$work\plan.json" -Dest $dest
```

If a folder of that name already exists, don't touch it: add ` (2)` to the new one. The script copies (never moves), checks each copy's hash against the original, and writes `copied.json` with the final names. If it rejects the plan, fix the plan and rerun.

## 4. Index.docx

Build `$work\index-data.json` from `copied.json` and run `make-index.ps1`. Everything in it comes out Sylfaen and black.

```json
{
  "title": "<client> — დოკუმენტების ინდექსი / Index of documents",
  "lines": ["წყარო / Source: <original folder path>", "დალაგდა / Sorted: <today>", "ფაილები / Files: <n> (გადადებული / set aside: <m>)"],
  "headers": ["№", "ახალი სახელი / New name", "ძველი სახელი / Old name", "შენიშვნა / Note"],
  "widths": [600, 6200, 4600, 3700],
  "rows": [["01 ხელშეკრულებები - Contracts"], ["1", "<newName>", "<oldName>", "<note>"]]
}
```

Group rows under a one-cell heading row per folder, in folder order, `00 Set aside` last; number the files 1, 2, 3… straight through. Old name is the path as it was inside the dump (with subfolders, and `archive.zip > inner file` for unpacked files). If there were system files (Thumbs.db, desktop.ini), add a line saying they weren't copied.

```powershell
& "<skill>\scripts\make-index.ps1" -Data "$work\index-data.json" -Out "$dest\Index.docx"
```

## 5. Report, then ask about the old folder

Run the check, then tell the user plainly:

```powershell
& "<skill>\scripts\verify.ps1" -Source "<folder>" -Work $work -Dest $dest
```

- where the sorted folder is, and each subject folder with its file count;
- everything set aside, with the reason;
- anything you couldn't read or are unsure about (dates guessed from context, the client's identity, a document kept although it may not be about the client).

Last, ask with AskUserQuestion whether to delete the old folder `<folder>`: options "Keep it" and "Move it to the Recycle Bin". Only if the user picks the Recycle Bin, and only if `verify.ps1` printed OK (run it again right before; if files were added since, say so and don't delete):

```powershell
Add-Type -AssemblyName Microsoft.VisualBasic
[Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory("<folder>", 'OnlyErrorDialogs', 'SendToRecycleBin')
```

Say what was done: moved to the Recycle Bin (restorable from there), or kept.

Either way, once the question is answered, delete the work folder (`Remove-Item -LiteralPath $work -Recurse -Force`): it holds copies of the client's documents and shouldn't linger in Temp. (Not before: `verify.ps1` needs it.)
