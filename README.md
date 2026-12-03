[![GitHub release](https://img.shields.io/github/v/release/mesutakcan/Excel-VCF-Converter)](https://github.com/mesutakcan/Excel-VCF-Converter/releases)
[![GitHub downloads](https://img.shields.io/github/downloads/mesutakcan/Excel-VCF-Converter/total)](https://github.com/mesutakcan/Excel-VCF-Converter/releases)
[![License](https://img.shields.io/github/license/mesutakcan/Excel-VCF-Converter)](https://github.com/mesutakcan/Excel-VCF-Converter/blob/main/LICENSE)
[![GitHub issues](https://img.shields.io/github/issues/mesutakcan/Excel-VCF-Converter)](https://github.com/mesutakcan/Excel-VCF-Converter/issues)
[![GitHub stars](https://img.shields.io/github/stars/mesutakcan/Excel-VCF-Converter?style=social)](https://github.com/mesutakcan/Excel-VCF-Converter/stargazers)
[![GitHub forks](https://img.shields.io/github/forks/mesutakcan/Excel-VCF-Converter?style=social)](https://github.com/mesutakcan/Excel-VCF-Converter/forks)

[Türkçe](README.tr.md) | [English](README.md)

# Excel-VCF-Converter

Excel-VCF-Converter is a macro-enabled Microsoft Excel workbook for managing contacts in a worksheet and exchanging them as vCard (`.vcf`) or CSV files. It imports VCF contacts into the **Data** sheet and exports contacts as vCard 3.0 or CSV (Google Contacts, Outlook, Apple / iCloud).

![Excel-VCF-Converter](docs/excel-vcf-converter.png)

## What's New in v4.0

- Added **Export format** in Settings with five selectable targets: **vCard 3.0 (Standard)**, **Google Contacts (CSV)**, **Google Contacts (vCard 3.0)**, **Outlook (CSV)**, and **Apple / iCloud (vCard 3.0)**.
- **Google Contacts (CSV)** exports using the official Google Contacts import template columns (`Name Prefix`..`Labels`), dynamic multi-value slots (`Phone 1..N`, `E-mail 1..N`, `Address 1..N`, `Website 1..N`), `Custom Field 1..N`, and ` ::: `-separated `Labels`.
- **Google Contacts (vCard 3.0)** and **Apple / iCloud (vCard 3.0)** tailor `X-ABShowAs:COMPANY`, `EMAIL` parameters, and `itemN` / `X-ABLabel` properties for each platform; Google exports also warn when exceeding 3,000 contacts in a single file.
- **Outlook (CSV)** exports UTF-8 with BOM and Outlook-compatible columns, appending overflow values to `Notes`.

## What's New in v3.0

- Added **Find Similar Contacts**, a read-only analysis that groups likely duplicate contacts by shared phone numbers or email addresses and compatible names.
- Added four configurable similarity levels—**Exact**, **Safe**, **Normal**, and **Extended**—so strict matches can be handled automatically while ambiguous matches remain available for review.
- Added **Apply Merge** to combine confirmed automatic groups using a choice of keeping the main record, filling empty fields, or combining compatible values from every record.
- Added a **Merge** report for the proposed actions and a **MergeBackup** sheet that preserves every row removed by a merge, together with its merge context.
- Extended operation logging and Clear Data so merge analysis, backups, and logs are included in the workbook's contact-management workflow.

## Features

- Import VCF contacts into the Data sheet after the existing records.
- Preview detected encoding, contact names, skipped fields, phone-format changes, and planned new columns before an import writes anything.
- Read common vCard properties, folded lines, quoted-printable values, UTF-8, and ANSI-encoded files.
- Add or restore Data columns for recognised and custom VCF fields during import when enabled in Settings.
- Export all data rows or only selected rows as vCard 3.0 or CSV. Filter-hidden rows are not exported.
- Write properly escaped vCard text, optionally fold lines at the vCard limit, and choose whether exported UTF-8 files include a BOM.
- Optionally normalize unambiguous phone numbers during import, export, or both.
- Remove exact duplicate worksheet rows, or duplicate rows based on name columns.
- Find likely duplicate contacts before changing data, then merge confirmed automatic groups while leaving uncertain groups for review.
- Back up rows removed by a contact merge to **MergeBackup** and optionally log import, export, and merge details to **Log**.
- Use the workbook interface in its configured language.

## Requirements

- Desktop Microsoft Excel with VBA macros enabled.
- The macro-enabled workbook, currently distributed here as `Excel-VCF-Converter.xlsm`.

The `.bas` files in `src/` are readable VBA source modules, not a standalone application.

## Getting started

1. Open `Excel-VCF-Converter.xlsm` in desktop Excel.
2. Enable macros only if you trust the workbook.
3. Use the buttons on the **Data** sheet to import, export, find similar contacts, apply a merge, remove duplicates, clear data, or open **Settings**.

Contact data starts below the header row on the Data sheet. Field columns are defined by the **Fields** sheet, so recognised contact columns can be moved or restored without tying the code to fixed column numbers.

## Import a VCF file

1. Select **Import** and choose a `.vcf` file.
2. Review the encoding, contact preview, warnings, phone formatting results, and any columns that will be added or restored.
3. Confirm to append the contacts; choose **No** to cancel without changing the Data sheet.

The importer supports common contact fields, quoted-printable text, folded lines, and automatic UTF-8/ANSI detection. Photos, logos, sounds, keys, and other binary fields are not imported. If a value has no available matching column, the importer either creates a suitable column (when enabled) or reports that field as skipped.

## Export a VCF file

1. Keep contacts under the headers on the **Data** sheet.
2. Select **Export** and choose the destination file.
3. Confirm if Excel asks to replace an existing file.

The exporter supports multiple output formats via **Export format** in Settings: **vCard 3.0 (Standard)**, **Google Contacts (CSV)**, **Google Contacts (vCard 3.0)**, **Outlook (CSV)**, and **Apple / iCloud (vCard 3.0)**. Rows without both a name and an organization are skipped. Export scope can be set to all rows or selected rows; active filters always exclude hidden rows.

## Remove duplicate rows

Use **Remove Duplicates** on the Data sheet. Clear any active filter first. The **Duplicate match** setting in Settings controls which columns are compared:

- **All columns** — removes rows that match across every contact column.
- **Name columns** — compares only the **First Name**, **Middle Name**, and **Last Name** columns; different people with the same name can therefore be treated as duplicates.

After confirmation, the first matching row is kept and later matching rows are removed. This action does not create a backup, so save a copy of the workbook first. It removes duplicate rows; it does not remove repeated phone or e-mail values inside one contact row.

## Clear Data

**Clear Data** asks for confirmation, deletes the contact rows below the Data headers, and clears the contents of the **Log**, **Merge**, and **MergeBackup** sheets if they exist. It leaves the Data headers, **Settings**, and **Fields** intact, and does not create a backup. Clear active filters and save a copy of the workbook first.

## Find and merge similar contacts

**Find Similar** analyses the Data sheet without modifying it and writes its results to the **Merge** sheet. Clear any active Data-sheet filter first.

Contacts are primarily linked through shared phone numbers or email addresses and compatible names. Exact duplicate rows are also detected. The chosen similarity level controls name matching:

- **Exact** — identical names with a shared phone number or email address.
- **Safe** — identical or containing names with a shared phone number or email address.
- **Normal** — Safe matching plus initials and one-character name variations.
- **Extended** — Normal matching plus order-independent name keys and wider, guarded links.

Common service numbers are handled conservatively. Ambiguous matches are marked for review instead of being merged automatically.

**Merge Similar** recalculates the plan, asks for confirmation, merges only automatic groups, and removes exact duplicate rows. Review groups are not merged; a final cleanup removes repeated phone and e-mail values within each family from all remaining Data rows. If no merge groups are found but duplicate values exist, **Merge Similar** offers to clean them anyway. Before deleting rows, the workbook writes their original values and merge context to **MergeBackup**. The merge method is chosen in Settings. The first slot is kept, while the same value under different labels (for example, Mobile and Work) is retained separately:

- **Keep main only** — Keeps the main record without copying values from the other records; removes the other group rows.
- **Fill empty fields** — Fills empty fields in the main record from the other records, preserves existing values, and does not add columns.
- **Combine all** — uses available compatible fields and may add columns when allowed

## Settings

Open **Settings** from the Data sheet to configure the workbook:

- **Language and import** — **Language**, **Import encoding** (**Auto**, **UTF-8**, or **ANSI**), **ANSI code page**, **Add missing columns on import**, and **Highlight imported rows**. Auto uses UTF-8 for valid UTF-8 files and otherwise uses the selected ANSI code page.
- **Names and phones** — **Display name format**, **Untyped phone numbers**, **Format phone numbers** (**Off**, on import, on export, or both), **Country code**, and **National prefix**. Unrecognized phone numbers are left unchanged.
- **Export** — **Export format**, **Export scope** (all rows or selected rows), **Export UTF-8 BOM**, and **Fold long lines on export**.
- **Logging and matching** — **Write Log sheet** controls logging of skipped/invalid import and export items; **Duplicate match** is described above; **Similarity level** and **Merge method** control similar-contact matching and merging.

Settings use localized display labels while the VBA code maps them back to stable internal values. If a setting is missing or blank, the workbook uses a defined default.

## Repository contents

- `Excel-VCF-Converter.xlsm` — macro-enabled Excel workbook.
- `src/mImport.bas` — VCF parsing, preview, field allocation, and import.
- `src/mExport.bas` — vCard 3.0 and CSV export (Standard, Google Contacts, Outlook, Apple / iCloud).
- `src/mMerge.bas` — similar-contact analysis and Merge-sheet report.
- `src/mMergeApply.bas` — merge preparation, backup, field combination, and row removal.
- `src/mFields.bas` — field definitions and Data-sheet column management.
- `src/mSettings.bas` — settings, localization, and workbook references.
- `src/mCodec.bas` — vCard text, encoding, date, file, and phone helpers.
- `src/mTools.bas` — progress display, logging, duplicate removal, and data clearing.
- `docs/` — documentation assets.

## Developing the VBA source

Changes to files in `src/` do not automatically update the macros embedded in the `.xlsm` workbook. Import the changed VBA module into the workbook's VBA project and save the workbook to synchronize them. Keep a backup before replacing modules or editing contact data.

## Privacy

Before sharing the workbook, remove personal contact data from the **Data**, **MergeBackup**, and **Log** sheets if they exist.

## License

This project is licensed under the GPL-3.0 License. See [LICENSE](LICENSE) for details.

## Author

Mesut Akcan  
[Blog](https://mesutakcan.blogspot.com) · [YouTube](https://www.youtube.com/mesutakcan)

For bug reports or suggestions, open an issue in this repository.
