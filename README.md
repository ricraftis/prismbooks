# Prism Books

A free cash book for community clubs and small businesses, built as a Google
Sheets template. Record money in and money out the way a volunteer treasurer
already works, then let the sheet produce the report the committee asks for.

Licensed under the Apache License 2.0. See [LICENSE](LICENSE).

## Who it is for

Not-for-profit clubs and small businesses that are not registered for GST and
keep their books on a cash basis. The person doing the books is usually a
volunteer with no accounting training, so there is no double entry, no journals
and no debit and credit. One line in, one line out, each with a date, an amount
and a category.

It is not payroll, not stock control and not a replacement for an auditor.

## What it does

- **Set up in one pass.** The start wizard asks the club name, bank accounts and
  categories, then builds the workbook around the answers.
- **Cash book entry.** Add a transaction from a dialog, or type straight into the
  cash book. Sort the sheet by date when it drifts out of order.
- **Categories you control.** Add, edit and re-sort the income and expenditure
  categories, then rebuild the income and expenditure statement from them.
- **Bank reconciliation.** Rebuild the reconciliation against a statement and
  watch the difference, with a log of each reconciliation kept for the file.
- **Readiness check.** One menu item looks at the current month and tells you
  what is missing or looks wrong before the meeting, not during it.
- **Square import.** Bring a Square sales report in as cash book lines instead of
  retyping the takings.
- **Backups you can rely on.** Archive a snapshot on demand or on a monthly
  trigger, check backup status, and restore data from a backup if a year goes
  wrong.
- **Protection against accidents.** Report sheets are formula protected, with a
  temporary unlock for the rare occasion you need it and a one click re-lock.
- **Upgrades that keep the data.** One menu item reissues the workbook at the
  current version and leaves the books alone.

## Getting started

1. Open [prismbooks.au](https://prismbooks.au) and download the starter pack.
2. Copy the template into your own Google Drive.
3. Reload the sheet, then run **Prism Books → Start Initial Setup** and answer
   the questions.
4. Work through the manual. It is written for someone who has never kept books
   before and it is included with the template.

You need a Google account with Drive. Nothing else, and nothing to pay.

## How the pieces fit

The engine is a Google Apps Script library, deployed once and shared. Every
club's spreadsheet holds only a small bound script, the wrapper, which draws the
menu and forwards each action to the engine at a pinned version.

That arrangement is deliberate:

- A bug fixed in the engine reaches every club at the next upgrade. Nobody has to
  chase fifty copies of a spreadsheet.
- A club cannot damage the engine while entering data, because the engine is not
  inside their file.
- The template's own code stays out of the way of the treasurer. They see a menu,
  not a code editor.

Upgrading is the club's choice. The menu item **✨ Upgrade to Latest Version**
moves a workbook to the current release and keeps the data. The version in use is
recorded on the Settings tab of the workbook and reported by the About menu item.

## What is in this repository

| File | What it is |
| --- | --- |
| `libraryCode.gs` | The engine. Setup, cash book, categories, reconciliation, reports, backup and upgrade. |
| `prism-wrapper-refactored.gs` | The bound script a club's spreadsheet runs. Menu only, forwards to the engine. |
| `NOTICE` | Copyright and trademark terms. |
| `LICENSE` | Apache License 2.0. |

Engine version `8.13.29`, wrapper version `8.7.12`.

## Contributing

Bug reports and corrections to wording are welcome. Open an issue and say which
menu item you used, which version the sheet banner reports, and what you expected
to happen. Please describe your steps rather than attaching your books.

## Support

Email support@prismbooks.au.

## Licence and name

The code is under the Apache License 2.0. You may use it, change it, share it and
build on it, including commercially, provided you keep the copyright and licence
notices.

The licence covers the code only. The Prism Books name and logo are trademarks of
Prism Business Initiatives, so a modified copy should not present itself as Prism
Books. See [NOTICE](NOTICE).
