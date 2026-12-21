# Sheets Wrapped for Google Sheets

Your year in Google Sheets, wrapped. An Apps Script that looks at the spreadsheets in your Google Drive and writes your year's numbers into a sheet.

A free tool from [bettersheets.co](https://bettersheets.co/sheetswrapped?ref=github). Get a ready-made copy at [bettersheets.co/sheetswrapped](https://bettersheets.co/sheetswrapped?ref=github).

![A Sheets Wrapped card with demo numbers](images/sheets-wrapped-card.png)

## What it does

It adds a **🎁 Sheets Wrapped** menu. **📊 Wrap my 2026 Sheets** makes a "My 2026 Sheets" tab and a Sheets Wrapped card with:

- Sheets created, edited and only looked at
- An estimate of hours spent in Sheets, from save history
- Days you edited something, sittings and your longest sitting
- Your persona, like The Early Bird
- First, latest, biggest and oldest sheet of the year
- Untitled sheets and "Copy of …" sheets you never renamed
- Collaborators and who owns the sheets you work in
- The words you used most in your sheet titles

The same menu also wraps:

- Docs, Slides, or your whole Google Drive for the year
- Gmail: who you emailed and who emailed you
- Calendar: hours, meetings and guests
- Last year, or any year back to 2006 (Rewind)

You can schedule your Wrapped for a date, like December 31, and it emails the result to you.

It is read only. It never edits, moves, sends, deletes or archives anything in your Drive, Gmail or Calendar. It writes only into the spreadsheet it is in. There is no `UrlFetchApp` in the code, so nothing is sent outside your Google account.

## Install

**Copy the sheet.** Get the free template at [bettersheets.co/sheetswrapped](https://bettersheets.co/sheetswrapped?ref=github), make a copy, and the menu appears.

**Or paste the script.**

1. Open a new Google Sheet ([sheets.new](https://sheets.new)).
2. Go to **Extensions > Apps Script**.
3. Replace the contents of `Code.gs` with [`Code.gs`](Code.gs) from this repo.
4. Open **Project Settings** (the gear), tick **Show "appsscript.json" manifest file in editor**, then paste [`appsscript.json`](appsscript.json) into that file. This turns on the Drive, Gmail and Calendar advanced services and sets the permissions below.
5. Save, then reload the sheet. The **🎁 Sheets Wrapped** menu appears.
6. Click **📊 Wrap my 2026 Sheets** and approve the permissions. On the access screen, tick **Select all**.

Google shows an "unverified app" screen because the script is your own copy. Click **Advanced**, then **Go to (project name)**.

## Permissions

| Scope | Why |
|---|---|
| `drive.metadata.readonly` | File names, dates, types and who each file is shared with. It cannot open what is inside a file. |
| `gmail.readonly` | Gmail Wrapped only. It reads the From, To, Cc and date of messages, never the body. Google has no narrower permission that can search by date. |
| `calendar.readonly` | Calendar Wrapped only. Event titles, times and guest lists. |
| `spreadsheets.currentonly` | Write results into this spreadsheet, and only this one |
| `script.container.ui` | The menu and the pop-up messages |
| `script.scriptapp` | Only if you schedule your Wrapped: one timer that runs on the day you pick |
| `script.send_mail` | Only to email your Wrapped to you. It never emails anyone else. |

The menu has **🔒 What does this read?**, which says the same thing inside the sheet, and **🧹 Reset**, which clears every result tab and any scheduled run.

## Tips

- Hours or days look shifted? Set your time zone in **File > Settings** and run it again.
- It stopped partway? Run it again. Very large Drives get a sample, scaled up, and the tab says so.
- Gmail says "Quota exceeded"? Wait a minute and run it again.
- Work or school account? Your admin may block Apps Script or Gmail access.

## Big Year

Plan next year in Google Sheets with Big Year, a free one page 2027 calendar: [bettersheets.co/bigyear](https://bettersheets.co/bigyear?ref=github)

## License

MIT
