# PhD Application Tracker

A small offline Windows app for keeping track of PhD applications: professors, positions,
deadlines, required documents and follow-up emails. It rings and shows a Windows notification
when a follow-up email is due.

No installation, no account, no cloud. Your data stays in a JSON file next to the script.

## Features

- One row per application: professor, email, position, advert link, university, institute,
  country, program type, documents, status, deadline, follow-up 1, follow-up 2, how to apply.
- Follow-up 1 is due 10 days after the deadline, follow-up 2 after 20 days. From the due date the
  app rings every 2 hours (within the hours you choose) until you mark the follow-up as sent.
- Blinking reminders: the row blinks yellow 2 days before a follow-up and red on the day.
  The deadline cell blinks dark orange within a week and violet within 2 days.
- Status colours and a status dropdown: Planning, Submitted, Interview, Offer, Rejected, Withdrawn.
- Documents checklist per application, with custom items and a language test field
  (for example "Language certificate (IELTS)").
- Autofill from an advert link. The built-in reader (no AI service, no API key) reads the page
  and fills professor, email, position, university, institute, country, deadline, documents and
  whether you apply by email, through a portal or through a graduate school.
- Click an email or link to open it, double-click a row to edit, right-click for more.
- Manual ordering with Up/Down, plus one-click sorting by status or by deadline.
- Export to CSV.

## Requirements

Windows 10 or 11 with Windows PowerShell 5.1 (built in). Nothing else.

## Getting started

1. Download this repository (Code > Download ZIP) and unzip it.
2. Move the folder to `Documents\PhD Tracker` (or anywhere you like).
3. Double-click `PhD Tracker.vbs`.

If Windows warns about the file because it came from the internet, right-click
`PhDTracker.ps1` and `PhD Tracker.vbs`, choose Properties, and tick Unblock.

Inside the app you can add a desktop shortcut and turn on "Start with Windows" so reminders keep
working after a restart. The app keeps running in the system tray when you close the window;
right-click the tray icon and choose Exit to close it fully.

`How to use.txt` explains every feature.

## How to use

### Add an application
1. Press **Add application**.
2. To save typing, paste the advert link in the box at the top and press **Autofill from link**.
   Check what it filled in and correct anything that's wrong.
3. Fill in the rest: professor, email, position, university, institute, country, program type,
   deadline, status and how to apply.
4. Tick the documents the position needs. Use **Add** for anything special, and
   **+ Language test** to note IELTS, TOEFL and so on.
5. Each section has its own notes box. Press **Save**.

### Work with the list
- **Click** an email to write to it, or a link to open it in your browser.
- **Double-click** a row to edit it.
- **Right-click** a row to move it, change its status, mark a follow-up as sent, or delete it.
- Click the **arrow in the Status cell** to change the status straight from the list.
- Click the **arrow in the Documents cell** to tick off documents as they're ready, or press +
  to add one.
- **Up / Down** (or Alt+Up / Alt+Down) moves an application to set your own priority.
- **By status** sorts submitted first, then planning. **By deadline** puts the nearest deadline
  first.
- Drag a column edge or the line between rows to resize them. The app remembers your sizes.
  Right-click a column title to reset them.
- Use **Search** and the filter box to find applications or show only follow-ups that are due.

### Documents pane
Press the cyan **Show documents required** button at the bottom. For the selected application
it shows:
- your documents checklist
- **Asked for in the advert**: the documents the advert itself lists. Press
  **Read the documents from the advert link** to fill it, then tick each one as you prepare it.
- contact details and links
- all of your notes

### Follow-up reminders
1. When you send the application email, record its date in the edit window.
2. The app works out follow-up 1 (deadline + 10 days) and follow-up 2 (deadline + 20 days).
3. Two days before a follow-up, the row blinks yellow. On the day, it blinks red, the app rings,
   and a Windows notification appears. It repeats every 2 hours until you press
   **Mark follow-up 1 sent** or **Mark follow-up 2 sent**.
4. Set the ring hours at the bottom of the window so it stays quiet at night. **Play the ring**
   lets you test the sound.
5. An application with status Offer, Rejected or Withdrawn stops reminding you.

### Colours
| Status | Colour |
|---|---|
| Planning | yellow |
| Submitted | light green |
| Interview | orange |
| Offer | blue |
| Rejected | red |
| Withdrawn | grey |

The deadline cell blinks dark orange when the deadline is 3 to 7 days away and violet when it's
within 2 days.

### Back up or move your data
Press **Open data folder** and copy `applications.json`. To move to a new laptop, put that file
next to `PhDTracker.ps1` there. **Export to CSV** gives you a spreadsheet copy.

## Your data

The app creates `applications.json` (with a `.bak` copy) and `settings.json` in its own folder.
These files are listed in `.gitignore` so they are never committed if you fork the project.

The only time the app goes online is when you press "Autofill from link" or
"Read the documents from the advert link"; it then downloads that one page.

## Limits of autofill

The reader works from the page text and from the structured job data that many job sites
include. Pages that build their content with JavaScript, or that need a login, may give it
little to read. It only fills empty boxes, so always check the result against the advert.

## License

MIT, see `LICENSE`.
