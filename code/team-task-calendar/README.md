# Team Task Calendar with daily reminders

A shared task calendar for a small team, built only with Microsoft 365 tools: **Excel, SharePoint, Microsoft Forms, Office Scripts and Power Automate**. It is in use with a five-person technical team in food manufacturing.

- **Live demo (sample data):** https://kmm-hasan.github.io/projects/team-task-calendar-demo.html
- **Case study:** https://kmm-hasan.github.io/projects/team-task-calendar.html

![Month view of the calendar with sample data](docs/calendar-month-view.png)

## What it does

- **One Excel workbook, one tab per person.** The team keeps editing the file they already know, and the calendar page reads it live from SharePoint.
- **Repeating tasks.** Each task can be one-off, daily (working days), weekly, fortnightly, monthly, quarterly, yearly, or set to a list of specific dates.
- **Five views:** month, team board, week, timeline and a sortable list, plus "Needs attention", "Next 7 days" and "Leave & cover" panels.
- **Pick whose tasks to see:** everyone (the manager view), yourself, or yourself plus a colleague you're covering.
- **Tick tasks off.** SharePoint HTML pages can't save data, so ticks go through a pre-filled Microsoft Form, and a Power Automate flow adds them to the Done Log tab. Everyone sees them the next time the page loads.
- **Leave and cover.** Leave shows as bars on the calendar, with who is covering and how many open tasks fall during it.
- **Morning reminder emails.** An Office Script, run by a scheduled flow, emails each person their overdue tasks, today's tasks and upcoming tasks. While someone is on leave, their tasks go to the person covering them. Anyone set up for it also gets a summary of the whole team.

![How the pieces fit together](docs/how-it-works.png)

## What's in this folder

| Path | What it is |
|---|---|
| `calendar/Team_Task_Calendar.html` | The calendar page. It runs as a SharePoint HTML page and falls back to the built-in sample data when it isn't connected. |
| `office-script/task-reminders.ts` | The Office Script that builds the reminder emails. |
| `sample/Team_Task_Calendar_sample.xlsx` | A sample workbook with the expected tabs and headings (made-up names and tasks). |

## Setting it up

1. **Workbook.** Put `Team_Task_Calendar_sample.xlsx` (renamed to `Team_Task_Calendar.xlsx`) in a SharePoint document library and replace the sample tabs with one tab per person. Each person tab needs at least the `Task` and `Due / Start Date` headings.
2. **Calendar page.** In `Team_Task_Calendar.html`, set `spItemUrl` in the `ka-livedata-manifest` block to the workbook's SharePoint item URL. Then set `editUrl` (a link to the workbook) and the other options in `task-calendar-config`.
3. **Saving ticks.** Create a Microsoft Form with one long-answer question. Get its pre-filled link with the answer set to `TICKS` and paste it into `doneFormUrl`. Then build a Power Automate flow: *When a new response is submitted* → *Get response details* → *Add a row into a table* on the Done Log tab (columns `Submitted`, `Done by`, `Ticks`).
4. **Reminder emails.** In Excel for the web, open **Automate → New Script**, paste `task-reminders.ts` and save it as *Task reminders*. Run it once by hand: this adds the **People** tab and a **Remind (days before)** column to each person tab. Fill in the People tab, then build a scheduled flow: *Recurrence* (weekdays, early morning) → *Run script* (Task reminders) → *Apply to each* over the result → *Send an email (V2)* with `to`, `subject` and `body`.
5. **Bank holidays.** Edit the `HOLIDAYS` list at the top of the script. On those days no emails are sent, and daily tasks aren't counted as missed.

## Notes

- All names, tasks, dates and emails in this folder and in the demo are made up.
- The sample data's dates move forward with the current week, so the demo always looks current.

Built by [K M Mehedi Hasan](https://kmm-hasan.github.io).
