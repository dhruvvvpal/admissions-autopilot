# Zapier: book the mentor intro call

Every student who gets a mentor is added to the `Enrollments` tab. A two-step Zap turns each row into a calendar event.

| Step | Setting |
|---|---|
| Trigger | Google Sheets, **New Spreadsheet Row**, worksheet `Enrollments` |
| Action | Google Calendar, **Create Detailed Event** |
| Summary | `Intro call: <Name> with <Mentor>` |
| Description | `Course: <Course>, student: <Email>` |
| Start and end | `SessionStart`, `SessionEnd` (3 days after assignment, 5:00 PM IST) |

No attendees are added, so the public form cannot send calendar invites to strangers.

## Set it up
1. Run at least one enrollment first, so `Enrollments` has a row to test with.
2. In Zapier, create a **Classic Zap** and connect your Google account for Sheets and Calendar.
3. Pick your spreadsheet and the `Enrollments` worksheet, then map the fields above.
4. Test the action (this creates a real event in your calendar), then publish.

Two-step Zaps are available on the free plan. A new row can take a few minutes to appear in the calendar.
