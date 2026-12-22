# Appointment booking system for Google Sheets

A Google Apps Script that runs a small appointment book in a spreadsheet: it flags double-bookings, draws the schedule for the coming days, prepares next-day reminders and reports revenue and no-shows.

![Schedule](screenshots/schedule.png)

## What it does

- **Conflict check**: finds appointments that overlap for the same staff member on the same day and marks both rows ("Double-booked with A-066").
- **Schedule**: a grid of the next 6 open days in 30-minute slots, coloured per staff member, with double-bookings in red.
- **Dashboard**: appointments and booked revenue for the next 7 days; completed appointments, revenue, no-shows and no-show rate for the last 30 days; revenue per service and appointments per weekday.
- **Reminders**: writes tomorrow's reminder messages into a **Reminder Log** sheet.
- Optional daily trigger that refreshes everything and prepares the reminders each morning.

The script does not send any email. Reminders are prepared in the log for a person to review and send.

![Dashboard](screenshots/dashboard.png)

![Appointments](screenshots/appointments.png)

## Try it

1. Create a new Google Sheet.
2. Open **Extensions > Apps Script**, replace the default code with `Code.gs`, and save.
3. Reload the sheet. An **Appointments** menu appears.
4. Run **Build demo data**. Google asks for permission the first time.
5. Run **Prepare reminders for tomorrow** to fill the Reminder Log.

Note: **Build demo data** renames the spreadsheet and clears the sheets it uses, so run it in a new file.

The script only has access to the spreadsheet it is attached to (`@OnlyCurrentDoc`).

## About the demo data

The business (a hair studio with two staff members), its clients and its prices are fictional. Appointments are generated around today's date, and one double-booking is added on purpose so the conflict check has something to find.

## Limits

- Services, staff and opening hours are set at the top of `Code.gs`, not read from the Settings sheet.
- Appointments are entered in the sheet by hand. There is no public booking page; connecting one (a form or a calendar) is a separate step.
