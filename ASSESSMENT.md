# o365cal-to-gcal-1-way assessment

Reviewed 2026-12-22 against `761edbe37018644785e9788f4fe2596aff970382`. Static review only.

Small scripts for a one-way sync of Outlook calendar events into a Google calendar: a PowerShell script on Windows (Outlook COM, Google OAuth, scheduled task every 15 minutes) and an AppleScript path on macOS (Calendar app, launch agent limited to weekday work hours). Both sync a window of 30 days back and 30 forward, add missing events, and delete orphans keyed by title and start. Gaps: no README, no update path for changed events, no paging on the Google event list, and the macOS install path likely cannot find its config at run time.

## Evidence

- `outlook-to-gcal.ps1`
- `remove-gcal-events.ps1`
- `schedule_task.xml`
- `launch-outlook-sync.vbs`
- `calendar-sync.scpt`
- `install-calendar-sync.sh`
- `.env.example`

## Initial suggestions

- [Add README with setup for Windows and macOS sync](cards/d63816c2-649b-5480-b8b7-c85c6580efad.md)
- [Page through Google Calendar event list during sync](cards/5ed8250e-de55-55da-8c2c-c21b37ce15b0.md)
- [Propagate edits to already-synced events](cards/ca591699-70c2-5751-8aab-ac8281392232.md)
- [Fix macOS launch agent config lookup](cards/ad93ade3-8210-5769-a5d4-ee02187c2c29.md)
