# Intentional AI

Working space for a group of Concord parents shaping how AI rolls out in our kids' schools.

## Discovery session time picker

Live page: https://jadecdavila-sketch.github.io/intentional-ai/scheduling/

Everyone opens the page, adds their name and taps every time that works. Picks are saved to a Google Sheet.

### Changing the time options

Edit `scheduling/config.js`. Each option has an `id`, a `date` and `start`/`end` times (Eastern). Changing an option's `id` drops the picks already saved for it.

### Connecting the Google Sheet (one time)

1. Open the response sheet in Google Sheets.
2. Go to Extensions, then Apps Script.
3. Replace everything in the editor with the contents of `scheduling/apps-script.gs` and save.
4. Click Deploy, then New deployment. Choose the type "Web app", set "Execute as" to Me and "Who has access" to Anyone, then Deploy and approve the permissions.
5. Copy the web app URL (it ends in `/exec`) into `endpoint` in `scheduling/config.js`.

Note: the page is public, and anyone with the link can see the names and picks.
