# Accountability Tracker

Daily and weekly accountability check-ins plus three goal lists (Elective, Mandated, Future), synced to a Google Sheet.

Live: https://csnyder5606.github.io/accountability-tracker/

## Sheet sync setup
1. Create a Google Sheet. Extensions > Apps Script, paste `apps-script/Code.gs`, save.
2. Project Settings > Script Properties: add `SYNC_KEY` = a long random string.
3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Copy the Web app URL.
4. In the app's Data card, paste `<Web app URL>?key=<SYNC_KEY>` and tap Connect.

Tabs `Daily`, `Weekly` and `Goals` are created on the first sync.
