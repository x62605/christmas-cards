# Christmas Cards

A small front door for the Christmas card list web app (Google Apps Script), so it
gets a tree icon and opens full screen from the iPhone Home Screen.

The private link is never stored in this repository. It's kept in the page's `#hash`
and in the phone's own storage.

## The app itself: `app/`

`app/` holds the Apps Script code (`Code.gs`, `Index.html`, `appsscript.json`).
Every push to `main` that changes it runs **Deploy to Apps Script** (in Actions):
it uploads the code, saves a new version and moves the existing web app
deployment to it, so the link stays the same. You can also run it by hand from
Actions → Deploy to Apps Script → Run workflow.

The Google sign-in is an encrypted repository secret (GOOGLE_REFRESH_TOKEN).
No names, addresses or the private key are in this repository.
Edits made directly in the Apps Script editor get overwritten by the next
deploy, so make changes here.
