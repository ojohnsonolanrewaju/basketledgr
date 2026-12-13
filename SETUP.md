# BasketLedgr: setup and updates

## Update an existing install (you already have v1)

1. Open the Sheet "BasketLedgr Database" > Extensions > Apps Script.
2. Replace the contents of Code.gs and Index with the new files.
3. Project Settings > Script properties > Add script property:
   APP_PIN = a PIN of your choice (for example 4 to 6 digits).
4. Deploy > Manage deployments > edit (pencil):
   - Version: New version
   - Who has access: Anyone with Google account
   Click Deploy. The URL stays the same.
5. Open the app on each phone and enter your PIN once. The phone remembers it.

Why "Anyone with Google account": with "Only myself", Chrome on Android
opens the app with its default Google account, which is not the account that
owns the Sheet, so it refuses. Now any Google account can open the page, but
nothing loads or saves without your PIN. The app still runs as you, so your
other Google account never gets access to the Sheet itself.

## Android (Chrome)

Open the web app URL in normal Chrome (not incognito), enter your PIN,
then menu > Add to Home screen.

## iPhone (Safari)

Open the URL, enter your PIN, then Share > Add to Home Screen.

## Fresh install (new Sheet or new account)

1. Open the Sheet > Extensions > Apps Script. Rename the project "BasketLedgr".
2. Paste Code.gs. Add an HTML file named exactly Index and paste Index.html.
3. Project Settings:
   - Time zone: (GMT+01:00) Central European Time - Berlin
   - Script properties: GEMINI_API_KEY (from aistudio.google.com) and APP_PIN
4. Run the function testSetup once and approve the permissions.
5. Deploy > New deployment > Web app: Execute as Me, access Anyone with Google account.

If Gemini ever picks a model that does not work, add the script property
GEMINI_MODEL with a model name listed in AI Studio.
