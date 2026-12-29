# Setup

Do this on a computer. Steps 1 and 2 are done once.

## 1. Google (this alone gives you a working planner)

**New planner**

1. Go to [sheets.new](https://sheets.new) and name the Sheet.
2. Open **Extensions > Apps Script**. Delete what is there, paste in the whole Google script, and save.
3. Choose **Deploy > New deployment**, then **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone** (the page shows nothing without a private link)
4. Approve the permissions. Google may warn that the app is not verified, because it is your own script.
5. Open the web app link once. Then go back to the Sheet, open the **Owner link** tab and click the link.

**Already using the older planner**

1. In the Sheet, choose **File > Make a copy** as a backup.
2. Open **Extensions > Apps Script**, replace the old code with the new script, and save.
3. Choose **Deploy > Manage deployments**, the pencil, Version: **New version**, then **Deploy**.
   Check that access is set to **Anyone**. Jobs, people and links all stay.
4. If the older planner had no private links yet, open the web app link once. Then use the link on the Sheet's new **Owner link** tab.
   The web address without a private link shows nothing after this, so send each person their own link from Setup.

## 2. GitHub (this makes it an app)

1. Make a new **public** repository on GitHub.
2. Choose **Add file > Upload files** and drag in everything from this folder.
   Do **not** upload the private Google script with employee names in it.
3. In **Settings > Pages**, pick **Deploy from a branch**, branch **main**, folder **/ (root)**, and save.
4. After a minute or two, GitHub shows the address, such as `https://yourname.github.io/planner/`.

## 3. Join them

1. Open the GitHub address. Paste in the link from the Sheet's **Owner link** tab.
2. Open **Setup** once. From then on, the Owner link and everyone's personal links open the app.

## 4. Put it on phones and computers

In **Setup > People and links**, open a person, make their link and tap **Send link**. On their device:

- **iPhone:** open the link in Safari, tap Share, then Add to Home Screen.
- **Android:** open the link in Chrome, open the menu, then Install app.
- **Mac:** open the link in Safari, then File > Add to Dock.
- **Windows:** open the link in Chrome or Edge, then the install icon in the address bar.

## If something goes wrong

- **"Could not reach Google":** check that the web app's access is **Anyone** and that you deployed a **new version** after changing the script.
- **"This link does not work anymore":** it was replaced or turned off. Send a new one from Setup.
- **A phone is lost:** in Setup, open that person and tap **Replace**. The old link stops working.
