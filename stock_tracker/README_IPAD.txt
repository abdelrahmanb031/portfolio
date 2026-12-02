PORTFOLIO PRO - iPAD APP THAT WORKS BY ITSELF  (laptop can be OFF)
===================================================================

WHAT YOU GET
  * An app icon on the iPad. It opens anywhere, with no laptop and even with no internet.
  * It has its OWN copy of your data and runs the SAME Python calculation code as the laptop
    (Pyodide = Python inside the browser), so every number matches the laptop.
  * Whenever the iPad or the laptop app is open and online, they "meet" in one small file in YOUR Dropbox
    (portfolio_sync.json). Entries made on either side are merged into the other. Your Excel file
    (portfolio.xlsx) stays the master on the laptop: the laptop writes the iPad's entries into it.
  * Nothing is stored on any server of mine. The website you host contains only the app code, no data.

WHAT YOU NEED (all free)
  1. A Dropbox account (free plan is enough).
  2. A place to put the iPad app files so Safari can open them over https:  Netlify, Cloudflare Pages
     or GitHub Pages. (Free. Only the folder "ipad_app" goes there.)

-------------------------------------------------------------------
PART 1 - PUT THE APP ON THE INTERNET (5 minutes, once)
-------------------------------------------------------------------
  Easiest: Netlify Drop
   a. On the laptop open  https://app.netlify.com/drop  and sign up (free).
   b. Drag the whole folder  ipad_app  onto the page.
   c. Netlify gives you an address like  https://something-123.netlify.app   <- this is your app address.
      (Optional: Site settings > Change site name, to make it nicer.)
  (Cloudflare Pages "Upload assets" or a GitHub Pages repo work the same way: upload the CONTENTS of ipad_app.)

  The folder is big (about 15 MB) because it contains the Python engine. That is normal.

-------------------------------------------------------------------
PART 2 - CREATE YOUR DROPBOX APP (3 minutes, once)
-------------------------------------------------------------------
  This is what lets the iPad read/write the sync file in YOUR Dropbox only.
   a. Open  https://www.dropbox.com/developers/apps  and press "Create app".
   b. Choose: "Scoped access"  ->  "App folder"  ->  name it e.g.  PortfolioPRO-yourname.
   c. Tab "Permissions": tick  files.content.read  and  files.content.write, press Submit.
   d. Tab "Settings": copy the  App key  (a short text). Do NOT use the App secret anywhere.
   e. Dropbox now has a folder:  Dropbox > Apps > <your app name>.
      The sync file will live inside it.

-------------------------------------------------------------------
PART 3 - OPEN IT ON THE iPAD AND LINK IT (once)
-------------------------------------------------------------------
   a. In Safari on the iPad open your app address (Part 1). The first start downloads the Python engine
      (about 15 MB, once). Wait until the Home screen appears.
   b. Tap Share > "Add to Home Screen". From now on open it from the icon.
   c. In the app: More > Sync.
        1) Paste the App key.
        2) Tap "Open Dropbox to allow access" - Dropbox asks you to allow; it then shows a CODE.
        3) Copy the code, switch back to the app (the icon), paste it, tap Connect.
      The chip at the top turns green: "synced".

-------------------------------------------------------------------
PART 4 - LINK THE LAPTOP (once)
-------------------------------------------------------------------
   a. Start the laptop app. Settings > "iPad sync (Dropbox)".
   b. Press "Find Dropbox", then choose the folder  Dropbox\Apps\<your app name>  and the file name
      portfolio_sync.json   (or press Browse and pick that folder).  Press "Save and sync now".
   c. Done. From now on the laptop syncs by itself: at startup, after every change, and every 2 minutes
      while open. The button "Sync with iPad" in the sidebar does it on demand.

  ORDER FOR THE VERY FIRST TIME: it does not matter which side links first. If the iPad was used before the
  laptop linked, the first sync simply merges both sides (it never wipes either side).

-------------------------------------------------------------------
DAILY USE
-------------------------------------------------------------------
  * Add / edit / delete trades, gold, clouds, money on the iPad any time - offline too. They are saved on
    the iPad immediately and sent when there is internet (chip says "N to send" until then).
  * The same checks as the laptop run on the iPad (you cannot sell more than you hold, etc.).
  * Laptop: when you open the app it pulls the iPad entries into Excel (a backup copy of Excel named
    portfolio_BACKUP_presync_<time>.xlsx is made before any change).
  * PRICES: Safari does not allow the iPad to read price websites. So press "Fetch online" on the laptop;
    the prices travel to the iPad with the next sync. You can also type a price on the iPad (Prices page).
  * Backup on the iPad: More > Settings > Save a backup file. "Restore / combine" merges a backup in.

HOW CONFLICTS ARE HANDLED
  * Every entry has its own ID. Entries added on both sides are all kept.
  * If the same entry was edited on both sides, the most recent edit wins.
  * A delete on one side deletes it on the other.
  * If merging two sides would create an impossible history (for example a sale larger than the shares held
    after combining), the laptop does NOT change Excel and shows the reason; the iPad shows a banner.
    Fix the entry on either side and sync again.
  * Dropbox "conflicted copy" files are absorbed automatically.

UPDATING THE APP LATER
  After changing tracker_core.py or engine.py run  python build_ipad.py  and upload the ipad_app folder
  to the same site again. The iPad picks up the new version next time it is opened online.

LIMITS - PLEASE READ
  * Written and tested with an automated browser and a simulated Dropbox, and with the real laptop code.
    It has NOT been tried on a real iPad or against your real Dropbox account. If a step on screen does not
    match this guide, tell me exactly what you see.
  * Needs iPadOS/iOS 15 or newer and the first start online. Clearing Safari website data deletes the iPad
    copy (the Dropbox file and the laptop still have everything, and the iPad re-downloads it).
  * Anyone with your Dropbox login can read the sync file. Use a strong Dropbox password + 2-step login.
  * Both sides must have been online at some point after a change for it to arrive.
