SEND CHECK – Outlook add-in
===========================
Every time you press Send, Outlook shows the attachment names and the
recipients (external ones flagged). Click "Send Anyway" to send, or
"Don't Send" to go back and fix it.

No AI, no server, nothing sent anywhere: it runs inside Outlook.
Works in new Outlook for Mac, Outlook on the web and new Outlook for Windows.

------------------------------------------------------------
STEP 1 – Host the files (free, GitHub Pages, ~10 minutes)
------------------------------------------------------------
Outlook loads add-ins from a secure web address, so the files need hosting.
The files are just code – none of your emails go there.

1. Sign in (or sign up) at github.com.
2. Create a new repository called:  send-check   (Public)
3. Click "uploading an existing file" and upload EVERYTHING in this folder
   except manifest.xml (launchevent.html, launchevent.js, README.txt and the
   assets folder with the icons). Click "Commit changes".
4. Go to the repository's Settings > Pages. Under "Branch" choose "main"
   and "/ (root)", then Save.
5. After a minute your address is:
      https://YOUR-USERNAME.github.io/send-check/
   Check it works by opening
      https://YOUR-USERNAME.github.io/send-check/launchevent.js
   in a browser – you should see the code.

------------------------------------------------------------
STEP 2 – Edit the manifest
------------------------------------------------------------
Open manifest.xml in TextEdit (Format > Make Plain Text) or any text editor.
Find and replace ALL of:
      YOUR-USERNAME
with your GitHub username. Save.

------------------------------------------------------------
STEP 3 – Install it in Outlook
------------------------------------------------------------
Easiest route (installs it for Mac, web and Windows at once):
1. In a browser go to:  https://aka.ms/olksideload
   (opens Outlook on the web with the add-ins dialog)
2. Choose "My add-ins", scroll to "Custom Addins",
   click "Add a custom add-in" > "Add from File...", pick manifest.xml.
3. Accept the warning. Restart Outlook on your Mac.

If "Add a custom add-in" isn't there, your IT team has blocked custom
add-ins – send them manifest.xml and ask them to deploy it via
Microsoft 365 admin centre > Settings > Integrated apps > Upload custom apps.

------------------------------------------------------------
STEP 4 – Test
------------------------------------------------------------
Send yourself an email with an attachment. You should get the review
pop-up. The first send after installing can take a few seconds.

------------------------------------------------------------
SETTINGS (optional)
------------------------------------------------------------
At the top of launchevent.js:
  ONLY_WHEN_EXTERNAL    = true  -> only review emails going outside your company
  ONLY_WHEN_ATTACHMENTS = true  -> only review emails with attachments
Edit the file on GitHub (pencil icon) and commit; Outlook picks it up
after a restart.

NOTES
- Requires new Outlook for Mac (not "Legacy Outlook").
- If the add-in can't load (e.g. offline), Outlook may send without the check.
