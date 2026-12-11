# Koda Native Member Survey 2026: setup

The survey page (index.html) sends each answer to your Google Sheet
"Koda Native Member Survey 2026" (already made in your Google Drive).
A small script inside the sheet catches the answers. You set it up once.

## 1. Add the script to the sheet (about 5 minutes)

1. Open the sheet "Koda Native Member Survey 2026" in Google Drive.
2. Click Extensions, then Apps Script.
3. Delete everything in the editor, paste in all of Code.gs, and click Save.
4. In the function menu at the top, pick "setup" and click Run.
   Google asks for permission: click Review permissions, pick your Koda account,
   click Advanced, then "Go to (project name)", then Allow.
   The sheet now has 4 tabs: Summary, Responses, Coach Feedback, Class Requests.
5. Click Deploy, then New deployment. Click the gear next to "Select type" and pick Web app.
   * Execute as: Me
   * Who has access: Anyone
   Click Deploy and copy the Web app URL (it starts with https://script.google.com/macros/s/).
6. Send that URL to Claude. Claude puts it into the page and sends back the final index.html.
   (Or replace __NATIVE_API_URL__ in index.html with it yourself.)

Until the URL is in, the page shows "Preview. Nothing on this copy is sent."

## 2. Put the page online

Upload index.html and the assets folder to a new GitHub repository with Pages turned on
(Settings, Pages, Deploy from branch, main). The link will look like
https://YOUR-ACCOUNT.github.io/REPO-NAME/

## Handy links

* Add ?src=instagram or ?src=email to the end of the link to see where answers came from (Source column).
* Add ?test=1 to send a test answer. To remove test answers later, run "clearTests" in Apps Script.

## Changing coaches or programs

The lists are near the top of the script in index.html (COACHES, PROGRAMS, ATTENDS).
If you change COACHES, change the same list at the top of Code.gs and run "setup" again,
so the Summary tab counts the new names.
