# Careers page: one-time Google setup

The Careers page (eagantech.in/#careers) and the admin page (eagantech.in/admin.html)
use a small Google Apps Script as their free back end. It keeps the job openings in a
Google Sheet, saves applicants' CVs and cover letters in a private Google Drive folder,
and emails every application, with the files attached, to digital@eagantech.in.

## Steps (about 10 minutes)

1. Sign in to the Google account that should own the applications, then open
   https://sheets.new and name the sheet **Eagan Tech Careers**.
2. In the sheet, click **Extensions > Apps Script**. Delete the sample code, paste the whole
   of `careers-backend.gs`, and click the **Save** (disk) icon.
3. Click the **gear (Project Settings)** on the left. At the bottom, under **Script Properties**,
   click **Add script property**. Property: `ADMIN_PASSWORD`. Value: the admin password you want
   (12+ characters). Click **Save script properties**.
4. Click **< > (Editor)** on the left. In the function list at the top choose **setup**, then click
   **Run**. Google asks for permission: **Review permissions**, pick your account, then
   **Advanced > Go to Untitled project (unsafe) > Allow**. (It is your own script; Google shows
   this warning for every personal script.)
5. Click **Deploy > New deployment**. Click the gear next to "Select type" and choose **Web app**.
   Set **Execute as: Me** and **Who has access: Anyone**. Click **Deploy** and copy the
   **Web app URL** (it ends in `/exec`).
6. Put that URL in `CAREERS_API` in `index.html` and `API` in `admin.html`, then publish.

## Day to day

- Post, edit, close or delete jobs at **eagantech.in/admin.html** with the admin password.
  The website updates within 5 minutes.
- Change the password: edit the `ADMIN_PASSWORD` script property (step 3).
- Every application is emailed to digital@eagantech.in and also listed in the sheet's
  **Applications** tab and the admin page's **Applications** tab.
- If the script code is ever changed, use **Deploy > Manage deployments > Edit (pencil) >
  Version: New version > Deploy** so the web app URL stays the same.
