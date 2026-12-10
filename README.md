# MIESCOR Job Order Automation System

A web dashboard for job order requests, built as a capstone project.

- Employees submit job order requests through a **Google Form**. The responses land in **Google Sheets**.
- The website shows new requests automatically and checks for new ones every 30 seconds.
- An admin opens a request and sees a form already filled in with the requester's details. The admin then adds the schedule, assigned personnel, status and remarks.
- When the admin presses **Submit**, the system updates the Google Sheet and sends a confirmation email to the requester.
- Processed job orders appear in **Job Order History**, which has filters and CSV export.

**Anyone with the link can view the dashboard.** Only someone with the **admin passcode** can process or update job orders. Visitors see email addresses and phone numbers partly hidden.

## How it works

```
GitHub Pages (index.html)  ──fetch──►  Google Apps Script Web App (Code.gs)  ──►  Google Sheets + Gmail
        the website                          the backend API                     data + emails
```

| File | Purpose |
|---|---|
| `index.html` | The whole website: dashboard, job requests, process form, history and admin login. It is hosted on GitHub Pages. |
| `apps-script/Code.gs` | The backend API. It reads and updates the Sheet, sends emails, checks the admin passcode, and creates the Google Form and dummy data on first setup. |

If `API_URL` in `index.html` is left empty, the site runs in **preview mode** with sample data. In preview mode the admin passcode is `demo`.

---

## Setup

### 1. Create the Google Sheet and the backend
1. Go to <https://sheets.new> and name the sheet, for example **MIESCOR Job Orders**.
2. In the Sheet, open **Extensions → Apps Script**.
3. Replace everything in `Code.gs` with the contents of [`apps-script/Code.gs`](apps-script/Code.gs), then click **Save**.

### 2. Run the one-time setup
1. In the function dropdown at the top of the editor, choose **`setupSystem`** and click **Run**.
2. Allow the permissions it asks for: **Review permissions → your account → Advanced → Go to (project) → Allow**. The "unverified app" warning is normal for your own script.
3. Setup does the following:
   - Creates the **Google Form** and links it to the Sheet
   - Creates the **Job Order Requests** tab with the processing columns
   - Creates a **Personnel** tab
   - Adds **14 dummy requests**
   - Generates an **admin passcode**
4. Open **View → Logs (Execution log)** and copy the **Form link** and the **Admin passcode**.

> The dummy requesters use "plus" aliases of your own Gmail, like `you+jdelacruz@gmail.com`, so demo confirmation emails arrive in your own inbox.
>
> To change the passcode, go to **Project Settings (⚙️) → Script Properties → `ADMIN_PASSCODE`**. The passcode is never stored on GitHub.
>
> If you ran an older version of setup before, run **`createAdminPasscode`** once to get a passcode.

### 3. Deploy the backend as a Web app
1. Click **Deploy → New deployment**. Under ⚙️ *Select type*, choose **Web app**.
2. Set **Execute as** to **Me**.
3. Set **Who has access** to **Anyone**. This is required so the GitHub Pages site can reach it.
4. Click **Deploy** and copy the **Web app URL**. It ends in `/exec`.

### 4. Connect the website
1. In this repo, open `index.html` and click the ✏️ edit button.
2. Find this line near the top of the `<script>` section:
   ```js
   const API_URL = '';
   ```
3. Paste your Web app URL between the quotes and commit the change.

### 5. Turn on GitHub Pages
1. Go to the repo's **Settings → Pages**.
2. Under **Build and deployment**, set **Source** to **Deploy from a branch**, **Branch** to `main`, and the folder to `/ (root)`. Click **Save**.
3. After about a minute, the site is live at `https://<your-username>.github.io/miescor-job-order-system/`.

### Updating the backend later
After you change `Code.gs`, go to **Deploy → Manage deployments → ✏️ Edit**, set **Version** to **New version**, and click **Deploy**. This keeps the same URL, so `index.html` doesn't need to change.

---

## Demo flow
1. Open the website. Visitors see the dashboard in view-only mode.
2. Click **Admin login** and enter the passcode.
3. In another tab, submit a request through the Google Form. Within about 30 seconds, or after pressing ⟳, it appears with a **NEW** badge.
4. Open the request. The details are auto-filled. Assign personnel, set the schedule, and click **Submit Job Order**.
5. Show the results: the Google Sheet row is updated, the confirmation email arrives, and the job order appears in **Job Order History**.

## Notes
- Personal Gmail accounts can send about **100 emails per day** from Apps Script.
- Don't sort or delete rows in **Job Order Requests** while a request is open on the website. The system detects this and asks you to refresh.
- To change dropdown choices such as departments, request types or statuses, edit `OPTIONS` in `Code.gs`. To change the list of personnel, edit the **Personnel** tab in the Sheet.
