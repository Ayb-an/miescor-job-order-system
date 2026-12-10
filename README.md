# MIESCOR Job Order Automation System

A web dashboard for job order requests, built as a capstone project.

**Live site:** <https://miescor-jobs.vercel.app>

- Employees submit job order requests through a **Google Form**. The responses land in **Google Sheets**.
- The website shows new requests automatically and checks for new ones every 30 seconds.
- An admin opens a request and sees a form already filled in with the requester's details. The admin then adds the schedule, assigned personnel, status and remarks.
- When the admin presses **Submit**, the system updates the Google Sheet and sends a confirmation email to the requester.
- Processed job orders appear in **Job Order History**, which has filters and CSV export.

## Accounts and roles

People need an account to see the dashboard.

1. A new user clicks **Create account** on the login page and picks a **username**. The account starts as **Pending**.
2. An admin opens **User Accounts** and clicks **Approve** or **Reject**. The user gets an email either way.
3. Approved users log in with their **username or email**. Sessions last 6 hours.

| Role | Can do |
|---|---|
| **Viewer** | View the dashboard, job requests and history |
| **Admin** | Everything a Viewer can do, plus process and update job orders (which sends emails), approve or reject accounts, change roles, and disable accounts |

Accounts are stored in the **Users** tab of the Google Sheet. Passwords are stored as salted hashes, never as plain text. Admins get an email when someone new signs up.

## Dark mode
The moon button in the top bar (and on the login page) switches to dark mode with a thunderstorm effect: a lightning strike, rain, a screen shake and a thunder sound. The sun button switches back. The choice is remembered on that device.

## How it works

```
Vercel (index.html)  ──fetch──►  Google Apps Script Web App (Code.gs)  ──►  Google Sheets + Gmail
    the website                       the backend API                     data + emails
```

| File | Purpose |
|---|---|
| `index.html` | The whole website: login and sign-up, dashboard, job requests, process form, history and user accounts |
| `apps-script/Code.gs` | The backend API. It reads and updates the Sheet, sends emails, handles accounts and sessions, and creates the Google Form and dummy data on first setup |

If `API_URL` in `index.html` is left empty, the site runs in **preview mode** with sample data. To log in to the preview, use the username `admin` or `viewer` with the password `demo1234`.

---

## Setup

### 1. Create the Google Sheet and the backend
1. Go to <https://sheets.new> and name the sheet, for example **MIESCOR Job Orders**.
2. In the Sheet, open **Extensions → Apps Script**.
3. Replace everything in `Code.gs` with the contents of [`apps-script/Code.gs`](apps-script/Code.gs), then click **Save**.

### 2. Run the one-time setup
1. In the function dropdown at the top of the editor, choose **`setupSystem`** and click **Run**.
2. Allow the permissions it asks for: **Review permissions → your account → Advanced → Go to (project) → Allow**. The "unverified app" warning is normal for your own script.
3. Setup creates the **Google Form** linked to the Sheet, and these tabs:
   - **Job Order Requests**, with **14 dummy requests**
   - **Personnel**
   - **Users**
4. Open the **Execution log** and copy the **Form link**.

> The dummy requesters use "plus" aliases of your own Gmail, like `you+jdelacruz@gmail.com`, so demo confirmation emails arrive in your own inbox.

### 3. Deploy the backend as a Web app
1. Click **Deploy → New deployment**. Under ⚙️ *Select type*, choose **Web app**.
2. Set **Execute as** to **Me**.
3. Set **Who has access** to **Anyone**. This is required so the website can reach it. Only logged-in, approved users can see or change data.
4. Click **Deploy** and copy the **Web app URL**. It ends in `/exec`.

### 4. Connect the website
Open `index.html` and find this line near the top of the `<script>` section:
```js
const API_URL = '';
```
Paste your Web app URL between the quotes.

### 5. Create the first admin account
1. Open the website and click **Create account**. Sign up with your own details.
2. In the Google Sheet, open the **Users** tab. Find your row and set **Role** to `Admin` and **Status** to `Approved`.
3. Log in. From then on, you approve everyone else from **User Accounts** on the website.

### 6. Host the website on Vercel
From the project folder, run:
```
npx vercel --prod
```
Sign in when it asks. Run the same command again whenever you change `index.html`.

### Updating the backend later
After you change `Code.gs`, go to **Deploy → Manage deployments → ✏️ Edit**, set **Version** to **New version**, and click **Deploy**. This keeps the same URL, so `index.html` doesn't need to change.

---

## Demo flow
1. Open the website and show the login page. Create a new account, then show it waiting under **User Accounts** and approve it as admin.
2. In another tab, submit a request through the Google Form. Within about 30 seconds, or after pressing ⟳, it appears with a **NEW** badge.
3. Open the request. The details are auto-filled. Assign personnel, set the schedule, and click **Submit Job Order**.
4. Show the results: the Google Sheet row is updated, the confirmation email arrives, and the job order appears in **Job Order History**.
5. Log in as a Viewer to show that viewers can see everything but can't process job orders.

## Notes
- Personal Gmail accounts can send about **100 emails per day** from Apps Script.
- Don't sort or delete rows in **Job Order Requests** while a request is open on the website. The system detects this and asks you to refresh.
- To change dropdown choices such as departments, request types or statuses, edit `OPTIONS` in `Code.gs`. To change the list of personnel, edit the **Personnel** tab in the Sheet.
