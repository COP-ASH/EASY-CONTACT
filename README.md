# Easy Contact — Contact Management System

A clean, minimal Contact Management System built with pure **HTML, CSS, and Vanilla JavaScript**, using **Google Sheets** (via Google Apps Script) as the backend database.

## Project Structure

```text
easy-contact/
├── config.js                  # Shared API URL & Admin credentials
├── backend-script/
│   └── Code.gs                # Google Apps Script Web App (doGet / doPost)
├── mobile-app/                # Mobile-first PWA directory & Tap-to-Dial
│   ├── index.html
│   ├── style.css
│   ├── app.js
│   ├── manifest.json
│   ├── sw.js
│   └── icon.svg
├── web-admin/                 # Web Admin Portal (CRUD + Excel Bulk Upload)
│   ├── index.html
│   ├── style.css
│   └── admin.js
└── README.md
```

---

## Step 1: Set Up Google Sheets & `Code.gs`

1. Go to [Google Sheets](https://sheets.google.com) and create a new blank spreadsheet.
2. Rename the first sheet tab to **`Contacts`** (optional — `Code.gs` also creates/uses it automatically).
3. In **Row 1**, add these exact column headers:
   ```text
   ID | Zone | Range | District | Name | Mobile
   ```
4. In the top menu, click **Extensions → Apps Script**.
5. Delete any starter code in the editor and paste the full contents of [`backend-script/Code.gs`](./backend-script/Code.gs).
6. Click **Save** (`Ctrl + S` / `Cmd + S`).

---

## Step 2: Deploy the Google Apps Script Web App

1. In the Apps Script editor, click **Deploy → New deployment**.
2. Click the gear icon next to **Select type** and choose **Web app**.
3. Configure the deployment:
   - **Description:** `Easy Contact API v1`
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
4. Click **Deploy** and authorize permissions when prompted (*Review Permissions → Advanced → Go to project (unsafe) → Allow*).
5. Copy the generated **Web app URL** (it ends with `/exec`).

> **Note:** Whenever you edit `Code.gs` later, choose **Deploy → Manage deployments → Edit (pencil icon) → Version: New version → Deploy** so the `/exec` URL updates.

---

## Step 3: Update `config.js`

Open [`config.js`](./config.js) in the project root and paste your Web App URL:

```js
window.APP_CONFIG = {
  API_URL: "https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec",
  APP_NAME: "Easy Contact",
  COUNTRY_CODE: "+91",
  ADMIN_CREDENTIALS: {
    username: "admin",
    password: "password123"
  }
};
```

Both `/mobile-app` and `/web-admin` read from this single shared `config.js` file.

---

## Step 4: Push to GitHub & Host on GitHub Pages

1. Initialize Git and push to your GitHub repository:
   ```bash
   git init
   git add .
   git commit -m "Initial commit: Easy Contact CMS"
   git branch -M main
   git remote add origin https://github.com/<your-username>/<your-repo>.git
   git push -u origin main
   ```
2. (Optional) Enable **GitHub Pages** in your repository **Settings → Pages → Deploy from branch (`main`, `/root`)**:
   - **Mobile App PWA:** `https://<your-username>.github.io/<your-repo>/mobile-app/`
   - **Web Admin Portal:** `https://<your-username>.github.io/<your-repo>/web-admin/`

---

## Features Summary

- **Mobile App (`/mobile-app`)**
  - Cascading **Zone → Range → District** dropdowns populated dynamically from Google Sheets.
  - Quick search by Name or Mobile, plus offline cache in `localStorage`.
  - One-tap **Dial** (`tel:+91XXXXXXXXXX`) opening the phone's native dialer.
  - **Dial History** tab storing dialed `Name`, `Mobile`, and `Time` in `localStorage` with one-tap **Re-dial** and **Clear History**.
  - Installable PWA (`manifest.json` + `sw.js`).
- **Web Admin Portal (`/web-admin`)**
  - Login gate using credentials in `config.js`.
  - Full **Insert**, **Update**, and **Delete** operations synced directly with Google Sheets.
  - **Excel / CSV Bulk Upload** powered by SheetJS (supports `.xlsx`, `.xls`, `.csv`) with **Append/Upsert** or **Replace All** modes and a downloadable `.xlsx` template.
  - Search and cascading **Zone / Range / District** filters.
