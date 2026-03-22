# 🍃 Royale CTC Tea — Sales Intelligence Dashboard
## Complete Setup Guide

---

## WHAT YOU HAVE

Three files that make your complete dashboard:
- `index.html` — The dashboard interface
- `style.css` — Branding & layout (cream, orange, white)
- `app.js` — All logic: uploads, charts, verification, payments

---

## OPTION A: USE IT RIGHT NOW (Quickest — No Internet Required)

1. Copy all 3 files into ONE folder on your computer (e.g., `C:\RoyaleDashboard\`)
2. Double-click `index.html`
3. It opens in your browser — **fully working immediately**

✅ Works completely offline  
✅ Data saves in your browser automatically  
⚠️ Only works on the computer where you open it  

---

## OPTION B: HOST ONLINE FREE (Recommended — Access From Anywhere)

This makes your dashboard accessible from any phone, laptop, or office computer worldwide.

### Step 1: Create a free GitHub account
1. Go to **https://github.com** → Sign Up (free)
2. Remember your username and password

### Step 2: Create a new repository
1. Click the **+** button (top right) → "New repository"
2. Name it: `royale-dashboard`
3. Set to **Public** (required for free hosting)
4. Click **"Create repository"**

### Step 3: Upload your files
1. On the new repo page, click **"uploading an existing file"**
2. Drag and drop all 3 files: `index.html`, `style.css`, `app.js`
3. Click **"Commit changes"**

### Step 4: Enable free hosting (GitHub Pages)
1. Click **Settings** tab in your repository
2. Click **Pages** in the left menu
3. Under "Source", select **"Deploy from a branch"**
4. Under "Branch", select **"main"** → **"/ (root)"**
5. Click **Save**

### Step 5: Get your URL
- After 2-3 minutes, your dashboard will be live at:
  **`https://YOUR-USERNAME.github.io/royale-dashboard/`**

✅ Accessible from anywhere in the world  
✅ Completely free (no monthly cost)  
✅ Professional URL you can share with your team  
✅ HTTPS secure connection  

---

## OPTION C: HOST ON YOUR WINDOWS SERVER 2019

If you want it on your own server:

### Install IIS (Windows Web Server)
1. Open **Server Manager** → "Add Roles and Features"
2. Select **"Web Server (IIS)"** → Install
3. Copy your 3 files to: `C:\inetpub\wwwroot\royale\`
4. Access via: `http://YOUR-SERVER-IP/royale/`

To make it accessible from the internet:
- Ask your internet provider for a **static IP**
- Open **port 80** in your router/firewall
- Or use a free domain via **https://duckdns.org**

---

## HOW TO USE THE DASHBOARD

### Uploading Daily Sales Reports

Your Excel file should ideally have these columns (names don't have to match exactly — you'll map them during upload):

| Column | What It Means |
|--------|---------------|
| Date | Sale date (DD/MM/YYYY or YYYY-MM-DD) |
| SO Name | Name of the Sales Officer |
| ASM Name | Area Sales Manager |
| RSM Name | Regional Sales Manager |
| State | State where sale happened |
| Distributor | Distributor name |
| SKU | SKU code (e.g., "ROYCTC100") |
| Product | Product name (e.g., "Royale CTC 100gm") |
| Qty (Kgs) | Quantity sold in kilograms |
| Amount (₹) | Sale value in rupees |

When you upload, the system will show a **column mapper** where you match your file's columns to these fields — you only need to do this once per file format.

### Sales Verification Workflow

For each distributor, each month:

1. **Upload opening stock** (1st of month) → Upload Data → Distributor Stock Report
2. **Upload daily sales** throughout month → Upload Data → Daily Sale Report
3. **Upload SS billing** to distributor → Upload Data → Super Stockist Billing
4. **Upload closing stock** (15th of month) → Upload Data → Distributor Stock Report
5. Go to **Sales Verification** → Select distributor & month → Run Verification

The system shows you: Expected Stock vs Actual Stock, with ✅ Match / ⚠️ Minor Variance / ❌ Discrepancy for each SKU.

### Payment Tracking Workflow

1. Go to **Payment Tracking** → **"+ Add Payment / Ledger Entry"**
2. Add **Opening Balance** for each distributor (what they owed at the start)
3. When SS billing is uploaded, bills are **automatically added** to the distributor ledger
4. When distributor pays, add a **Payment Received** entry
5. Dashboard shows: Total Due, Aging (0-30d / 31-60d / 60d+), Average Payment Days

---

## DATA SAFETY

- All data is stored securely in your browser's local storage
- Data does NOT go to any external server (completely private)
- To back up your data: the system auto-exports when you use "Export ↓" buttons
- Tip: Export your tables monthly as Excel backups

---

## EXCEL FILE TIPS

For best results, prepare your daily sales Excel with:
- Row 1 = Column headers
- One row per sale transaction
- Dates in DD/MM/YYYY format
- Numbers without commas (e.g., 25.5 not 25,500)
- No merged cells
- No totals row at the bottom (the system calculates totals automatically)

---

## NEED HELP?

If anything is unclear, share the error message or screenshot and we can troubleshoot step by step.

Dashboard Version: 1.0 | Built for Royale CTC Tea
