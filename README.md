# 💼 Salary Slip Generator
### Professional PDF Salary Slip Generator from Excel Sheets

---

## 🚀 Quick Start

### Windows
1. Double-click **`install_and_run.bat`** (first time only — installs dependencies)
2. After that, use **`run.bat`** to launch
3. Login with default password: **`admin123`**

### Mac / Linux
```bash
chmod +x install_and_run.sh
./install_and_run.sh
```

---

## 📋 Requirements
- Python 3.8 or newer (https://python.org)
- Internet connection for first install (to download packages)
- Packages (auto-installed): `openpyxl`, `pandas`, `Pillow`, `reportlab`

---

## 🔐 Password Protection
- **Default password:** `admin123`
- Change it in **Settings** tab after login
- Password is stored as a SHA-256 hash (secure, never plain text)

---

## 📊 Excel Sheet Format

Your Excel salary sheet must have **column headers in Row 1**.  
See **`SAMPLE_Salary_Sheet_Template.xlsx`** for an example.

### Default Column Names (you can remap these in the app)

| Internal Field | Default Excel Column Name |
|----------------|--------------------------|
| Employee Name | Employee Name |
| Employee Code | Employee Code |
| Mobile Number | Mobile Number |
| Email | Email |
| Department | Department |
| Designation | Designation |
| Location | Location |
| PF No | PF No |
| UAN No | UAN No |
| PAN No | PAN No |
| Aadhar No | Aadhar No |
| Bank Name | Bank Name |
| Bank A/c No | Bank A/c No |
| Monthly Salary | Monthly Salary |
| Month | Month |
| Year | Year |
| Basic | Basic |
| Conveyance | Conveyance |
| House Rent Allowance | House Rent Allowance |
| Post Allowance | Post Allowance |
| Other Allowance | Other Allowance |
| Profession Tax | Profession Tax |
| Provident Fund | Provident Fund |
| ESIC Deduction | ESIC Deduction |
| Other Deduction | Other Deduction |
| Month Days | Month Days |
| Weekly Off | Weekly Off |
| Holidays | Holidays |
| Present Days | Present Days |
| Pay Days | Pay Days |
| Leave Without Pay | Leave Without Pay |

---

## 🏢 Company Customization

In the **Company Info** tab, you can:
- ✅ Set your **Company Name**
- ✅ Set your **Company Address**
- ✅ Upload your **Company Logo** (PNG/JPG)
- ✅ Pick a custom **Accent Color** for PDF headers

---

## 📋 Column Mapping

If your Excel uses different column names:
1. Go to **Column Mapping** tab
2. Type the exact header name from your Excel file
3. Click **Save Column Mapping**

---

## 🖨️ Generating Slips

1. Go to **Generate Slips** tab
2. Click **Browse Excel** → select your salary sheet
3. Click **Load / Refresh**
4. Select employees (double-click or Space bar to toggle)
5. Set output folder
6. Click **Generate Selected PDFs** or **Generate All**

PDFs are saved as: `{EmpCode}_{Name}_{Month-Year}.pdf`

---

## 📁 Data Storage

App settings are saved at: `~/.salary_slip_app/config.json`  
This includes company info, column mappings, and hashed password.

---

## 📱 Sending Slips via WhatsApp

1. Add a **Mobile Number** column to your Excel sheet (10-digit number, e.g. `9812345678`).
2. In **Generate Slips**, each row has a **💬 Send** link in the WhatsApp column — click it to open a pre-filled WhatsApp chat for that employee.
3. To message several people at once, select rows and click **📱 WhatsApp Selected** — chats open one every 2 seconds so you don't get flooded with tabs.
4. Click **Send** inside each WhatsApp tab to actually deliver the message, and attach the generated PDF manually (WhatsApp Web doesn't allow auto-attaching files from outside the browser).
5. Default country code is **91** (India) — change it by editing `whatsapp_country_code` in `~/.salary_slip_app/config.json`. Numbers that already include a country code are left as-is.

> Note: this uses WhatsApp's free "click-to-chat" links (`wa.me`). It opens WhatsApp Web/Desktop using whichever number is already logged in on your computer — there's no fully automatic "bulk send" or delivery-status tracking without signing up for the official WhatsApp Business Cloud API.

---

## 📧 Sending Slips via Email (fully automatic)

Unlike WhatsApp, email **can** be sent fully automatically with the PDF attached — no manual clicking needed.

### 1. Add an Email column
Add an **Email** column to your Excel sheet (already included in the updated `SAMPLE_Salary_Sheet_Template.xlsx`).

### 2. Configure your sending account
Go to **📧 Email Settings** in the app:
- **Your Email Address** — the account slips will be sent *from*
- **Sender Display Name** — optional, e.g. "RAJ PATH INFRACON HR"
- **Email Password / App Password** — see note below
- **SMTP Server / Port** — defaults to `smtp.gmail.com` / `587` for Gmail

Click **🔌 Test Connection** to confirm login works, then **💾 Save Settings**.

#### Gmail users — you need an "App Password"
Gmail blocks normal password logins for apps. To get an App Password:
1. Go to your [Google Account → Security](https://myaccount.google.com/security)
2. Turn on **2-Step Verification** (required first)
3. Go to **App Passwords**, choose "Mail", generate a password
4. Copy the 16-character code and paste it into **Email Password** in the app (not your real Gmail password)

#### Outlook / Office 365 / other providers
Most other providers (Outlook, Yahoo, your company mail server) work with your normal email password and their own SMTP server/port — check with your provider/IT if unsure (commonly `smtp.office365.com`, port `587`).

### 3. Customize the message (optional)
Still under **📧 Email Settings**, edit the **Subject** and **Body** template. Placeholders available: `{employee_name}` `{month_year}` `{net_salary}` `{company_name}`.

### 4. Send
In **Generate Slips**:
- Click **📧 Send** next to a single employee's row to email just that one slip.
- Select multiple rows and click **📧 Email Selected**, or click **📧 Email All** to send to everyone loaded.
- The app generates each PDF (if not already generated) and emails it as an attachment automatically. Each row's status updates to ✅ Sent or ❌ Failed, and a summary is shown when done.

---

## ❓ Troubleshooting

**"No module named tkinter"**  
→ Install tkinter: `sudo apt install python3-tk` (Linux)  
→ On Windows/Mac, tkinter comes with Python automatically.

**PDF not generating?**  
→ Check the output folder has write permission  
→ Ensure earnings columns have numeric values (not text)

---

*Generated slips match the RAJ PATH INFRACON format and can be customized for any company.*
