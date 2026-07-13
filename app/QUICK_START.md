# Frontend-Only LHR Pre-Alert - Quick Start

## What Changed?

✅ **All file processing happens in your browser - no backend needed!**

Previously: Upload files → Server processes → Email sent via SMTP  
Now: Upload files → Browser processes → Download files + Copy email

---

## Using the App

### Step 1: Upload Files
- Drag & drop **LHR Manifest (CSV)** file
- Drag & drop **T86 Excel** file
- Click "Process Files"

### Step 2: Upload HV Invoices (Optional)
- For each high-value shipment, upload the invoice file
- Files are stored locally (not sent anywhere)

### Step 3: Review Email Draft
- See automatically generated email with:
  - Editable MAWB, Flight Number, ETA
  - LM Carrier Distribution table
  - Pre-filled recipient list

### Step 4: Download & Send
Two options:

**Option A: Download Files First, Then Email**
1. Click **⬇️ Download** next to each file
   - `Delivery_Manifest_{MAWB}.xlsx`
   - `LHR_MANIFEST_{MAWB}.xlsx`
   - `{AWB}_INVOICE.xlsx` (for each HV shipment)
2. Or click **📥 Download All Attachments** to get everything

**Option B: Copy Email & Manual Send**
1. Click **📋 Copy Email Content to Clipboard**
2. Open your email client (Outlook, Gmail, etc.)
3. Paste the email content
4. Manually attach the downloaded Excel files
5. Add your recipient emails from the suggested list
6. Send!

---

## Download Button Features

| Button | Function |
|--------|----------|
| ⬇️ Download (Delivery Manifest) | Download delivery manifest Excel file |
| ⬇️ Download (LHR Manifest) | Download LHR manifest Excel file |
| ⬇️ Download (Invoice) | Download individual invoice for HV shipment |
| 📥 Download All Attachments | Download all files with automatic staggering |
| 📋 Copy Email Content | Copy email text to clipboard for manual send |

---

## Email Modal (New)

When you click **✉️ Send**, you'll see:

1. **Subject Line** - Auto-generated, copy this to your email
2. **Recommended Recipients** - List of AJWW + XINDUS team
3. **Two Action Buttons:**
   - 📋 Copy Email Content (for manual email client)
   - 📥 Download All Attachments (save all files to computer)
4. **Close Button** - Return to email draft

---

## Technical Details

- ✅ No backend server
- ✅ No email sending API
- ✅ No SMTP configuration needed
- ✅ All files processed in browser memory
- ✅ No data sent to any server
- ✅ Works offline after page loads

---

## Tips

1. **Edit Before Copying** - Make any changes to the email draft before clicking copy
2. **Download First** - Download all files before closing the app
3. **Manual Attach** - Remember to manually attach the Excel files in your email
4. **Recipients** - Copy the recipient list from the modal to your email

---

## Browser Support

Works in all modern browsers:
- Chrome / Edge (recommended)
- Firefox
- Safari
- Opera

Requires JavaScript enabled (it's enabled by default).

---

## Files Generated

All files are created automatically from your uploaded data:

| File | Created From | Contains |
|------|--------------|----------|
| Delivery_Manifest_{MAWB}.xlsx | T86 Excel + LHR CSV | Carrier bag assignments |
| LHR_MANIFEST_{MAWB}.xlsx | LHR CSV (cleaned) | Manifest data without CSV formatting |
| {AWB}_INVOICE.xlsx | Your uploaded file | Invoice for HV shipment |

---

**Ready to use! Upload your files and get started.** 🚀

