# 💧 Water Bill Notice Sender

A fully **client-side** web application for the **Thane Municipal Corporation (ठाणे महानगरपालिका)** — Kalwa Ward Committee.

Upload an Excel file of unpaid water bill consumers and send personalized **Marathi notice messages** via **WhatsApp** — directly from the browser, no server required.

🌐 **Live App:** [Click here to use](https://gokuforever.github.io/Notice/)

---

## ✨ Features

- 📂 **Excel Upload** — drag & drop `.xlsx` / `.xls` files (powered by [SheetJS](https://sheetjs.com/))
- ✅ **Phone Validation** — validates Indian mobile numbers (10-digit, starts with 6–9)
- 📝 **Marathi Notice Generation** — fills the official notice template per consumer
- 📄 **Print Notice as PDF** — creates an A4 notice with the supplied signature; use the browser print dialog's Save as PDF option
- 👁 **Notice Preview** — preview the message before sending
- 💬 **WhatsApp Send** — opens WhatsApp with the prefilled notice (no API needed)
- 📤 **Send All Notices** — bulk send with delay between each
- ⬇️ **Export Invalid Numbers** — download invalid rows as Excel for manual follow-up
- 🔍 **Search & Filter** — live search + valid/invalid filter
- 📱 **Mobile-friendly** — responsive dark UI, large buttons
---

## 📋 Required Excel Columns

Your Excel file must have the following column headers (exact spelling):

| Column | Description |
|--------|-------------|
| `Customer Name` | Full name of the consumer |
| `Address` | Consumer's address |
| `Block No.` | Recovery block number |
| `Consumer No` | Water connection consumer number |
| `Pending Amount` | Current water bill demand (₹) |
| `Previous Due Amount` | मागील थकबाकी (₹); optional, defaults to ₹0 |
| `Consumer Mobile No` | 10-digit Indian mobile number |

`Property No.` is also recognized when present, but is optional. The printed notice shows this field as blank when it is missing.

---

## 🚀 How to Use

1. Open the app in any browser (desktop or mobile)
2. Upload your Excel file
3. Review the preview table — invalid numbers are highlighted in red
4. Click **Send WhatsApp** per row, or **Send All Notices** for bulk sending
5. Review the notice in the preview, save/print the PDF, then continue to the consumer's WhatsApp Web chat; the notice text is pre-filled
6. Export invalid numbers for manual follow-up
7. In WhatsApp Web, attach the saved PDF with **Attach → Document**. Browsers do not allow the app to attach local files automatically.

---

## 🛠️ Tech Stack

- Pure **HTML + CSS + JavaScript** — no frameworks
- [SheetJS (xlsx.js)](https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js) for Excel parsing
- WhatsApp Web chat links with the recipient's number and prefilled notice text
- Hosted on **GitHub Pages**

---

## 📄 License

For internal government/municipal use — Thane Municipal Corporation, Kalwa Prabhag Samiti.
