# 💧 Water Bill Notice Sender

A fully **client-side** web application for the **Thane Municipal Corporation (ठाणे महानगरपालिका)** — Kalwa Ward Committee.

Upload an Excel file of unpaid water bill consumers and send personalized **Marathi notice messages** via **WhatsApp** — directly from the browser, no server required.

🌐 **Live App:** [Click here to use](https://gokuforever.github.io/Notice/)

---

## ✨ Features

- 📂 **Excel Upload** — drag & drop `.xlsx` / `.xls` files (powered by [SheetJS](https://sheetjs.com/))
- ✅ **Phone Validation** — validates Indian mobile numbers (10-digit, starts with 6–9)
- 📝 **Marathi Notice Generation** — fills the official notice template per consumer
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
| `Pending Amount` | Outstanding water bill amount (₹) |
| `Consumer Mobile No` | 10-digit Indian mobile number |

---

## 🚀 How to Use

1. Open the app in any browser (desktop or mobile)
2. Upload your Excel file
3. Review the preview table — invalid numbers are highlighted in red
4. Click **Send WhatsApp** per row, or **Send All Notices** for bulk sending
5. In WhatsApp, just press **Send** — the notice is pre-filled
6. Export invalid numbers for manual follow-up

---

## 🛠️ Tech Stack

- Pure **HTML + CSS + JavaScript** — no frameworks
- [SheetJS (xlsx.js)](https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js) for Excel parsing
- [WhatsApp `wa.me` links](https://faq.whatsapp.com/425247423114725) for message sending
- Hosted on **GitHub Pages**

---

## 📄 License

For internal government/municipal use — Thane Municipal Corporation, Kalwa Prabhag Samiti.
