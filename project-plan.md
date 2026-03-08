Build a fully client-side web application using HTML, CSS, and JavaScript that runs entirely in the browser without any backend server.

OBJECTIVE
Create a mobile-friendly website where a user can upload an Excel file containing consumer details and automatically generate personalized notice messages for each consumer. The notices should be sent directly as WhatsApp messages using the user's WhatsApp app.

The system must work completely in the browser and should not require any server, database, or WhatsApp API.

MAIN USE CASE
A municipal office staff member uploads an Excel file containing consumer details. The system reads the Excel data and generates a formatted Marathi notice message for each consumer. The user can then click a button to open WhatsApp with the notice message prefilled for that consumer.

FEATURES

1. Excel Upload
   Provide a file upload input to upload an Excel file (.xls or .xlsx).

Use the SheetJS (xlsx.js) library to read the Excel file in the browser.

Convert the Excel rows into JSON objects.

Expected Excel columns:

Name
Address
BlockNumber
ConsumerNumber
PendingAmount
MobileNumber

The system should handle extra spaces and blank rows safely.

2. Data Parsing and Preview

After uploading the Excel file:

Display all records in a preview table.

Columns in the table:

Name
Address
Consumer Number
Pending Amount
Mobile Number
Status
Action

The table should support long addresses without breaking layout.

Use wrapped text for the Address column.

3. Phone Number Validation

Before enabling WhatsApp sending, validate the phone numbers.

Rules for Indian mobile numbers:

* Must contain 10 digits
* Must start with 6, 7, 8, or 9

If the number is invalid:

* Highlight the row in red
* Show status: "Invalid Mobile Number"
* Disable the WhatsApp button

If valid:

Automatically convert the number to international format.

Example conversions:

9876543210 → 919876543210
+919876543210 → 919876543210

Show status: "Valid"

4. Notice Message Generation

For each consumer, dynamically generate a Marathi notice message based on the following template.

NOTICE TEMPLATE

नोटीस

प्रति,
{{name}}
{{address}}

वसुली ब्लॉक क्र :- {{block}}
संयोजन ग्राहक क्रमांक :- {{consumerNumber}}
पाणी बिल थकबाकी रक्कम :- ₹{{pendingAmount}}

विषय :- पाणी बिलाच्या थकबाकीबाबत.

महोदय/महोदया,

सन 2025-26 आर्थिक वर्षातील पाणी बिल आपल्या सदनिकेस बजाविण्यात आले आहे. अद्याप सदर बिलाची रक्कम आपण महापालिकेकडे जमा केलेली नाही.

ही नोटीस प्राप्त झाल्यानंतर 3 दिवसांच्या आत चालू मागणी व थकबाकी महापालिकेकडे जमा करावी.

अन्यथा महाराष्ट्र महानगरपालिका अधिनियम अंतर्गत कोणतीही पूर्वसूचना न देता पाणी कनेक्शन खंडीत करण्यात येईल.

पाणी पुरवठा विभाग
कळवा प्रभाग समिती
ठाणे महानगरपालिका

Replace placeholders with Excel values.

Ensure addresses support multi-line formatting and do not break the message layout.

5. WhatsApp Message Sending (No API)

Each row should contain a "Send WhatsApp" button.

When clicked:

Generate the notice message for that consumer.

Open WhatsApp using the wa.me URL format with a prefilled message.

Example:

https://wa.me/919876543210?text=<encoded_notice_message>

The message should open inside WhatsApp so the user only needs to press the send button.

6. Bulk Sending Option

Provide a button:

"Send All Notices"

When clicked:

Loop through all valid numbers and open WhatsApp sequentially with prefilled messages.

Skip rows with invalid numbers.

7. Export Invalid Numbers

Add a feature:

"Export Invalid Numbers"

This should download an Excel file containing rows where mobile numbers are invalid so that staff can contact those consumers manually.

8. Mobile Friendly Interface

The tool will primarily be used on mobile phones.

Requirements:

* Fully responsive layout
* Large buttons
* Simple step-by-step interface
* Clean table view
* Smooth scrolling

9. UI Layout

Header

Water Bill Notice Sender

Section 1
Upload Excel File

Section 2
Preview Consumer Records

Section 3
Send Notices

Example table layout:

| Name          | Consumer No | Pending Amount | Mobile     | Status | Action        |
| ------------- | ----------- | -------------- | ---------- | ------ | ------------- |
| ABC Apartment | 12345       | 2500           | 9876543210 | Valid  | Send WhatsApp |

Action button text:

Send WhatsApp

10. Error Handling

Handle the following cases:

* No Excel uploaded
* Empty rows
* Invalid numbers
* Missing columns
* Large Excel files

Display clear user-friendly messages.

11. Libraries to Use

SheetJS (xlsx.js) for Excel parsing

Use only client-side libraries.

No backend frameworks.

12. Code Structure

Organize the code into modular JavaScript functions:

readExcelFile()

parseExcelData()

validatePhoneNumber()

formatPhoneNumber()

generateNoticeMessage()

sendWhatsAppMessage()

renderPreviewTable()

exportInvalidNumbers()

The final output should be a single HTML page with embedded JavaScript that can run locally by simply opening the HTML file in any browser.

The application must work well on both desktop and mobile browsers.
