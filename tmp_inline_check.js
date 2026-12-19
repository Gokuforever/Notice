
// =============================================
//  STATE
// =============================================
let consumers = [];         // all parsed rows
let filteredIndices = [];   // indices into consumers[] currently shown

// =============================================
//  readExcelFile() — called on file input change
// =============================================
function readExcelFile(file) {
  if (!file) return;
  const allowed = ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                   'application/vnd.ms-excel', ''];
  const ext = file.name.split('.').pop().toLowerCase();
  if (!['xlsx','xls'].includes(ext)) {
    showToast('❌ कृपया .xlsx किंवा .xls फाइल अपलोड करा.', 'error');
    return;
  }
  if (file.size > 10 * 1024 * 1024) {
    showToast('❌ फाइल 10 MB पेक्षा मोठी आहे. कृपया लहान फाइल वापरा.', 'error');
    return;
  }

  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      const data = new Uint8Array(e.target.result);
      const wb = XLSX.read(data, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
      parseExcelData(rows);
    } catch (err) {
      showToast('❌ Excel वाचता आली नाही. फाइल योग्य आहे का ते तपासा.', 'error');
      console.error(err);
    }
  };
  reader.readAsArrayBuffer(file);
}

function downloadSampleExcel() {
  if (typeof ExcelJS === 'undefined') {
    showToast('❌ Sample Excel library load झाली नाही. इंटरनेट तपासून पुन्हा प्रयत्न करा.', 'error');
    return;
  }
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Water Bill Notice Sender';
  workbook.subject = 'Sample consumer upload template';
  const sheet = workbook.addWorksheet('Consumers', { views: [{ state: 'frozen', ySplit: 1 }] });
  const headers = ['Sr.No', 'Consumer No', 'Customer Name', 'Consumer Mobile No', 'Address', 'Conn. SubType', 'Zone', 'Block No.', 'Pending Amount', 'Previous Due Amount'];
  sheet.addRow(headers);
  sheet.addRows([
    [1, 'SAMPLE-001', 'SAMPLE - Replace before sending', '', 'Sample Road, Kalwa', 'Chawl/Slum', 7, 149, 975, 500],
    [2, 'SAMPLE-002', 'Sample Consumer 2', '', 'Sample Address, Kalwa', 'Building/Bungalow', 7, 149, 1250, 0],
    [3, 'SAMPLE-003', 'Sample Consumer 3', '', 'Sample Address, Kalwa', 'Chawl/Slum', 7, 149, 800, 250]
  ]);
  sheet.columns = [
    { width: 9 }, { width: 17 }, { width: 26 }, { width: 19 }, { width: 36 },
    { width: 18 }, { width: 10 }, { width: 12 }, { width: 16 }, { width: 20 }
  ];
  sheet.getRow(1).height = 38;
  sheet.eachRow((row, rowNumber) => {
    row.alignment = { vertical: 'middle', horizontal: rowNumber === 1 ? 'center' : 'left', wrapText: true };
    row.eachCell({ includeEmpty: true }, cell => {
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFD1D9E6' } },
        left: { style: 'thin', color: { argb: 'FFD1D9E6' } },
        bottom: { style: 'thin', color: { argb: 'FFD1D9E6' } },
        right: { style: 'thin', color: { argb: 'FFD1D9E6' } }
      };
      if (rowNumber === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF344563' } };
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      } else {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowNumber % 2 ? 'FFF3F6FA' : 'FFFFFFFF' } };
        cell.font = { name: 'Arial', size: 10, color: { argb: 'FF243247' } };
      }
    });
  });
  sheet.autoFilter = { from: 'A1', to: 'J4' };
  sheet.getRow(2).height = 32;
  sheet.getRow(3).height = 32;
  sheet.getRow(4).height = 32;
  workbook.xlsx.writeBuffer().then(buffer => {
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = 'ConsumerDetails_Sample.xlsx';
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
    showToast('✅ Sample Excel डाउनलोड झाले. नमुना क्रमांक/मोबाइल पाठवण्यापूर्वी बदला.', 'success');
  }).catch(error => {
    console.error(error);
    showToast('❌ Sample Excel तयार करता आली नाही.', 'error');
  });
}

// =============================================
//  parseExcelData() — validate & normalize rows
// =============================================
function parseExcelData(rows) {
  if (!rows || rows.length === 0) {
    showToast('⚠️ Excel फाइल रिकामी आहे किंवा डेटा नाही.', 'error');
    return;
  }

  // Normalize key names — maps all possible variants to internal keys
  // Supports both original plan names AND actual Excel column names
  const COL_ALIAS = {
    // name
    'customername': 'name',
    'name': 'name',
    'consumername': 'name',
    'holdername': 'name',
    // address
    'address': 'address',
    // block
    'blockno': 'block',
    'blockno.': 'block',
    'blocknumber': 'block',
    'block': 'block',
    // consumer number
    'consumerno': 'consumerNumber',
    'consumerno.': 'consumerNumber',
    'consumernumber': 'consumerNumber',
    'consumercode': 'consumerNumber',
    // property / assessment number (not present in every workbook)
    'propertyno': 'propertyNumber',
    'propertynumber': 'propertyNumber',
    'malmattakramank': 'propertyNumber',
    'assessmentno': 'propertyNumber',
    // pending amount
    'pendingamount': 'pendingAmount',
    'pending': 'pendingAmount',
    'amount': 'pendingAmount',
    'dueamount': 'pendingAmount',
    'outstandingamount': 'pendingAmount',
    // previous due (मागील थकबाकी)
    'previousdueamount': 'previousDueAmount',
    'previousdue': 'previousDueAmount',
    'previousdues': 'previousDueAmount',
    'previousoutstandingamount': 'previousDueAmount',
    'magilthakbaki': 'previousDueAmount',
    // mobile
    'consumermobileno': 'mobile',
    'mobilenumber': 'mobile',
    'mobileno': 'mobile',
    'mobile': 'mobile',
    'phone': 'mobile',
    'phonenumber': 'mobile',
    'contactno': 'mobile',
  };

  consumers = [];
  let skipped = 0;

  rows.forEach((row, idx) => {
    // Normalize keys → strip spaces, lowercase, map aliases to internal field names
    const mapped = {};
    Object.keys(row).forEach(k => {
      const key = k.trim().toLowerCase().replace(/[\s\.\-_]/g, '');
      const alias = COL_ALIAS[key];
      if (alias) mapped[alias] = String(row[k]).trim();
    });

    // Skip rows that are almost entirely empty
    const hasData = mapped.name || mapped.consumerNumber || mapped.mobile;
    if (!hasData) { skipped++; return; }

    const raw = {
      name:           mapped['name'] || '',
      address:        mapped['address'] || '',
      block:          mapped['block'] || '',
      consumerNumber: mapped['consumerNumber'] || '',
      propertyNumber: mapped['propertyNumber'] || '',
      pendingAmount:  mapped['pendingAmount'] || '',
      previousDueAmount: mapped['previousDueAmount'] || '',
      mobileRaw:      mapped['mobile'] || '',
    };

    // Skip clearly blank rows
    if (!raw.name && !raw.mobileRaw && !raw.consumerNumber) { skipped++; return; }

    const validation = validatePhoneNumber(raw.mobileRaw);
    consumers.push({
      ...raw,
      mobileFormatted: validation.valid ? formatPhoneNumber(raw.mobileRaw) : raw.mobileRaw,
      isValid: validation.valid,
      validationMsg: validation.msg,
      sent: false,
      rowNum: idx + 2
    });
  });

  if (consumers.length === 0) {
    showToast('⚠️ कोणताही वैध डेटा सापडला नाही. Columns तपासा.', 'error');
    return;
  }

  if (skipped > 0) {
    showToast(`ℹ️ ${skipped} रिकाम्या/अवैध ओळी वगळल्या.`, 'info');
  }

  renderPreviewTable();
  updateStats();
  showSections();
  showToast(`✅ ${consumers.length} records लोड झाले.`, 'success');
}

// =============================================
//  validatePhoneNumber()
// =============================================
function validatePhoneNumber(raw) {
  if (!raw || raw === '') return { valid: false, msg: 'Mobile number missing' };
  // Remove formatting characters
  let cleaned = String(raw).replace(/[\s\-\(\)\.\+]/g, '');
  // Strip country code: +91, 0091, or leading 91 (12-digit)
  if (cleaned.startsWith('0091')) cleaned = cleaned.slice(4);
  else if (cleaned.startsWith('91') && cleaned.length === 12) cleaned = cleaned.slice(2);
  // Must be exactly 10 digits
  if (!/^\d{10}$/.test(cleaned)) return { valid: false, msg: 'Must be 10 digits' };
  // Must start with 6, 7, 8, or 9
  if (!/^[6-9]/.test(cleaned)) return { valid: false, msg: 'Must start with 6-9' };
  return { valid: true, msg: 'Valid', cleaned };
}

// =============================================
//  formatPhoneNumber()
// =============================================
function formatPhoneNumber(raw) {
  let cleaned = String(raw).replace(/[\s\-\(\)\.\+]/g, '');
  if (cleaned.startsWith('0091')) cleaned = cleaned.slice(4);
  else if (cleaned.startsWith('91') && cleaned.length === 12) cleaned = cleaned.slice(2);
  return '91' + cleaned;
}

// =============================================
//  generateNoticeMessage()
// =============================================
function generateNoticeMessage(consumer) {
  const totalDue = sumAmounts(consumer.previousDueAmount, consumer.pendingAmount);
  return `नोटीस

प्रति,
${consumer.name}
${consumer.address}

वसुली ब्लॉक क्र :- ${consumer.block}
संयोजन ग्राहक क्रमांक :- ${consumer.consumerNumber}
मागील थकबाकी :- ₹${consumer.previousDueAmount || '0'}
चालू मागणी :- ₹${consumer.pendingAmount}
एकूण येणे रक्कम :- ₹${totalDue}

विषय :- पाणी बिलाच्या थकबाकीबाबत.

महोदय/महोदया,

सन 2026-27 आर्थिक वर्षातील पाणी बिल आपल्या सदनिकेस बजाविण्यात आले आहे. अद्याप सदर बिलाची रक्कम आपण महापालिकेकडे जमा केलेली नाही.

ही नोटीस प्राप्त झाल्यानंतर 3 दिवसांच्या आत चालू मागणी व थकबाकी महापालिकेकडे जमा करावी.

अन्यथा महाराष्ट्र महानगरपालिका अधिनियम अंतर्गत कोणतीही पूर्वसूचना न देता पाणी कनेक्शन खंडीत करण्यात येईल.

पाणी पुरवठा विभाग
कळवा प्रभाग समिती
ठाणे महानगरपालिका`;
}

function sumAmounts(previousDue, currentDue) {
  const parseAmount = value => {
    const normalized = String(value ?? '').replace(/[₹,\s]/g, '');
    if (!normalized) return 0;
    const amount = Number(normalized);
    return Number.isFinite(amount) ? amount : null;
  };
  const previous = parseAmount(previousDue);
  const current = parseAmount(currentDue);
  if (previous === null || current === null) return 'माहिती उपलब्ध नाही';
  return (previous + current).toLocaleString('en-IN', { maximumFractionDigits: 2 });
}

  // Open a review page first; users can inspect, save as PDF, then continue to WhatsApp Web.
function printNoticePDF(index) {
  const c = consumers[index];
  if (!c) return;
  const printWindow = window.open('about:blank', 'noticeWhatsAppFlow');
  if (!printWindow) {
    showToast('❌ PDF तयार करण्यासाठी popup परवानगी द्या.', 'error');
    return;
  }
  const esc = value => escHtml(value || '—').replace(/\n/g, '<br>');
  const now = new Date();
  const date = now.toLocaleDateString('en-IN', { day: '2-digit', month: '2-digit', year: 'numeric' });
  const totalDue = sumAmounts(c.previousDueAmount, c.pendingAmount);
  const whatsappHref = `https://web.whatsapp.com/send?phone=${c.mobileFormatted}&text=${encodeURIComponent(generateNoticeMessage(c))}`.replace(/&/g, '&amp;');
  printWindow.document.open();
  printWindow.document.write(`<!DOCTYPE html><html lang="mr"><head><meta charset="UTF-8"><title>Notice - ${esc(c.consumerNumber)}</title>
    <base href="${new URL('.', window.location.href).href}"><link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Devanagari:wght@400;500;600;700&display=swap" rel="stylesheet">
    <style>
      @page{size:A4;margin:15mm 16mm}*{box-sizing:border-box}body{font-family:'Noto Sans Devanagari',serif;color:#111;font-size:11pt;line-height:1.45;margin:0}
      .head{text-align:center;border-bottom:2px solid #222;padding:0 0 10px;margin-bottom:12px;position:relative}.head h1{font-size:21pt;margin:0;font-weight:700}.head h2{font-size:15pt;margin:0}.head p{font-size:9.5pt;margin:2px 0}.head .emblem{position:absolute;left:0;top:2px;width:62px;height:68px;object-fit:contain}
      .meta{display:flex;justify-content:space-between;font-size:10pt;margin:10px 0 20px}.title{text-align:center;font-weight:700;font-size:19pt;text-decoration:underline;margin:4px 0 0}.subtitle{text-align:center;margin:0 0 22px;font-size:10.5pt}
      .recipient{min-height:60px;white-space:normal}.recipient .name,.recipient .address{display:block;font-weight:700;border-bottom:1px dashed #777;padding:3px 0}.account{width:48%;margin:8px 0 15px auto;border-collapse:collapse;font-size:10.5pt}.account td{padding:2px 4px;vertical-align:top}.account td:last-child{font-weight:600;min-width:110px}.subject{font-weight:600;margin:12px 0}.bodycopy p{text-indent:28px;margin:9px 0;text-align:justify}.closing{display:flex;justify-content:flex-end;margin-top:18px;page-break-inside:avoid}.signblock{width:260px;text-align:right;font-weight:600;line-height:1.45}.signblock img{display:block;width:125px;height:48px;object-fit:contain;margin:0 30px 0 auto}.foot{font-size:8.5pt;margin-top:20px;padding-top:4px}
      .review-actions{display:flex;justify-content:center;gap:12px;margin:18px auto;position:sticky;top:8px}.review-actions button,.review-actions a{font:600 14px Arial;padding:12px 18px;border:0;border-radius:6px;background:#146c43;color:white;cursor:pointer;text-decoration:none}.review-actions .save{background:#155eab}.review-help{text-align:center;font:13px Arial;color:#333;margin:8px auto 18px}.paper{max-width:760px;margin:0 auto;background:white;padding:15mm 16mm;box-shadow:0 2px 16px #999}
      @media print{body{print-color-adjust:exact;-webkit-print-color-adjust:exact;background:white}.review-actions,.review-help{display:none}.paper{max-width:none;margin:0;padding:0;box-shadow:none}}
    </style></head><body><div class="review-actions"><button class="save" onclick="window.print()">1. Save / Print PDF</button><a href="${whatsappHref}" target="_self" onclick="try{if(window.opener)window.opener.markNoticeSent(${index})}catch(e){}">2. Continue to WhatsApp Web</a></div><div class="review-help">नोटीस तपासून PDF जतन करा. WhatsApp Web उघडल्यानंतर Attach → Document मधून जतन केलेली PDF जोडा.</div><main class="paper">
    <header class="head"><img class="emblem" src="municipal-crest.png" alt="ठाणे महानगरपालिका चिन्ह"><h1>ठाणे महानगरपालिका</h1><p>महानगरपालिका भवन, डॉ. बाबासाहेब आंबेडकर रोड, पांचपाखाडी, ठाणे-४०० ६०२.</p><div>THE MUNICIPAL CORPORATION OF THE CITY OF THANE</div></header>
    <div class="meta"><span>वर्ष क्र./ठा.म.पा./<br>Ref./T. M. C./<br>क.प्र.स/पा.पु.अ./ जा.क्र.-</span><span>दि. ${date}</span></div>
    <div class="title">नोटीस</div><div class="subtitle">(पाणी बिल थकीत रकमेसाठी)</div>
    <section class="recipient">प्रति,<span class="name">${esc(c.name)}</span><span class="address">${esc(c.address)}${c.mobileRaw ? `<br>${esc(c.mobileRaw)}` : ''}</span></section>
    <table class="account"><tr><td>प्रभाग समिती</td><td>:- कळवा</td></tr><tr><td>वसुली ब्लॉक क्र.</td><td>:- ${esc(c.block)}</td></tr><tr><td>संयोजन ग्राहक क्रमांक</td><td>:- ${esc(c.consumerNumber)}</td></tr><tr><td>मागील थकबाकी</td><td>:- ₹${esc(c.previousDueAmount || '0')}</td></tr><tr><td>पाणी बिल थकबाकी रक्कम</td><td>:- ₹${esc(c.pendingAmount)}</td></tr><tr><td><strong>एकूण येणे रक्कम</strong></td><td>:- ₹${esc(totalDue)}</td></tr></table>
    <div class="subject">विषय :- पाणी बिलाच्या थकबाकीबाबत.</div>
    <div class="bodycopy"><p><strong>महोदय/महोदया,</strong></p><p>सन २०२६-२७ या आर्थिक वर्षाचे मालमत्ता कराचे देयक आपणांस बजाविण्यात आले आहे. तरी अद्यापपर्यंत मालमत्ता कराची रक्कम आपण महापालिकेकडे जमा केलेली नाही असे आढळून येते. अधिनियमातील तरतुदीनुसार मालमत्ता कराचे बिल हे मालमत्ता कराची मागणी आहे. यामुळे सदरची मालमत्ता कराची रक्कम वसूल करण्याकरिता अधिनियमातील तरतुदी अन्वये आपणास प्रत्यक्ष वॉरंट बजाविण्यात येऊन मिळकतीची जप्ती करण्यात येईल.</p><p>मुंबई प्रांतिक महानगरपालिका अधिनियमास महाराष्ट्र महानगरपालिका अधिनियम १० अन्वये केलेल्या सुधारणांनुसार मालमत्ता कराच्या मागणीपोटी देण्यात येणारी डिमांड नोटीसची तरतूद रद्द करण्यात आली आहे.</p><p>सबब या नोटीसद्वारे आपणांस सूचित करण्यात येते की मालमत्ता कराची रक्कम वसूल करण्याकरिता वरील कृती टाळण्यासाठी आपल्या मिळकतीचा मालमत्ता कर तीन दिवसांच्या आत महापालिकेकडे भरण्यात यावा. अन्यथा महापालिकेमार्फत देण्यात येणाऱ्या सेवा सुविधा (पाणी पुरवठा व इतर) कोणतीही पूर्वसूचना न देता खंडित करण्यात येतील, याची नोंद घ्यावी.</p></div>
    <div class="closing"><div class="signblock"><img src="sign-cropped.png" alt="स्वाक्षरी">उप अभियंता/कार्यकारी अभियंता<br>पाणी पुरवठा विभाग विभाग<br>कळवा प्रभाग समिती,<br>ठाणे महानगरपालिका, ठाणे.</div></div>
    <div class="foot">टीप :- उक्त रक्कमेची महापालिकेकडे भरणा केला असल्यास सदरची सूचना/नोटीस रद्द समजण्यात यावी.</div></main>
    <script>document.fonts.ready.then(()=>document.body.classList.add('ready'));<\/script></body></html>`);
  printWindow.document.close();
}

// =============================================
//  sendWhatsAppMessage()
// =============================================
function sendWhatsAppMessage(index) {
  const c = consumers[index];
  if (!c || !c.isValid) return;
  printNoticePDF(index);
}

function markNoticeSent(index) {
  const c = consumers[index];
  if (!c || !c.isValid) return;
  c.sent = true;
  if (_seqWaitingReturn && _seqQueue[_seqIdx] === index) {
    _seqSentCount++;
    document.getElementById('seqProgressText').textContent = `${_seqSentCount} / ${_seqQueue.length} पाठवले`;
    document.getElementById('seqProgressBar').style.width = Math.round((_seqSentCount / _seqQueue.length) * 100) + '%';
  }
  updateRowStatus(index);
}

// =============================================
//  renderPreviewTable()
// =============================================
function renderPreviewTable() {
  filteredIndices = consumers.map((_, i) => i);
  applyFilter();
}

function applyFilter() {
  const search = (document.getElementById('searchInput').value || '').toLowerCase();
  const filter = document.getElementById('filterSelect').value;

  filteredIndices = consumers
    .map((c, i) => ({ c, i }))
    .filter(({ c }) => {
      const matchSearch = !search ||
        c.name.toLowerCase().includes(search) ||
        c.mobileRaw.toLowerCase().includes(search) ||
        c.consumerNumber.toLowerCase().includes(search);
      const matchFilter =
        filter === 'all' ||
        (filter === 'valid' && c.isValid) ||
        (filter === 'invalid' && !c.isValid);
      return matchSearch && matchFilter;
    })
    .map(({ i }) => i);

  const tbody = document.getElementById('tableBody');
  if (filteredIndices.length === 0) {
    tbody.innerHTML = `<tr><td colspan="10"><div class="empty-state"><span class="icon">🔍</span><p>कोणताही record सापडला नाही.</p></div></td></tr>`;
    document.getElementById('mobileCards').innerHTML = `<div class="empty-state"><span class="icon">🔍</span><p>कोणताही record सापडला नाही.</p></div>`;
    return;
  }

  // Desktop table
  tbody.innerHTML = filteredIndices.map((ci, dispIdx) => {
    const c = consumers[ci];
    const rowClass = c.isValid ? (c.sent ? 'row-sent' : '') : 'row-invalid';
    const statusBadge = c.sent
      ? `<span class="badge badge-sent">✅ Sent</span>`
      : c.isValid
        ? `<span class="badge badge-valid">✔ Valid</span>`
        : `<span class="badge badge-invalid">✖ Invalid</span>`;
    const actionBtn = c.isValid
      ? `<div style="display:flex;gap:6px;flex-wrap:wrap;">
           <button class="btn-wa" onclick="sendWhatsAppMessage(${ci})">
             <img src="https://upload.wikimedia.org/wikipedia/commons/6/6b/WhatsApp.svg" width="14" height="14" alt=""> Send
           </button>
         </div>`
      : `<button class="btn btn-outline" style="padding:6px 10px;font-size:12px;opacity:0.5;" disabled>✖ Invalid</button>`;
    return `
      <tr class="${rowClass}" id="row-${ci}">
        <td style="color:var(--text-dim);font-size:12px;">${dispIdx + 1}</td>
        <td class="td-name">${escHtml(c.name)}</td>
        <td class="td-address">${escHtml(c.address)}</td>
        <td style="font-family:monospace;">${escHtml(c.consumerNumber)}</td>
        <td style="color:var(--text-muted);">${escHtml(c.block)}</td>
        <td class="td-amount">₹${escHtml(c.previousDueAmount || '0')}</td>
        <td class="td-amount">₹${escHtml(c.pendingAmount)}</td>
        <td class="td-mobile">${escHtml(c.mobileRaw)}</td>
        <td>${statusBadge}</td>
        <td>${actionBtn}</td>
      </tr>`;
  }).join('');

  // Mobile cards
  document.getElementById('mobileCards').innerHTML = filteredIndices.map((ci, dispIdx) => {
    const c = consumers[ci];
    const cardClass = !c.isValid ? 'card-invalid' : (c.sent ? 'card-sent' : '');
    const statusBadge = c.sent
      ? `<span class="badge badge-sent">✅ Sent</span>`
      : c.isValid
        ? `<span class="badge badge-valid">✔ Valid</span>`
        : `<span class="badge badge-invalid">✖ ${escHtml(c.validationMsg)}</span>`;
    const actionBtn = c.isValid
      ? `<button class="btn-wa" onclick="sendWhatsAppMessage(${ci})" style="flex:1;justify-content:center;padding:13px;">
           <img src="https://upload.wikimedia.org/wikipedia/commons/6/6b/WhatsApp.svg" width="16" height="16" alt=""> Send WhatsApp
         </button>`
      : `<button class="btn btn-outline" style="flex:1;justify-content:center;padding:13px;opacity:0.5;" disabled>✖ Invalid Number</button>`;
    return `
      <div class="c-card ${cardClass}" id="card-${ci}">
        <div class="c-card-header">
          <div class="c-card-name">${escHtml(c.name)}</div>
          ${statusBadge}
        </div>
        <div class="c-card-body">
          <div class="c-field full"><label>📍 Address</label><span style="font-size:12px;color:var(--text-muted);">${escHtml(c.address)}</span></div>
          <div class="c-field"><label>📱 Mobile</label><span style="font-family:monospace;">${escHtml(c.mobileRaw)}</span></div>
          <div class="c-field"><label>मागील थकबाकी</label><span style="color:var(--warning);font-weight:700;">₹${escHtml(c.previousDueAmount || '0')}</span></div>
          <div class="c-field"><label>चालू मागणी</label><span style="color:var(--warning);font-weight:700;">₹${escHtml(c.pendingAmount)}</span></div>
          <div class="c-field"><label>🔷 Consumer No</label><span>${escHtml(c.consumerNumber)}</span></div>
          <div class="c-field"><label>🔲 Block</label><span>${escHtml(c.block)}</span></div>
        </div>
        <div style="display:flex;gap:8px;">${actionBtn}</div>
      </div>`;
  }).join('');
}

function filterTable() { applyFilter(); }

function updateRowStatus(index) {
  const c = consumers[index];
  const row = document.getElementById(`row-${index}`);
  if (!row) return;
  const statusCell = row.querySelector('td:nth-child(9)');
  if (statusCell) statusCell.innerHTML = c.sent
    ? `<span class="badge badge-sent">✅ Sent</span>`
    : `<span class="badge badge-valid">✔ Valid</span>`;
  if (c.sent) row.classList.add('row-sent');
  updateStats();
}

// =============================================
//  exportInvalidNumbers()
// =============================================
function exportInvalidNumbers() {
  const invalid = consumers.filter(c => !c.isValid);
  if (invalid.length === 0) {
    showToast('✅ सर्व mobile numbers valid आहेत.', 'success');
    return;
  }
  const data = invalid.map(c => ({
    Name: c.name,
    Address: c.address,
    BlockNumber: c.block,
    ConsumerNumber: c.consumerNumber,
    PropertyNumber: c.propertyNumber,
    PreviousDueAmount: c.previousDueAmount,
    PendingAmount: c.pendingAmount,
    MobileNumber: c.mobileRaw,
    ValidationError: c.validationMsg
  }));
  const ws = XLSX.utils.json_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Invalid Numbers');
  XLSX.writeFile(wb, 'invalid_numbers.xlsx');
  showToast(`⬇️ ${invalid.length} invalid records export झाले.`, 'info');
}

// =============================================
//  Sequential Bulk Send (mobile-friendly)
// =============================================
let _seqQueue = [];      // array of consumer indices to send
let _seqIdx = 0;         // current position in queue
let _seqSentCount = 0;
let _seqWaitingReturn = false;  // true after WA opened, waiting for user to return

function sendAllNotices() {
  _seqQueue = consumers
    .map((c, i) => i)
    .filter(i => consumers[i].isValid && !consumers[i].sent);

  if (_seqQueue.length === 0) {
    showToast('ℹ️ पाठवण्यासारखे कोणतेही valid records नाहीत.', 'info');
    return;
  }

  _seqIdx = 0;
  _seqSentCount = 0;
  _seqWaitingReturn = false;

  document.getElementById('seqOverlay').classList.add('active');
  seqShowCurrent();

  // When user comes back from WhatsApp, auto-advance
  document.addEventListener('visibilitychange', seqOnVisibility);
}

function seqShowCurrent() {
  if (_seqIdx >= _seqQueue.length) { seqDone(); return; }
  const ci = _seqQueue[_seqIdx];
  const c = consumers[ci];
  const total = _seqQueue.length;

  document.getElementById('seqName').textContent = c.name;
  document.getElementById('seqMobile').textContent = c.mobileRaw;
  document.getElementById('seqAmount').textContent = '₹' + c.pendingAmount;
  document.getElementById('seqConsumer').textContent = c.consumerNumber;
  document.getElementById('seqAddress').textContent = c.address;
  document.getElementById('seqProgressText').textContent = `${_seqSentCount} / ${total} पाठवले`;
  document.getElementById('seqProgressBar').style.width = Math.round((_seqSentCount / total) * 100) + '%';
  document.getElementById('seqAutoStatus').innerHTML = '';
  document.getElementById('seqSendBtn').style.display = '';
  document.getElementById('seqNextBtn').style.display = 'none';
  _seqWaitingReturn = false;
}

function seqSend() {
  if (_seqIdx >= _seqQueue.length) return;
  const ci = _seqQueue[_seqIdx];
  printNoticePDF(ci);

  _seqWaitingReturn = true;
  document.getElementById('seqSendBtn').style.display = 'none';
  document.getElementById('seqNextBtn').style.display = '';
  document.getElementById('seqAutoStatus').innerHTML =
    `<div style="margin-top:10px;"><span class="seq-auto-badge">नोटीस तपासा, PDF जतन करा, WhatsApp Web उघडा आणि परत या → पुढे जाईल</span></div>`;
}

function seqOnVisibility() {
  if (document.visibilityState === 'visible' && _seqWaitingReturn) {
    _seqWaitingReturn = false;
    _seqIdx++;
    setTimeout(() => seqShowCurrent(), 400);
  }
}

function seqSkip() {
  _seqWaitingReturn = false;
  _seqIdx++;
  seqShowCurrent();
}

function seqStop() {
  document.removeEventListener('visibilitychange', seqOnVisibility);
  document.getElementById('seqOverlay').classList.remove('active');
  document.getElementById('sendStatus').textContent =
    _seqSentCount > 0 ? `✅ ${_seqSentCount} notices पाठवले.` : '';
  if (_seqSentCount > 0) showToast(`✅ ${_seqSentCount} notices पाठवले!`, 'success');
  applyFilter();
  updateStats();
}

function seqDone() {
  document.removeEventListener('visibilitychange', seqOnVisibility);
  // Show completion screen inside overlay for 2s then close
  document.getElementById('seqName').textContent = '🎉 सर्व notices पाठवले!';
  document.getElementById('seqMobile').textContent = '';
  document.getElementById('seqAmount').textContent = '';
  document.getElementById('seqConsumer').textContent = '';
  document.getElementById('seqAddress').textContent = '';
  document.getElementById('seqSendBtn').style.display = 'none';
  document.getElementById('seqNextBtn').style.display = 'none';
  document.getElementById('seqProgressText').textContent = `${_seqSentCount} / ${_seqSentCount} पाठवले ✅`;
  document.getElementById('seqProgressBar').style.width = '100%';
  document.getElementById('sendStatus').textContent = `✅ ${_seqSentCount} notices पाठवले.`;
  setTimeout(() => {
    document.getElementById('seqOverlay').classList.remove('active');
    showToast(`✅ ${_seqSentCount} notices पाठवले!`, 'success');
    applyFilter(); updateStats();
  }, 2000);
}

function resetSentStatus() {
  consumers.forEach(c => c.sent = false);
  applyFilter();
  updateStats();
  document.getElementById('sendStatus').textContent = '';
  document.getElementById('progressBar').style.width = '0%';
  showToast('↺ Sent status reset.', 'info');
}

// =============================================
//  Modal / Preview
// =============================================
let _modalConsumerIdx = null;

function previewNotice(index) {
  const c = consumers[index];
  _modalConsumerIdx = index;
  document.getElementById('noticePreviewText').textContent = generateNoticeMessage(c);
  document.getElementById('modalSendBtn').onclick = () => {
    sendWhatsAppMessage(index);
    closeModalDirect();
  };
  document.getElementById('modalOverlay').classList.add('active');
}

function closeModal(e) {
  if (e.target === document.getElementById('modalOverlay')) closeModalDirect();
}
function closeModalDirect() {
  document.getElementById('modalOverlay').classList.remove('active');
}

// =============================================
//  UI Helpers
// =============================================
function updateStats() {
  const total = consumers.length;
  const valid = consumers.filter(c => c.isValid).length;
  const invalid = total - valid;
  document.getElementById('statTotal').textContent = total;
  document.getElementById('statValid').textContent = valid;
  document.getElementById('statInvalid').textContent = invalid;
  document.getElementById('btnSendAll').disabled = valid === 0;
  document.getElementById('btnExportInvalid').disabled = invalid === 0;
}

function showSections() {
  document.getElementById('section-preview').style.display = '';
  document.getElementById('section-send').style.display = '';
  document.getElementById('section-preview').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function clearUpload() {
  consumers = [];
  filteredIndices = [];
  document.getElementById('fileInput').value = '';
  document.getElementById('tableBody').innerHTML =
    `<tr><td colspan="10"><div class="empty-state"><span class="icon">📋</span><p>No data yet</p></div></td></tr>`;
  document.getElementById('section-preview').style.display = 'none';
  document.getElementById('section-send').style.display = 'none';
  showToast('↺ Data cleared.', 'info');
}

function escHtml(str) {
  return String(str)
    .replace(/&/g,'&amp;')
    .replace(/</g,'&lt;')
    .replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;');
}

let _toastTimer;
function showToast(message, type = 'info') {
  const toast = document.getElementById('toast');
  toast.className = `toast-${type}`;
  toast.innerHTML = message;
  toast.classList.add('show');
  clearTimeout(_toastTimer);
  _toastTimer = setTimeout(() => toast.classList.remove('show'), 3500);
}

// =============================================
//  FILE INPUT & DRAG-DROP
// =============================================
const fileInput = document.getElementById('fileInput');
const uploadZone = document.getElementById('uploadZone');

fileInput.addEventListener('change', e => {
  if (e.target.files && e.target.files[0]) readExcelFile(e.target.files[0]);
});

uploadZone.addEventListener('dragover', e => {
  e.preventDefault();
  uploadZone.classList.add('drag-over');
});
uploadZone.addEventListener('dragleave', () => uploadZone.classList.remove('drag-over'));
uploadZone.addEventListener('drop', e => {
  e.preventDefault();
  uploadZone.classList.remove('drag-over');
  const file = e.dataTransfer.files[0];
  if (file) readExcelFile(file);
});
