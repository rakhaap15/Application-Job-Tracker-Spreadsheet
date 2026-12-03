const CFG = {
  SHEET: 'Applications',
  BATCH_SIZE: 100,
  TIMEZONE: 'Asia/Jakarta',
  FIRST_DAYS: 7,
  SECOND_DAYS: 14,
  KEYWORDS: [
    'lamaran', 'melamar', 'job application', 'application',
    'graphic designer', 'graphic design', 'designer',
    'recruitment', 'rekrutmen', 'vacancy', 'lowongan',
    'apply for', 'applying for', 'cv terlampir'
  ]
};

const HEADERS = [
  'Applied Date', 'Company', 'Position', 'Recipient Email',
  'Email Subject', 'Status', 'Follow-up 1 Due', 'Follow-up 1 Draft ID',
  'Follow-up 2 Due', 'Follow-up 2 Draft ID', 'Reply Date',
  'Gmail Thread ID', 'Notes'
];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Job Tracker')
    .addItem('Setup Tracker', 'setupTracker')
    .addItem('Import Historical Applications', 'importHistorical')
    .addItem('Sync Recent Applications', 'syncRecent')
    .addItem('Check Replies & Create Drafts', 'checkReplies')
    .addSeparator()
    .addItem('Enable Daily Automation', 'enableAutomation')
    .addItem('Disable Daily Automation', 'disableAutomation')
    .addToUi();
}

function setupTracker() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CFG.SHEET);
  if (!sh) sh = ss.insertSheet(CFG.SHEET);

  sh.clear();
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  sh.getRange('A:A').setNumberFormat('dd mmm yyyy hh:mm');
  sh.getRange('G:G').setNumberFormat('dd mmm yyyy');
  sh.getRange('I:I').setNumberFormat('dd mmm yyyy');
  sh.getRange('K:K').setNumberFormat('dd mmm yyyy hh:mm');
  sh.autoResizeColumns(1, HEADERS.length);

  PropertiesService.getScriptProperties().deleteProperty('HISTORY_OFFSET');
  SpreadsheetApp.getUi().alert('Tracker berhasil dibuat. Silakan import email lamaran.');
}

function importHistorical() {
  // Import in batches so large Gmail accounts do not time out.
  const props = PropertiesService.getScriptProperties();
  const offset = Number(props.getProperty('HISTORY_OFFSET') || 0);
  const threads = GmailApp.search('in:sent', offset, CFG.BATCH_SIZE);
  const added = importThreads_(threads);

  if (threads.length < CFG.BATCH_SIZE) {
    props.deleteProperty('HISTORY_OFFSET');
    SpreadsheetApp.getUi().alert(
      'Import riwayat selesai. ' + added +
      ' lamaran ditambahkan pada batch ini. Jalankan kembali jika ingin memulai ulang import.'
    );
  } else {
    props.setProperty('HISTORY_OFFSET', String(offset + CFG.BATCH_SIZE));
    SpreadsheetApp.getUi().alert(
      added + ' lamaran ditambahkan. Batch berikutnya siap diimpor. Klik Import Historical Applications lagi.'
    );
  }
}

function syncRecent() {
  const threads = GmailApp.search('in:sent newer_than:30d', 0, 200);
  const added = importThreads_(threads);
  SpreadsheetApp.getUi().alert(added + ' lamaran baru ditemukan dari email terkirim 30 hari terakhir.');
}

function importThreads_(threads) {
  const sh = getSheet_();
  const known = new Set();

  if (sh.getLastRow() > 1) {
    sh.getRange(2, 12, sh.getLastRow() - 1, 1).getValues()
      .forEach(r => { if (r[0]) known.add(String(r[0])); });
  }

  const myEmails = [
    Session.getEffectiveUser().getEmail(),
    ...GmailApp.getAliases()
  ].filter(Boolean).map(x => x.toLowerCase());

  let added = 0;

  threads.forEach(thread => {
    const id = thread.getId();
    if (known.has(id)) return;

    const sent = thread.getMessages().filter(m =>
      myEmails.includes(emailOf_(m.getFrom()))
    );
    if (!sent.length) return;

    const first = sent[0];
    const subject = first.getSubject() || '';
    const body = first.getPlainBody() || '';
    const text = (subject + ' ' + body).toLowerCase();

    if (!CFG.KEYWORDS.some(k => text.includes(k))) return;

    const recipient = first.getTo().match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);
    const applied = first.getDate();

    sh.appendRow([
      applied,
      guessCompany_(subject, body, recipient ? recipient[0] : ''),
      guessPosition_(subject, body),
      recipient ? recipient[0] : '',
      subject,
      'Applied',
      plusDays_(applied, CFG.FIRST_DAYS),
      '',
      plusDays_(applied, CFG.SECOND_DAYS),
      '',
      '',
      id,
      'Periksa kembali nama perusahaan dan posisi.'
    ]);

    known.add(id);
    added++;
  });

  return added;
}

function checkReplies(showAlert = true) {
  const sh = getSheet_();

  if (sh.getLastRow() < 2) {
    if (showAlert) {
      SpreadsheetApp.getUi().alert('Belum ada lamaran. Import email terlebih dahulu.');
    }
    return;
  }

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues();
  const now = new Date();
  const myEmails = [
    Session.getEffectiveUser().getEmail(),
    ...GmailApp.getAliases()
  ].filter(Boolean).map(email => email.toLowerCase());

  let replies = 0;
  let firstDrafts = 0;
  let secondDrafts = 0;

  rows.forEach((r, index) => {
    const rowNum = index + 2;
    const applied = r[0];
    const threadId = String(r[11] || '');
    const status = String(r[5] || 'Applied');

    if (!(applied instanceof Date) || !threadId) return;
    if (['Interview', 'Rejected', 'Accepted', 'Withdrawn'].includes(status)) return;

    const thread = GmailApp.getThreadById(threadId);
    if (!thread) return;

    const incoming = thread.getMessages().find(message =>
      message.getDate() > applied &&
      !myEmails.includes(emailOf_(message.getFrom()))
    );

    if (incoming) {
      if (status !== 'Replied') {
        sh.getRange(rowNum, 6).setValue('Replied');
        sh.getRange(rowNum, 11).setValue(incoming.getDate());
        replies++;
      }
      return;
    }

    const day7 = r[6] instanceof Date
      ? r[6]
      : plusDays_(applied, CFG.FIRST_DAYS);
    const day14 = r[8] instanceof Date
      ? r[8]
      : plusDays_(applied, CFG.SECOND_DAYS);
    const company = r[1] || 'Tim Recruitment';
    const position = r[2] || 'posisi yang dilamar';

    if (now >= day7 && !r[7]) {
      const draft = thread.createDraftReply(followUpText_(company, position, 1));
      sh.getRange(rowNum, 8).setValue(draft.getId());
      sh.getRange(rowNum, 6).setValue('Follow-up 1 Draft Ready');
      sh.getRange(rowNum, 14, 1, 3).setValues([[
        'Pending',
        'Next weekday at approximately 09:15 WIB',
        ''
      ]]);
      firstDrafts++;
    }

    if (now >= day14 && !r[9]) {
      const draft = thread.createDraftReply(followUpText_(company, position, 2));
      sh.getRange(rowNum, 10).setValue(draft.getId());
      sh.getRange(rowNum, 6).setValue('Follow-up 2 Draft Ready');
      sh.getRange(rowNum, 17, 1, 3).setValues([[
        'Pending',
        'Next weekday at approximately 09:15 WIB',
        ''
      ]]);
      secondDrafts++;
    }
  });

  if (showAlert) {
    SpreadsheetApp.getUi().alert(
      'Selesai. Balasan baru: ' + replies +
      '. Draft pertama: ' + firstDrafts +
      '. Draft kedua: ' + secondDrafts +
      '. Tidak ada email yang dikirim otomatis.'
    );
  }
}


function enableAutomation() {
  disableAutomation();

  ScriptApp.newTrigger('dailyAutomation')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .nearMinute(15)
    .inTimezone(CFG.TIMEZONE)
    .create();

  SpreadsheetApp.getUi().alert(
    'Otomatisasi aktif. Pemeriksaan dan pengiriman draft yang disetujui dijadwalkan sekitar 09.15 WIB, Senin–Jumat.'
  );
}

function disableAutomation() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'dailyAutomation') {
      ScriptApp.deleteTrigger(t);
    }
  });
}

function dailyAutomation() {
  const weekday = Number(
    Utilities.formatDate(new Date(), CFG.TIMEZONE, 'u')
  );

  if (weekday > 5) return;

  const threads = GmailApp.search('in:sent newer_than:30d', 0, 200);
  importThreads_(threads);

  checkReplies(false);
  sendApprovedDrafts();
}

function getSheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.SHEET);
  if (!sh) throw new Error('Jalankan Setup Tracker terlebih dahulu.');
  return sh;
}

function emailOf_(text) {
  const m = String(text || '').match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);
  return m ? m[0].toLowerCase() : '';
}

function plusDays_(date, days) {
  const d = new Date(date);
  d.setDate(d.getDate() + days);
  return d;
}

function guessCompany_(subject, body, recipient) {
  const patterns = [
    /(?:at|di)\s+([A-Z][A-Za-z0-9&.,' -]{2,45})/,
    /(?:kepada|yth\.?)\s+(?:tim\s+)?(?:hrd|recruitment|recruiter)\s*(?:di\s+)?([^\n,]{2,50})/i
  ];
  for (const p of patterns) {
    const m = (subject + '\n' + body).match(p);
    if (m) return m[1].trim().slice(0, 60);
  }
  return recipient ? recipient.split('@')[1] + ' (perlu verifikasi)' : 'Perlu verifikasi';
}

function guessPosition_(subject, body) {
  const patterns = [
    /(?:posisi|position|role)\s*[:\-]\s*([^\n,.;]{3,60})/i,
    /(?:apply(?:ing)?\s+for|melamar)\s+(?:posisi\s+)?([^\n,.;]{3,60})/i
  ];
  for (const p of patterns) {
    const m = (subject + '\n' + body).match(p);
    if (m) return m[1].trim().slice(0, 70);
  }
  return 'Perlu verifikasi';
}

function followUpText_(company, position, number) {
  const opening = 'Yth. Tim Recruitment ' + company + ',\n\n';
  if (number === 1) {
    return opening +
      'Saya ingin menindak lanjuti lamaran saya untuk posisi ' + position +
      ' yang telah saya kirimkan sebelumnya. Apakah sudah ada perkembangan terkait proses rekrutmen untuk posisi tersebut?\n\n' +
      'Saya masih sangat tertarik dengan kesempatan untuk bergabung dan berkontribusi di perusahaan Anda.\n\n' +
      'Terima kasih atas waktu dan perhatiannya.\n\nHormat saya,\nRakha Alif Prayogi';
  }
  return opening +
    'Saya ingin menindaklanjuti kembali lamaran saya untuk posisi ' + position +
    '. Saya memahami proses rekrutmen membutuhkan waktu, dan ingin menanyakan apakah terdapat informasi terbaru mengenai status lamaran saya.\n\n' +
    'Terima kasih atas perhatian dan waktunya.\n\nHormat saya,\nRakha Alif Prayogi';
}

function upgradeApprovalColumns() {
  const sh = getSheet_();

  const extraHeaders = [
    'Follow-up 1 Approval',
    'Follow-up 1 Scheduled',
    'Follow-up 1 Sent Date',
    'Follow-up 2 Approval',
    'Follow-up 2 Scheduled',
    'Follow-up 2 Sent Date'
  ];

  sh.getRange(1, 14, 1, 6).setValues([extraHeaders]);
  sh.getRange(1, 14, 1, 6).setFontWeight('bold');

  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Pending', 'Approved', 'Rejected'], true)
    .setAllowInvalid(false)
    .build();

  sh.getRange(2, 14, Math.max(sh.getMaxRows() - 1, 1), 1)
    .setDataValidation(rule);
  sh.getRange(2, 17, Math.max(sh.getMaxRows() - 1, 1), 1)
    .setDataValidation(rule);

  sh.autoResizeColumns(14, 6);

  SpreadsheetApp.getUi().alert(
    'Kolom persetujuan berhasil ditambahkan. Data lamaran sebelumnya tetap dipertahankan.'
  );
}

function sendApprovedDrafts() {
  const sh = getSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;

  
  const weekday = Number(
    Utilities.formatDate(new Date(), CFG.TIMEZONE, 'u')
  );
  if (weekday > 5) return;

  const rows = sh.getRange(2, 1, lastRow - 1, 19).getValues();
  const myEmails = [
    Session.getEffectiveUser().getEmail(),
    ...GmailApp.getAliases()
  ].filter(Boolean).map(email => email.toLowerCase());

  rows.forEach((r, index) => {
    const rowNum = index + 2;
    const threadId = String(r[11] || '');
    const applied = r[0];

    if (!threadId || !(applied instanceof Date)) return;

    const status = String(r[5] || '');
    if (['Interview', 'Rejected', 'Accepted', 'Withdrawn', 'Replied'].includes(status)) {
      return;
    }

    const thread = GmailApp.getThreadById(threadId);
    if (!thread) return;

    
    const incoming = thread.getMessages().find(message =>
      message.getDate() > applied &&
      !myEmails.includes(emailOf_(message.getFrom()))
    );

    if (incoming) {
      sh.getRange(rowNum, 6).setValue('Replied');
      sh.getRange(rowNum, 11).setValue(incoming.getDate());
      return;
    }

    
    const firstWasSent = sendOneApprovedDraft_(
      sh, rowNum, r[7], r[13], r[15], 1
    );

    
    if (firstWasSent) return;

    
    sendOneApprovedDraft_(
      sh, rowNum, r[9], r[16], r[18], 2
    );
  });
}


function sendOneApprovedDraft_(sh, rowNum, draftId, approval, sentDate, number) {
  if (!draftId || approval !== 'Approved' || sentDate) {
    return false;
  }

  const draft = GmailApp.getDraft(String(draftId));

  if (!draft) {
    sh.getRange(rowNum, number === 1 ? 14 : 17).setValue('Rejected');
    sh.getRange(rowNum, 13).setValue('Draft tidak ditemukan.');
    return false;
  }

  draft.send();

  const sentCol = number === 1 ? 16 : 19;
  sh.getRange(rowNum, sentCol).setValue(new Date());
  sh.getRange(rowNum, 6).setValue('Follow-up ' + number + ' Sent');

  return true;
}