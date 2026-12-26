/** Admissions Autopilot: form -> CRM sheet -> email -> payment -> mentor -> onboarding */

const HEADERS = ['Timestamp', 'Token', 'Name', 'Email', 'Phone', 'Course', 'Status', 'Mentor',
  'PaymentLinkId', 'WelcomeSent', 'OnboardingSent', 'ReminderSent', 'PaidAt', 'MentorNotified'];
const COL = HEADERS.reduce((m, h, i) => (m[h] = i, m), {});
const COURSES = ['Data Science', 'Robotics', 'Finance'];
const FEE_INR = 999;

/* ---------- one-time setup ---------- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const make = (name, rows) => {
    let s = ss.getSheetByName(name);
    if (!s) {
      s = ss.insertSheet(name);
      s.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
      s.setFrozenRows(1);
    }
    return s;
  };
  make('Leads', [HEADERS]).getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]); // adds new columns
  make('Mentors', [['Name', 'Email', 'Course', 'Capacity'],
    ['Mentor A', '', 'Data Science', 5],
    ['Mentor B', '', 'Robotics', 5],
    ['Mentor C', '', 'Finance', 5]]);
  make('Log', [['Timestamp', 'Level', 'Event', 'Detail']]);
  make('Enrollments', [['EnrolledAt', 'Name', 'Email', 'Course', 'Mentor', 'SessionStart', 'SessionEnd']]);
  make('Dashboard', [
    ['Metric', 'Value'],
    ['Total applications', '=COUNTA(Leads!B2:B)'],
    ['Awaiting payment', '=COUNTIF(Leads!G2:G,"Applied")'],
    ['Enrolled', '=COUNTIF(Leads!G2:G,"Enrolled")'],
    ['Conversion rate', '=IFERROR(B4/B2,0)'],
    ['Revenue (INR)', '=B4*' + FEE_INR],
    ['Enrolled without mentor', '=COUNTIF(Leads!H2:H,"Unassigned")']]);

  ss.rename('Admissions Autopilot');
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('hourlyJob').timeBased().everyHours(1).create();
}

/* ---------- web routes ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.page === 'pay' || p.page === 'callback') return paymentPage_(p.token);
  const t = HtmlService.createTemplateFromFile('Form');
  t.courses = COURSES;
  return render_(t, 'Apply | Demo Academy');
}

function render_(template, title) {
  return template.evaluate().setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function paymentPage_(token) {
  reconcile_(token); // so an already-paid lead is never asked to pay again
  const lead = findByToken_(token);
  const t = HtmlService.createTemplateFromFile('Pay');
  t.found = !!lead;
  t.token = lead ? token : '';
  t.name = lead ? lead.row[COL.Name] : '';
  t.course = lead ? lead.row[COL.Course] : '';
  t.paid = !!lead && lead.row[COL.Status] === 'Enrolled';
  t.fee = FEE_INR;
  t.demo = !razorpayKeys_();
  t.gatewayUrl = '';
  if (lead && !t.paid && !t.demo) {
    try { t.gatewayUrl = createPaymentLink_(token); }
    catch (err) { log_('ERROR', 'payment_link', err.message); }
  }
  return render_(t, 'Payment | Demo Academy');
}

/* ---------- application ---------- */
function submitApplication(data) {
  data = data || {};
  if (data.website) return { ok: false, message: 'Submission rejected.' }; // honeypot for bots
  const name = String(data.name || '').trim();
  const email = String(data.email || '').trim().toLowerCase();
  const phone = String(data.phone || '').replace(/\D/g, '');
  const course = String(data.course || '');
  if (name.length < 2 || name.length > 80) return { ok: false, message: 'Enter your full name.' };
  if (!/^[^\s@=+]+[^\s@]*@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, message: 'Enter a valid email.' };
  if (!/^\d{10}$/.test(phone)) return { ok: false, message: 'Enter a 10-digit phone number.' };
  if (COURSES.indexOf(course) < 0) return { ok: false, message: 'Choose a course.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let token;
  try {
    const sheet = sheet_('Leads');
    const dup = sheet.getDataRange().getValues().slice(1)
      .some(r => r[COL.Email] === email && r[COL.Course] === course);
    if (dup) {
      log_('INFO', 'duplicate', email + ' / ' + course);
      return { ok: false, message: 'You have already applied for this course. Check your email.' };
    }
    token = Utilities.getUuid();
    const row = HEADERS.map(() => '');
    row[COL.Timestamp] = new Date();
    row[COL.Token] = token;
    row[COL.Name] = safeCell_(name);
    row[COL.Email] = email;
    row[COL.Phone] = phone;
    row[COL.Course] = course;
    row[COL.Status] = 'Applied';
    sheet.appendRow(row);
  } finally {
    lock.releaseLock();
  }
  sendWelcome_(token);
  return { ok: true, payUrl: payUrl_(token) };
}

/* ---------- payment ---------- */
/** Demo mode only. With Razorpay keys set, only the gateway can confirm a payment. */
function simulatePayment(token) {
  if (razorpayKeys_()) return { ok: false, message: 'Simulation is disabled.' };
  return { ok: enroll_(token) };
}

function razorpayKeys_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('RAZORPAY_KEY_ID');
  const secret = p.getProperty('RAZORPAY_KEY_SECRET');
  // test keys only, so a demo can never charge real money
  return id && secret && id.indexOf('rzp_test_') === 0 ? { id: id, secret: secret } : null;
}

function razorpay_(method, path, body) {
  const k = razorpayKeys_();
  const options = {
    method: method,
    headers: { Authorization: 'Basic ' + Utilities.base64Encode(k.id + ':' + k.secret) },
    muteHttpExceptions: true
  };
  if (body) { options.contentType = 'application/json'; options.payload = JSON.stringify(body); }
  const res = UrlFetchApp.fetch('https://api.razorpay.com/v1/' + path, options);
  if (res.getResponseCode() >= 300) throw new Error('Razorpay ' + res.getResponseCode() + ': ' + res.getContentText());
  return JSON.parse(res.getContentText());
}

function createPaymentLink_(token) {
  const lead = findByToken_(token);
  const id = lead.row[COL.PaymentLinkId];
  if (id) {
    const old = razorpay_('get', 'payment_links/' + id);
    if (old.status === 'created') return old.short_url;
  }
  const link = razorpay_('post', 'payment_links', {
    amount: FEE_INR * 100,
    currency: 'INR',
    description: lead.row[COL.Course] + ' enrollment (test)',
    callback_url: webAppUrl_() + '?page=callback&token=' + token,
    callback_method: 'get'
  });
  setCell_(lead.index, 'PaymentLinkId', link.id);
  return link.short_url;
}

/** Never trust redirect parameters: ask Razorpay whether the stored link was paid. */
function reconcile_(token) {
  const lead = findByToken_(token);
  if (!lead || !razorpayKeys_() || !lead.row[COL.PaymentLinkId] || lead.row[COL.Status] === 'Enrolled') return;
  try {
    if (razorpay_('get', 'payment_links/' + lead.row[COL.PaymentLinkId]).status === 'paid') enroll_(token);
  } catch (err) {
    log_('ERROR', 'reconcile', err.message);
  }
}

/* ---------- enrollment ---------- */
function enroll_(token) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const lead = findByToken_(token);
    if (!lead) return false;
    if (lead.row[COL.Status] === 'Enrolled') return true; // safe to call twice
    const mentor = pickMentor_(lead.row[COL.Course]);
    setCell_(lead.index, 'Status', 'Enrolled');
    setCell_(lead.index, 'PaidAt', new Date());
    setCell_(lead.index, 'Mentor', mentor ? mentor.name : 'Unassigned');
    if (mentor) queueSession_(lead.row, mentor.name);
    log_(mentor ? 'INFO' : 'WARN', 'enrolled', lead.row[COL.Email] + (mentor ? '' : ' (no mentor free)'));
  } finally {
    lock.releaseLock();
  }
  sendOnboarding_(token);
  notifyMentor_(token);
  return true;
}

/** Gives a waiting student a mentor once a place opens. */
function assignWaiting_(token) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let lead, mentor;
  try {
    lead = findByToken_(token);
    if (!lead || lead.row[COL.Mentor] !== 'Unassigned') return;
    mentor = pickMentor_(lead.row[COL.Course]);
    if (!mentor) return;
    setCell_(lead.index, 'Mentor', mentor.name);
    queueSession_(lead.row, mentor.name);
    log_('INFO', 'mentor_assigned', lead.row[COL.Email] + ' -> ' + mentor.name);
  } finally {
    lock.releaseLock();
  }
  // if onboarding has not gone out yet, it will carry the mentor's name itself
  if (lead.row[COL.OnboardingSent]) {
    sendMail_(lead.row[COL.Email], 'Your mentor is confirmed',
      'Hi ' + lead.row[COL.Name] + ',\n\nYour mentor is ' + mentor.name + '.\n\nDemo Academy (portfolio project)');
  }
}

function notifyMentor_(token) {
  const lead = findByToken_(token);
  if (!lead || lead.row[COL.Status] !== 'Enrolled' || lead.row[COL.MentorNotified]) return;
  const mentor = sheet_('Mentors').getDataRange().getValues().slice(1)
    .find(m => m[0] === lead.row[COL.Mentor]);
  if (!mentor || !mentor[1]) return; // unassigned, or no email on file
  const body = 'Hi ' + mentor[0] + ',\n\nNew student: ' + lead.row[COL.Name] + ' (' + lead.row[COL.Email] +
    '), course ' + lead.row[COL.Course] + '.\n\nDemo Academy (portfolio project)';
  if (sendMail_(mentor[1], 'New student assigned', body)) setCell_(lead.index, 'MentorNotified', new Date());
}

/** One row per student with a mentor. A Zapier Zap watches this tab and books the intro call. */
function queueSession_(row, mentorName) {
  const day = Utilities.formatDate(new Date(Date.now() + 3 * 24 * 3600 * 1000), 'Asia/Kolkata', 'yyyy-MM-dd');
  sheet_('Enrollments').appendRow([new Date(), safeCell_(String(row[COL.Name])), safeCell_(String(row[COL.Email])),
    row[COL.Course], mentorName, day + 'T17:00:00+05:30', day + 'T17:30:00+05:30']);
}

/** Least-loaded mentor for the course who still has capacity. */
function pickMentor_(course) {
  const leads = sheet_('Leads').getDataRange().getValues().slice(1);
  return sheet_('Mentors').getDataRange().getValues().slice(1)
    .filter(m => m[2] === course)
    .map(m => ({ name: m[0], email: m[1], capacity: Number(m[3]),
      load: leads.filter(l => l[COL.Mentor] === m[0]).length }))
    .filter(m => m.load < m.capacity)
    .sort((a, b) => a.load - b.load)[0] || null;
}

/* ---------- email ---------- */
function sendMail_(to, subject, body) {
  for (let attempt = 1; attempt <= 3; attempt++) {
    try {
      MailApp.sendEmail(to, subject, body);
      return true;
    } catch (err) {
      log_('ERROR', 'email', 'attempt ' + attempt + ' to ' + to + ': ' + err.message);
      if (attempt < 3) Utilities.sleep(1000 * attempt);
    }
  }
  return false;
}

function sendOnce_(token, flag, subject, buildBody) {
  const lead = findByToken_(token);
  if (!lead || lead.row[COL[flag]]) return;
  if (sendMail_(lead.row[COL.Email], subject, buildBody(lead.row))) setCell_(lead.index, flag, new Date());
}

function sendWelcome_(token) {
  sendOnce_(token, 'WelcomeSent', 'Application received', r =>
    'Hi ' + r[COL.Name] + ',\n\nWe received your application for ' + r[COL.Course] +
    '.\nComplete your payment here: ' + payUrl_(token) + '\n\nDemo Academy (portfolio project)');
}

function sendOnboarding_(token) {
  sendOnce_(token, 'OnboardingSent', 'Welcome aboard', r =>
    'Hi ' + r[COL.Name] + ',\n\nYou are enrolled in ' + r[COL.Course] + '.\n' +
    (r[COL.Mentor] === 'Unassigned' ? 'We will confirm your mentor shortly.' : 'Your mentor is ' + r[COL.Mentor] + '.') +
    '\n\nDemo Academy (portfolio project)');
}

/* ---------- hourly: retries, missed payments, one reminder ---------- */
function hourlyJob() {
  sheet_('Leads').getDataRange().getValues().slice(1).forEach(r => {
    const token = r[COL.Token];
    try {
      sendWelcome_(token);
      reconcile_(token);
      const lead = findByToken_(token);
      if (lead.row[COL.Status] === 'Enrolled') {
        assignWaiting_(token);
        sendOnboarding_(token);
        notifyMentor_(token);
        return;
      }
      if (Date.now() - new Date(lead.row[COL.Timestamp]).getTime() > 24 * 3600 * 1000) {
        sendOnce_(token, 'ReminderSent', 'Your seat is waiting', row =>
          'Hi ' + row[COL.Name] + ',\n\nFinish your enrollment here: ' + payUrl_(token));
      }
    } catch (err) {
      log_('ERROR', 'hourlyJob', token + ': ' + err.message);
    }
  });
}

/* ---------- helpers ---------- */
function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function findByToken_(token) {
  if (!token) return null;
  const rows = sheet_('Leads').getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][COL.Token] === token) return { index: i + 1, row: rows[i] };
  }
  return null;
}

function setCell_(rowIndex, column, value) {
  sheet_('Leads').getRange(rowIndex, COL[column] + 1).setValue(value);
}

/** Stops form input from running as a spreadsheet formula. */
function safeCell_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }

function webAppUrl_() {
  return PropertiesService.getScriptProperties().getProperty('WEBAPP_URL') || ScriptApp.getService().getUrl();
}

function payUrl_(token) { return webAppUrl_() + '?page=pay&token=' + token; }

function log_(level, event, detail) {
  const s = sheet_('Log');
  if (s) s.appendRow([new Date(), level, event, safeCell_(String(detail))]);
}
