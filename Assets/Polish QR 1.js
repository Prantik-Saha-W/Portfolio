const CONFIG = {
  spreadsheetId: 'https://docs.google.com/spreadsheets/d/1owbeUEtfTrcDdwdEh78SzKSg1IzPfPqB8_Eg6Dt0U1M/edit?gid=0#gid=0',
  cafeName: 'POLISH',
  timezone: 'Asia/Kolkata',
  registrationSheet: 'Customers',
  dashboardSheet: 'Dashboard'
};

const HEADERS = [
  'Customer ID',
  'Registration Date',
  'Full Name',
  'Mobile Number',
  'Email Address',
  'Date of Birth',
  'Gender',
  'WhatsApp Marketing Consent',
  'Email Marketing Consent',
  'Consent Timestamp',
  'Withdrawal Token'
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(CONFIG.cafeName + ' | Customer Registration')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Run this once from the Apps Script editor.
function setup() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  ss.setSpreadsheetTimeZone(CONFIG.timezone);

  let customers = ss.getSheetByName(CONFIG.registrationSheet);
  if (!customers) {
    customers = ss.insertSheet(CONFIG.registrationSheet);
  }

  if (customers.getLastRow() === 0) {
    customers.getRange(1, 1, 1, HEADERS.length)
      .setValues([HEADERS]);
  }

  customers.setFrozenRows(1);
  customers.getRange(1, 1, 1, HEADERS.length)
    .setBackground('#493127')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  customers.getRange('D:D').setNumberFormat('@');
  customers.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  customers.getRange('F:F').setNumberFormat('yyyy-mm-dd');
  customers.getRange('J:J').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  customers.hideColumns(11);

  if (!customers.getFilter()) {
    customers.getRange(1, 1,
      Math.max(customers.getLastRow(), 2), 10).createFilter();
  }

  let dashboard = ss.getSheetByName(CONFIG.dashboardSheet);
  if (!dashboard) {
    dashboard = ss.insertSheet(CONFIG.dashboardSheet);
  }

  dashboard.getRange('A1:B10').clearContent();

  const sheet = "'Customers'";

  dashboard.getRange('A1:B8').setValues([
    ['Café Dashboard', 'Live Overview'],
    ['Total customers', '=COUNTA(' + sheet + '!A2:A)'],
    ['Today’s registrations',
      '=COUNTIFS(' + sheet + '!B2:B,">="&TODAY(),' +
      sheet + '!B2:B,"<"&TODAY()+1)'],
    ['This month',
      '=COUNTIFS(' + sheet + '!B2:B,">="&EOMONTH(TODAY(),-1)+1,' +
      sheet + '!B2:B,"<"&EOMONTH(TODAY(),0)+1)'],
    ['WhatsApp subscribers',
      '=COUNTIF(' + sheet + '!H2:H,TRUE)'],
    ['Email subscribers',
      '=COUNTIF(' + sheet + '!I2:I,TRUE)'],
    ['Birthdays in next 30 days', 'See list below'],
    ['Birthday window', 'Today through the next 29 days']
  ]);

  dashboard.getRange('A10:C10')
    .setValues([['Customer ID', 'Name', 'Next Birthday']]);

  dashboard.getRange('A11').setFormula(
    '=IFERROR(LET(' +
    'dob,FILTER(Customers!F2:F,Customers!F2:F<>""),' +
    'ids,FILTER(Customers!A2:A,Customers!F2:F<>""),' +
    'names,FILTER(Customers!C2:C,Customers!F2:F<>""),' +
    'thisyear,MAP(dob,LAMBDA(d,DATE(YEAR(TODAY()),MONTH(d),DAY(d)))),' +
    'nextday,MAP(dob,thisyear,LAMBDA(d,t,IF(t<TODAY(),' +
    'DATE(YEAR(TODAY())+1,MONTH(d),DAY(d)),t))),' +
    'SORT(FILTER(HSTACK(ids,names,nextday),nextday<TODAY()+30),3,TRUE)' +
    '),"No upcoming birthdays")'
  );

  dashboard.getRange('C11:C').setNumberFormat('dd mmm yyyy');
  dashboard.getRange('A1:B1')
    .setBackground('#493127')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  dashboard.getRange('A10:C10')
    .setBackground('#d9c2a6')
    .setFontWeight('bold');
  dashboard.setColumnWidth(1, 220);
  dashboard.setColumnWidth(2, 190);
  dashboard.setColumnWidth(3, 150);
  dashboard.setFrozenRows(1);
}

// Prevent spreadsheet formulas from being created from text entries.
function sheetText(value) {
  const text = String(value || '');
  return /^[\s]*[=+\-@]/.test(text) ? "'" + text : text;
}

function validateRegistration(data) {
  if (!data || typeof data !== 'object') {
    throw new Error('Please complete the registration form.');
  }

  const name = String(data.name || '').trim();
  const mobile = String(data.mobile || '').trim();
  const email = String(data.email || '').trim();
  const dob = String(data.dob || '').trim();
  const gender = String(data.gender || '').trim();

  if (name.length < 2 || name.length > 100) {
    throw new Error('Enter a full name between 2 and 100 characters.');
  }

  if (!/^[6-9]\d{9}$/.test(mobile)) {
    throw new Error('Enter a valid 10-digit Indian mobile number.');
  }

  if (email.length > 254 ||
      (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))) {
    throw new Error('Enter a valid email address.');
  }

  if (!/^\d{4}-\d{2}-\d{2}$/.test(dob)) {
    throw new Error('Enter a valid date of birth.');
  }

  const [year, month, day] = dob.split('-').map(Number);
  const date = new Date(Date.UTC(year, month - 1, day));

  if (year < 1900 ||
      date.getUTCFullYear() !== year ||
      date.getUTCMonth() !== month - 1 ||
      date.getUTCDate() !== day ||
      dob > Utilities.formatDate(new Date(), CONFIG.timezone, 'yyyy-MM-dd')) {
    throw new Error('Enter a valid date of birth in the past.');
  }

  if (!['', 'Male', 'Female', 'Non-binary', 'Prefer not to say']
      .includes(gender)) {
    throw new Error('Select a valid gender option.');
  }

  if (data.emailConsent === true && !email) {
    throw new Error('Add an email address to receive email offers.');
  }

  return {
    name, mobile, email, dob, gender,
    whatsappConsent: data.whatsappConsent === true,
    emailConsent: data.emailConsent === true
  };
}

function registerCustomer(data) {
  let customer;

  try {
    customer = validateRegistration(data);
  } catch (err) {
    return { ok: false, message: err.message };
  }

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const sheet = ss.getSheetByName(CONFIG.registrationSheet);

    if (!sheet) {
      return {
        ok: false,
        message: 'Registration is temporarily unavailable.'
      };
    }

    const lastRow = sheet.getLastRow();

    if (lastRow > 1) {
      const numbers = sheet.getRange(2, 4, lastRow - 1, 1)
        .getDisplayValues().flat();

      if (numbers.includes(customer.mobile)) {
        return {
          ok: false,
          message: 'This mobile number is already registered.'
        };
      }
    }

    // Store a sequence independently of row positions.
    const properties = PropertiesService.getScriptProperties();
    let sequence = Number(properties.getProperty('CUSTOMER_SEQUENCE') || 0);

    // Recover the highest existing ID if the property was reset.
    if (lastRow > 1) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1)
        .getDisplayValues().flat();

      ids.forEach(id => {
        const match = /^CAF(\d+)$/.exec(id);
        if (match) sequence = Math.max(sequence, Number(match[1]));
      });
    }

    sequence++;
    properties.setProperty('CUSTOMER_SEQUENCE', String(sequence));

    const id = 'CAF' + String(sequence).padStart(5, '0');
    const now = new Date();
    const token = Utilities.getUuid() + Utilities.getUuid();

    const row = [
      id,
      now,
      sheetText(customer.name),
      customer.mobile,
      sheetText(customer.email),
      Utilities.parseDate(customer.dob, CONFIG.timezone, 'yyyy-MM-dd'),
      customer.gender,
      customer.whatsappConsent,
      customer.emailConsent,
      now,
      token
    ];

    sheet.getRange(lastRow + 1, 1, 1, row.length).setValues([row]);
    SpreadsheetApp.flush();

    return {
      ok: true,
      customerId: id,
      withdrawalToken: token
    };

  } catch (err) {
    console.error(err);
    return {
      ok: false,
      message: 'We could not confirm registration. Please try again. ' +
        'If your number is already registered, contact the café.'
    };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

// Customers can withdraw either marketing consent using their receipt.
function withdrawConsent(token, whatsapp, email) {
  if (typeof token !== 'string' || token.length !== 72) {
    return { ok: false, message: 'Enter your valid withdrawal token.' };
  }

  if (whatsapp !== true && email !== true) {
    return { ok: false, message: 'Select at least one preference.' };
  }

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const sheet = SpreadsheetApp.openById(CONFIG.spreadsheetId)
      .getSheetByName(CONFIG.registrationSheet);

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return { ok: false, message: 'Receipt not found.' };
    }

    const tokens = sheet.getRange(2, 11, lastRow - 1, 1)
      .getDisplayValues().flat();

    const index = tokens.indexOf(token);

    if (index < 0) {
      return { ok: false, message: 'Receipt not found.' };
    }

    const row = index + 2;

    if (whatsapp === true) sheet.getRange(row, 8).setValue(false);
    if (email === true) sheet.getRange(row, 9).setValue(false);

    SpreadsheetApp.flush();

    return {
      ok: true,
      message: 'Your marketing preferences have been updated.'
    };
  } catch (err) {
    console.error(err);
    return {
      ok: false,
      message: 'Preferences are temporarily unavailable. Please try again.'
    };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}