
const CFG = {  SPREADSHEET_ID: '1wNCV0Xeb0RBal11989hvOL061US673rS',
  DRIVE_FOLDER_ID: '1iRQzsDVHU11og8a-TDmKwRmYWzIq7cnR',
  TIME_ZONE: 'Asia/Kolkata',
  SESSION_SECONDS: 21600,
  MAX_FILE_BYTES: 10 * 1024 * 1024,
  ADMIN_EMAIL: 'mrgohm@gmail.com',

  SHEETS: {
    USERS: 'Users',
    INSTITUTION_USERS: 'Institution_Users',
    DISTRICTS: 'Districts',
    DATA: 'Beneficiary_Data',
    DOCS: 'Document_Uploads',
    VERIFY: 'Verification_Log',
    HISTORY: 'Correction_History',
    AUDIT: 'Audit_Log',
    FAMILY: 'Family_Members',
    LOCATION: 'Location_Master'
  },

  DISTRICT_LIST: [
    'Ariyalur','Chengalpattu','Chennai','Coimbatore','Cuddalore',
    'Dharmapuri','Dindigul','Erode','Kallakurichi','Kancheepuram',
    'Kanniyakumari','Karur','Krishnagiri','Madurai','Mayiladuthurai',
    'Nagapattinam','Namakkal','Perambalur','Pudukkottai','Ramanathapuram',
    'Ranipet','Salem','Sivaganga','Tenkasi','Thanjavur','The Nilgiris',
    'Theni','Thoothukudi','Tiruchirappalli','Tirunelveli','Tirupathur',
    'Tiruppur','Tiruvallur','Tiruvannamalai','Tiruvarur','Vellore',
    'Villupuram','Virudhunagar'
  ]
};

const HEADERS = {
  Institution_Users: ['UserId','Email','DisplayName','Status','PasswordSalt','PasswordHash','MustChangePassword','AssignmentLevel','District','Geography','HUD','Block','PHC','HSC','Sector','CreatedAt','UpdatedAt'],

  Users: [
    'UserId','Email','DisplayName','Role','Districts','Status',
    'PasswordSalt','PasswordHash','MustChangePassword',
    'CreatedAt','UpdatedAt'
  ],

  Districts: ['DistrictName','StateName','Active'],

  Location_Master: [
    'S.No',
    'District Name',
    'geography',
    'HUD Name',
    'Block Name',
    'PHC Name',
    'HSC Name',
    'NIN No',
    'HMIS Code'
  ],

  Beneficiary_Data: [
    'RecordId','SchemeName','StateName','DistrictName','MemberName',
    'DateOfBirth','Gender','AadhaarNumber','RationCardNumber',
    'MobileNumber','MultipleWorkersInFamily',
    'AadhaarFrontUrl','AadhaarBackUrl','RationFrontUrl','RationBackUrl',
    'Status','CreatedBy','CreatedAt','UpdatedBy','UpdatedAt',
    'VerifiedBy','VerifiedAt','ApprovedBy','ApprovedAt',
    'VerifierRemarks','CorrectionRemarks','Version','BirthDistrict',
    'InstitutionDistrictName','HUDName','BlockName','PHCName',
    'SectorName','HSCName','NINNumber','Geography',
    'HMISCode'
  ],

  Document_Uploads: [
    'DocumentId','RecordId','DocumentType','FileName',
    'DriveFileId','DriveUrl','UploadedBy','UploadedAt'
  ],

  Verification_Log: [
    'LogId','RecordId','Action','Remarks','ActionBy','ActionAt'
  ],

  Correction_History: [
    'HistoryId','RecordId','FieldName','OldValue','NewValue',
    'UpdatedBy','UpdatedAt'
  ],

  Audit_Log: [
    'AuditId','UserId','Email','Action','RecordId','Details','CreatedAt'
  ],

  Family_Members: [
    'FamilyMemberId','RecordId','FamilyMemberName','Relationship','Gender',
    'DateOfBirth','WorkerCategory','CreatedBy','CreatedAt','UpdatedBy','UpdatedAt'
  ]
};


/*******************************************************
 WEB APP
*******************************************************/

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MTM-WHV Beneficiary Portal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}


/*******************************************************
 SETUP
*******************************************************/

function setupASHA() {
  const ss = getSS_();

  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);

    ensureHeaders_(sh, HEADERS[name]);
    sh.setFrozenRows(1);
    const lastCol = Math.max(1, sh.getLastColumn());
    sh.getRange(1, 1, 1, lastCol)
      .setFontWeight('bold')
      .setBackground('#dbeafe');
  });

  // District master
  const dsh = ss.getSheetByName(CFG.SHEETS.DISTRICTS);

  if (dsh.getLastRow() < 2) {
    CFG.DISTRICT_LIST.forEach(d => {
      dsh.appendRow([d, 'TAMIL NADU', true]);
    });
  }

  // Create initial administrator only if not already present
  const ush = ss.getSheetByName(CFG.SHEETS.USERS);

  const existing = findRowByValue_(
    ush, 2, CFG.ADMIN_EMAIL.toLowerCase()
  );

  let initialAdminPassword = '';
  if (!existing) {
    initialAdminPassword = Utilities.getUuid().replace(/-/g, '') + 'aA9!';
    const salt = Utilities.getUuid().replace(/-/g, '');

    ush.appendRow([
      Utilities.getUuid(),
      CFG.ADMIN_EMAIL.toLowerCase(),
      'Portal Administrator',
      'ADMIN',
      'ALL',
      'ACTIVE',
      salt,
      hashPassword_(initialAdminPassword, salt),
      true,
      now_(),
      now_()
    ]);
  }

  // Drive folder
  let folderId = CFG.DRIVE_FOLDER_ID;

  if (!folderId) {
    const props = PropertiesService.getScriptProperties();

    folderId = props.getProperty('ASHA_DRIVE_FOLDER_ID');

    if (!folderId) {
      const folder = DriveApp.createFolder(
        'WHV Beneficiary Portal Documents'
      );

      folderId = folder.getId();

      props.setProperty('ASHA_DRIVE_FOLDER_ID', folderId);
    }
  }

  PropertiesService.getScriptProperties()
    .setProperty('ASHA_SPREADSHEET_ID', ss.getId());

  Logger.log('Setup completed. Spreadsheet: ' + ss.getUrl());
  Logger.log('Document folder ID: ' + folderId);
  Logger.log('Initial administrator email: ' + CFG.ADMIN_EMAIL);
  Logger.log('Copy the one-time password returned by setupASHA() now.');

  return {
    ok: true,
    spreadsheetUrl: ss.getUrl(),
    folderId: folderId,
    adminEmail: CFG.ADMIN_EMAIL,
    initialAdminPassword: initialAdminPassword || '(admin already exists; password unchanged)'
  };
}


/*******************************************************
 SPREADSHEET CONNECTION
*******************************************************/

function getSS_() {
  const id = CFG.SPREADSHEET_ID ||
    PropertiesService.getScriptProperties()
      .getProperty('ASHA_SPREADSHEET_ID');

  if (id) {
    return SpreadsheetApp.openById(id);
  }

  const active = SpreadsheetApp.getActiveSpreadsheet();

  if (!active) {
    throw new Error(
      'No spreadsheet found. Set CFG.SPREADSHEET_ID or bind this script to a spreadsheet.'
    );
  }

  return active;
}


/*******************************************************
 LOCATION MASTER (existing sheet; never clears data)
*******************************************************/

function readLocationMaster_() {
  const sh = getSheet_(CFG.SHEETS.LOCATION);
  const values = sh.getDataRange().getDisplayValues();
  if (values.length < 2) return [];
  const headers = values[0].map(v => String(v || '').trim());
  return values.slice(1)
    .filter(r => r.some(v => String(v || '').trim() !== ''))
    .map(r => objectFromArray_(headers, r));
}

// Public endpoint exposes only dropdown master data; it does not expose beneficiary records.
function getPublicFormData() {
  return {
    ok: true,
    districts: CFG.DISTRICT_LIST.slice(),
    locationMaster: readLocationMaster_()
  };
}

function getLocationMaster(token) {
  requireSession_(token);
  return {
    ok: true,
    rows: readLocationMaster_(),
    districts: CFG.DISTRICT_LIST.slice()
  };
}

/*******************************************************
 INSTITUTION MASTER LOOKUP
 Supports master headers such as:
 District / District Name
 HUD / HUD Name
 geography
 HSC Name
 NIN No / NIN Number
*******************************************************/

function getMasterValue_(row, possibleHeaders) {
  const keys = Object.keys(row || {});

  for (const wanted of possibleHeaders) {
    const foundKey = keys.find(
      k => String(k).trim().toLowerCase() ===
           String(wanted).trim().toLowerCase()
    );

    if (foundKey && clean_(row[foundKey])) {
      return clean_(row[foundKey]);
    }
  }

  return '';
}

function findInstitutionMasterRow_(p) {
  const rows = readLocationMaster_();
  const key = v => clean_(v).toLowerCase();

  const matches = rows.filter(r =>
    key(getMasterValue_(r, ['District Name', 'District'])) ===
      key(p.InstitutionDistrictName) &&

    key(getMasterValue_(r, ['geography', 'Geography'])) ===
      key(p.Geography) &&

    key(getMasterValue_(r, ['HUD Name', 'HUD'])) ===
      key(p.HUDName) &&

    key(getMasterValue_(r, ['Block Name', 'Block'])) ===
      key(p.BlockName) &&

    key(getMasterValue_(r, ['PHC Name', 'PHC'])) ===
      key(p.PHCName) &&

    (
      !clean_(p.HSCName) ||
      key(getMasterValue_(r, ['HSC Name', 'HSCName'])) ===
        key(p.HSCName)
    )
  );

  if (!matches.length) return null;

  // If Rural PHC has multiple HSC entries, require the selected HSC.
  const geography = key(getMasterValue_(
    matches[0], ['geography', 'Geography']
  ));

  if (geography === 'rural' && !clean_(p.HSCName)) {
    const uniqueHSC = [...new Set(
      matches.map(r => getMasterValue_(r, ['HSC Name', 'HSCName']))
        .filter(Boolean)
    )];

    if (uniqueHSC.length > 1) {
      throw new Error(
        'Select the HSC Name from the Location Master.'
      );
    }
  }

  return matches[0];
}

/*******************************************************
 VALIDATE INSTITUTION DETAILS
 Rural: HSC Name + NIN + HMIS auto-filled from master
 Urban: HSC Name + NIN + HMIS entered by user; Sector Name required
 (Institution Type has been removed from the portal.)
*******************************************************/

function validateInstitutionDetails_(p) {
  const district = canonicalDistrictName_(
    p.InstitutionDistrictName
  );

  const geography = clean_(p.Geography).toUpperCase();
  const hud = clean_(p.HUDName);
  const block = clean_(p.BlockName);
  const phc = clean_(p.PHCName);

  if (!district || !geography || !hud || !block || !phc) {
    throw new Error(
      'Complete all institution location details.'
    );
  }

  if (!['RURAL', 'URBAN'].includes(geography)) {
    throw new Error('Select a valid Geography.');
  }

  if (geography === 'RURAL') {

    const masterRow = findInstitutionMasterRow_({
      InstitutionDistrictName: district,
      Geography: geography,
      HUDName: hud,
      BlockName: block,
      PHCName: phc,
      HSCName: p.HSCName
    });

    if (!masterRow) {
      throw new Error(
        'Invalid Rural institution selection. Check Location Master.'
      );
    }

    const hsc = getMasterValue_(
      masterRow,
      ['HSC Name', 'HSCName']
    );

    const nin = getMasterValue_(
      masterRow,
      ['NIN No', 'NIN Number', 'NINNumber']
    );

    const hmis = getMasterValue_(
      masterRow,
      ['HMIS Code', 'HMISCode']
    );

    if (!hsc) {
      throw new Error('Rural HSC Name is missing in Location Master.');
    }

    if (!nin) {
      throw new Error('Rural NIN Number is missing in Location Master.');
    }

    p.HSCName = hsc;
    p.SectorName = '';
    p.NINNumber = nin;
    p.HMISCode = hmis || '';

  } else {

    // Urban: Sector Name only.
    // No HSC, NIN or HMIS Code.

    const masterRow = findInstitutionMasterRow_({
      InstitutionDistrictName: district,
      Geography: geography,
      HUDName: hud,
      BlockName: block,
      PHCName: phc,
      HSCName: ''
    });

    if (!masterRow) {
      throw new Error(
        'Invalid Urban institution selection. Check Location Master.'
      );
    }

    if (!clean_(p.SectorName)) {
      throw new Error('Enter Sector Name for Urban institution.');
    }

    p.HSCName = '';
    p.SectorName = clean_(p.SectorName);
    p.NINNumber = '';
    p.HMISCode = '';
  }

  p.Geography = geography;
  p.InstitutionDistrictName = district;

  return true;
}

/*******************************************************
 DISTRICT NORMALIZATION
 Chennai / chennai / CHENNAI are treated equally.
*******************************************************/

function districtKey_(name) {
  return String(name || '').trim().toLowerCase();
}

function canonicalDistrictName_(name) {
  const key = districtKey_(name);

  const found = CFG.DISTRICT_LIST.find(
    d => districtKey_(d) === key
  );

  if (!found) {
    throw new Error('Unknown district: ' + String(name || ''));
  }

  return found;
}

function normalizeDistrictList_(districts) {
  const entered = (Array.isArray(districts) ? districts : String(districts || '').split(','))
    .map(x => String(x).trim())
    .filter(Boolean);

  const result = [];
  const seen = new Set();

  entered.forEach(d => {
    const officialName = canonicalDistrictName_(d);
    const key = districtKey_(officialName);

    if (!seen.has(key)) {
      seen.add(key);
      result.push(officialName);
    }
  });

  return result;
}


/*******************************************************
 LOGIN
*******************************************************/

function findLoginAccount_(email) {
  email = String(email || '').trim().toLowerCase();
  if (!email) return null;

  const staffSh = getSheet_(CFG.SHEETS.USERS);
  const staffRow = findRowByValue_(staffSh, 2, email);
  const instSh = getSheet_(CFG.SHEETS.INSTITUTION_USERS);
  const instRow = findRowByValue_(instSh, 2, email);
  const isInstitutionUser = !staffRow && !!instRow;
  const authSh = isInstitutionUser ? instSh : staffSh;
  const authRow = isInstitutionUser ? instRow : staffRow;
  if (!authRow) return null;

  const u = rowToObject_(authSh, authRow);
  if (isInstitutionUser) u.Role = 'INSTITUTION_USER';
  if (String(u.Status).toUpperCase() !== 'ACTIVE') return null;
  return { user: u, isInstitutionUser: isInstitutionUser };
}

/** Creates the same six-hour role-based session used by the existing portal. */
function createStaffLoginSession_(u, isInstitutionUser) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  const sessionDistricts = isInstitutionUser
    ? [canonicalDistrictName_(u.District)]
    : parseDistricts_(u.Districts);
  const mustChange = String(u.MustChangePassword).toLowerCase() === 'true';

  saveSession_(token, {
    userId: u.UserId,
    email: u.Email,
    name: u.DisplayName,
    role: String(u.Role).toUpperCase(),
    districts: sessionDistricts,
    mustChangePassword: mustChange,
    institution: isInstitutionUser ? {
      assignmentLevel: clean_(u.AssignmentLevel), district: clean_(u.District),
      geography: clean_(u.Geography), hud: clean_(u.HUD), block: clean_(u.Block),
      phc: clean_(u.PHC), hsc: clean_(u.HSC), sector: clean_(u.Sector)
    } : null
  });

  audit_({
    UserId: u.UserId,
    Email: u.Email,
    Action: 'LOGIN',
    Details: 'Successful email OTP login'
  });

  return {
    ok: true,
    token: token,
    user: {
      name: u.DisplayName,
      email: u.Email,
      role: isInstitutionUser ? 'INSTITUTION_USER' : String(u.Role).toUpperCase(),
      districts: sessionDistricts,
      mustChangePassword: mustChange,
      institution: isInstitutionUser ? {
        assignmentLevel:u.AssignmentLevel, district:u.District,
        geography:u.Geography, hud:u.HUD, block:u.Block, phc:u.PHC,
        hsc:u.HSC, sector:u.Sector
      } : null
    }
  };
}

/**
 * Sends a six-digit OTP to an active staff/institution user's registered email.
 * OTP lifetime: 5 minutes. Resend cooldown: 60 seconds.
 */
function sendStaffLoginOtp(email) {
  email = String(email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return { ok:false, message:'Enter a valid email address.' };
  }

  const cache = CacheService.getScriptCache();
  const key = 'STAFF_LOGIN_OTP_' + hashPassword_(email, 'STAFF_LOGIN');
  const cooldownKey = key + '_COOLDOWN';
  if (cache.get(cooldownKey)) {
    return { ok:false, message:'Please wait 60 seconds before requesting another OTP.' };
  }

  const account = findLoginAccount_(email);

  // Use the same response for unknown/inactive accounts to reduce account discovery.
  if (!account) {
    cache.put(cooldownKey, '1', 60);
    return {
      ok:true,
      message:'If this email belongs to an active portal account, an OTP will be sent.'
    };
  }

  const otp = String(Math.floor(100000 + Math.random() * 900000));
  const otpSalt = Utilities.getUuid().replace(/-/g, '');
  const payload = JSON.stringify({
    email: email,
    salt: otpSalt,
    hash: hashPassword_(otp, otpSalt),
    createdAt: Date.now()
  });

  cache.put(key, payload, 300);
  cache.put(cooldownKey, '1', 60);

  try {
    MailApp.sendEmail({
      to: email,
      subject: 'MTM–WHV Portal – Staff Login OTP',
      body:
        'Dear ' + (account.user.DisplayName || 'Staff User') + ',\n\n' +
        'Your one-time password (OTP) for MTM–WHV Beneficiary Entry & Verification Portal is: ' + otp + '\n\n' +
        'This OTP is valid for 5 minutes and can be used only once. Do not share it with anyone.\n\n' +
        'If you did not request this OTP, please ignore this email.\n\n' +
        'Tamil Nadu Health Portal'
    });
  } catch (err) {
    cache.remove(key);
    cache.remove(cooldownKey);
    // Preserve the real Apps Script error so the deployment owner can diagnose
    // authorization, recipient, service, or quota failures from the UI/logs.
    const detail = err && err.message ? err.message : String(err);
    console.error('Staff login OTP email failure: ' + detail);
    throw new Error('OTP email could not be sent: ' + detail +
      '. Run testStaffOtpMailPermission() once from the Apps Script editor and approve the Mail permission.');
  }

  audit_({
    UserId: account.user.UserId,
    Email: email,
    Action: 'LOGIN_OTP_SENT',
    Details: 'Staff login OTP email sent'
  });

  return { ok:true, message:'OTP sent to your registered email address. Please check your inbox.' };
}

/**
 * Run this function manually from the Apps Script editor once.
 * It triggers the MailApp authorization prompt and sends a test message to
 * the account executing the script. It does not change portal/user data.
 */
function testStaffOtpMailPermission() {
  const recipient = String(Session.getEffectiveUser().getEmail() || '').trim();
  if (!recipient) {
    throw new Error('Apps Script could not determine the executing account email. Open the project using the account that owns/runs the web app, then try again.');
  }
  const remaining = MailApp.getRemainingDailyQuota();
  if (remaining < 1) {
    throw new Error('MailApp daily recipient quota is exhausted for the executing account. Try again after the quota resets.');
  }
  MailApp.sendEmail({
    to: recipient,
    subject: 'MTM–WHV Portal – Mail permission test',
    body: 'MailApp authorization and email delivery test completed successfully.'
  });
  return 'Test email sent to ' + recipient + '. Remaining daily recipient quota: ' + (remaining - 1);
}

/** Verifies OTP and creates the existing role-based portal session. */
function verifyStaffLoginOtp(email, otp) {
  email = String(email || '').trim().toLowerCase();
  otp = String(otp || '').replace(/\D/g, '');

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || !/^\d{6}$/.test(otp)) {
    return { ok:false, message:'Enter the registered email and 6-digit OTP.' };
  }

  const cache = CacheService.getScriptCache();
  const key = 'STAFF_LOGIN_OTP_' + hashPassword_(email, 'STAFF_LOGIN');
  const attemptsKey = key + '_ATTEMPTS';
  const raw = cache.get(key);

  if (!raw) {
    return { ok:false, message:'OTP expired or not requested. Please request a new OTP.' };
  }

  const attempts = Number(cache.get(attemptsKey) || 0);
  if (attempts >= 5) {
    cache.remove(key);
    cache.remove(attemptsKey);
    return { ok:false, message:'Maximum OTP attempts reached. Please request a new OTP.' };
  }

  let saved;
  try { saved = JSON.parse(raw); }
  catch (e) {
    cache.remove(key);
    return { ok:false, message:'Invalid OTP session. Please request a new OTP.' };
  }

  if (saved.email !== email || Date.now() - Number(saved.createdAt) > 300000) {
    cache.remove(key);
    cache.remove(attemptsKey);
    return { ok:false, message:'OTP expired. Please request a new OTP.' };
  }

  if (hashPassword_(otp, saved.salt) !== saved.hash) {
    cache.put(attemptsKey, String(attempts + 1), 300);
    return {
      ok:false,
      message:'Incorrect OTP. ' + Math.max(0, 4 - attempts) + ' attempt(s) remaining.'
    };
  }

  // One-time use: consume the OTP before creating the session.
  cache.remove(key);
  cache.remove(attemptsKey);

  const account = findLoginAccount_(email);
  if (!account) {
    return { ok:false, message:'Your account is inactive or unavailable. Contact administrator.' };
  }

  return createStaffLoginSession_(account.user, account.isInstitutionUser);
}

/** Legacy password login disabled; staff must use email OTP. */
function login(email, password) {
  return {
    ok:false,
    message:'Password login is disabled. Please sign in using email OTP.'
  };
}


/*******************************************************
 LOGOUT
*******************************************************/

function logout(token) {
  const u = getSession_(token);

  if (u) {
    audit_({
      UserId: u.userId,
      Email: u.email,
      Action: 'LOGOUT',
      Details: 'User logged out'
    });
  }

  removeSession_(token);

  return { ok: true };
}


/*******************************************************
 APP DATA
*******************************************************/

function getAppData(token) {
  const u = requireSession_(token);

  return {
    ok: true,

    user: {
      name: u.name,
      email: u.email,
      role: u.role,
      districts: u.districts,
      mustChangePassword: u.mustChangePassword,
      institution: u.institution || null
    },

    districts: getAllowedDistricts_(u),
    allDistricts: CFG.DISTRICT_LIST.slice(),
    locationMaster: getLocationMaster(token).rows,

    stats: getStats_(u)
  };
}


/*******************************************************
 LIST RECORDS
*******************************************************/

function listRecords(token, filters) {
  const u = requireSession_(token);
  if (u.role === 'INSTITUTION_USER') throw new Error('Institution users can access only their assigned Institution Dashboard.');
  filters = filters || {};

  const sh = getSheet_(CFG.SHEETS.DATA);
  const values = sh.getDataRange().getValues();

  if (values.length < 2) {
    return { ok: true, records: [] };
  }

  const headers = values[0];
  const records = [];

  for (let i = 1; i < values.length; i++) {
    const r = objectFromArray_(headers, values[i]);

    if (!canAccessDistrict_(u, r.InstitutionDistrictName || r.DistrictName)) {
      continue;
    }

    if (
      filters.status &&
      filters.status !== 'ALL' &&
      r.Status !== filters.status
    ) {
      continue;
    }

    if (
      filters.district &&
      filters.district !== 'ALL' &&
      districtKey_(r.InstitutionDistrictName || r.DistrictName) !== districtKey_(filters.district)
    ) {
      continue;
    }

    const q = String(filters.search || '').trim().toLowerCase();

    if (
      q &&
      ![
        r.MemberName,
        r.RecordId,
        r.DistrictName,
        r.BirthDistrict,
        r.InstitutionDistrictName,
        r.HUDName,
        r.BlockName,
        r.MobileNumber
      ].some(v => String(v || '').toLowerCase().includes(q))
    ) {
      continue;
    }

    // Mask Aadhaar in list responses.
    r.AadhaarMasked = maskAadhaar_(r.AadhaarNumber);
    delete r.AadhaarNumber;

    records.push(r);
  }

  records.sort((a, b) =>
    String(b.CreatedAt).localeCompare(String(a.CreatedAt))
  );

  return {
    ok: true,
    records: records.slice(0, 1000)
  };
}


/*******************************************************
 SAVE NEW BENEFICIARY
*******************************************************/

function submitPublicBeneficiary(payload) {
  // Public submissions can CREATE records only. No public read/update/list endpoint exists.
  const publicUser = {
    userId: '',
    email: 'PUBLIC',
    name: 'Public Registration',
    role: 'PUBLIC',
    districts: []
  };
  return saveBeneficiaryCore_(publicUser, payload);
}

function saveBeneficiary(token, payload) {
  const u = requireRole_(token, ['DATA_ENTRY']);
  return saveBeneficiaryCore_(u, payload);
}


function saveBeneficiaryCore_(u, payload) {
  payload = payload || {};

  validateBeneficiary_(payload, true);
  validateInstitutionDetails_(payload);

  const district = canonicalDistrictName_(payload.InstitutionDistrictName);
  const birthDistrict = canonicalDistrictName_(payload.BirthDistrict);
  const familyMembers = normalizeFamilyMembers_(payload.familyMembers);

  if (u.role !== 'PUBLIC') {
    assertDistrictAccess_(u, district);
  }

  const aadhaar = digits_(payload.AadhaarNumber);
  const ration = clean_(payload.RationCardNumber).toUpperCase();

  if (digits_(payload.ConfirmAadhaarNumber) !== aadhaar) {
    throw new Error('Aadhaar number confirmation does not match.');
  }

  if (clean_(payload.ConfirmRationCardNumber).toUpperCase() !== ration) {
    throw new Error('Ration card number confirmation does not match.');
  }

  if (aadhaar.length !== 12) {
    throw new Error('Aadhaar number must contain 12 digits.');
  }

  if (!/^[6-9]\d{9}$/.test(digits_(payload.MobileNumber))) {
    throw new Error('Enter a valid 10-digit mobile number.');
  }

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    throw new Error('The portal is busy. Please try again.');
  }

  try {

    // CREATE operation: no existing RecordId is excluded.
    // Existing-record updates should use a separate authorized update function.
    const dup = findDuplicate_(
      aadhaar, ration, '', payload.MemberName, payload.DateOfBirth
    );

    if (dup) {
      throw new Error(
        'Possible duplicate record found: ' +
        dup.RecordId +
        ' (' +
        dup.DistrictName +
        '). Contact the verifier/admin.'
      );
    }

    const id =
      'WHL-' +
      Utilities.formatDate(
        new Date(),
        CFG.TIME_ZONE,
        'yyyyMMdd-HHmmss'
      ) +
      '-' +
      Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase();

    const docs = uploadDocuments_(
      u,
      payload.documents || {},
      id,
      district
    );

    const record = {
      RecordId: id,
      SchemeName: 'MTM',
      StateName: 'TAMIL NADU',
      DistrictName: district,
      BirthDistrict: birthDistrict,
      InstitutionDistrictName: canonicalDistrictName_(
        payload.InstitutionDistrictName
      ),
      HUDName: clean_(payload.HUDName),
      BlockName: clean_(payload.BlockName),
      PHCName: clean_(payload.PHCName),
      Geography: clean_(payload.Geography),
      HMISCode: clean_(payload.HMISCode),
      SectorName: clean_(payload.SectorName),
      HSCName: clean_(payload.HSCName),
      NINNumber: clean_(payload.NINNumber),
      MemberName: clean_(payload.MemberName),
      DateOfBirth: clean_(payload.DateOfBirth),
      Gender: clean_(payload.Gender).toUpperCase(),
      AadhaarNumber: aadhaar,
      RationCardNumber: ration,
      MobileNumber: digits_(payload.MobileNumber),
      MultipleWorkersInFamily: clean_(
        payload.MultipleWorkersInFamily
      ).toUpperCase(),

      AadhaarFrontUrl: docs.AadhaarFrontUrl,
      AadhaarBackUrl: docs.AadhaarBackUrl,
      RationFrontUrl: docs.RationFrontUrl,
      RationBackUrl: docs.RationBackUrl,

      Status: 'VERIFICATION_PENDING',
      CreatedBy: u.email,
      CreatedAt: now_(),
      UpdatedBy: u.email,
      UpdatedAt: now_(),
      Version: 1
    };

    appendObject_(CFG.SHEETS.DATA, record);

    saveFamilyMembers_(
      id,
      familyMembers,
      u.email,
      false
    );

    logVerification_(
      id,
      'SUBMITTED',
      'New beneficiary submitted for verification',
      u
    );

    audit_({
      UserId: u.userId,
      Email: u.email,
      Action: 'CREATE_BENEFICIARY',
      RecordId: id,
      Details: 'District: ' + district +
        (u.role === 'PUBLIC' ? '; public submission' : '')
    });

    return {
      ok: true,
      message: 'Beneficiary submitted for verification.',
      recordId: id
    };

  } finally {
    lock.releaseLock();
  }
}

/*******************************************************
 GET RECORD FOR ACTION
*******************************************************/

function getRecordForAction(token, recordId) {
  const u = requireSession_(token);

  const rec = getRecord_(recordId);

  if (!rec || !canAccessDistrict_(u, rec.InstitutionDistrictName || rec.DistrictName)) {
    throw new Error('Record not found or access denied.');
  }

  if (
    u.role !== 'ADMIN' &&
    u.role !== 'VERIFICATION' &&
    u.role !== 'UPDATE_USER'
  ) {
    throw new Error('Permission denied.');
  }

  rec.AadhaarMasked = maskAadhaar_(rec.AadhaarNumber);

  // Full Aadhaar is not returned to browser.
  delete rec.AadhaarNumber;
  rec.FamilyMembers = getFamilyMembers_(recordId);

  return {
    ok: true,
    record: rec
  };
}


/*******************************************************
 VERIFICATION
*******************************************************/

function verifyRecord(token, recordId, action, remarks) {
  const u = requireRole_(token, ['VERIFICATION']);

  const rec = getRecord_(recordId);

  if (!rec || !canAccessDistrict_(u, rec.InstitutionDistrictName || rec.DistrictName)) {
    throw new Error('Record not found or access denied.');
  }

  if (rec.Status !== 'VERIFICATION_PENDING') {
    throw new Error(
      'Only records pending verification can be processed.'
    );
  }

  action = String(action || '').toUpperCase();

  if (action === 'RETURN') {

    if (!clean_(remarks)) {
      throw new Error(
        'Enter correction remarks before returning the record.'
      );
    }

    updateObject_(
      CFG.SHEETS.DATA,
      'RecordId',
      recordId,
      {
        Status: 'UPDATE_PENDING',
        VerifierRemarks: clean_(remarks),
        UpdatedBy: u.email,
        UpdatedAt: now_()
      }
    );

    logVerification_(
      recordId,
      'RETURNED_FOR_CORRECTION',
      remarks,
      u
    );

  } else if (action === 'VERIFY') {

    updateObject_(
      CFG.SHEETS.DATA,
      'RecordId',
      recordId,
      {
        Status: 'VERIFIED',
        VerifierRemarks: clean_(remarks),
        VerifiedBy: u.email,
        VerifiedAt: now_(),
        UpdatedBy: u.email,
        UpdatedAt: now_()
      }
    );

    logVerification_(
      recordId,
      'VERIFIED',
      remarks || 'Details and documents verified',
      u
    );

  } else {
    throw new Error('Invalid verification action.');
  }

  audit_({
    UserId: u.userId,
    Email: u.email,
    Action: 'VERIFY_' + action,
    RecordId: recordId,
    Details: clean_(remarks)
  });

  return {
    ok: true,
    message: action === 'RETURN'
      ? 'Record returned to update user.'
      : 'Record verified successfully.'
  };
}


/*******************************************************
 UPDATE RETURNED BENEFICIARY
*******************************************************/

function updateBeneficiary(token, payload) {
  const u = requireRole_(token, ['UPDATE_USER']);

  payload = payload || {};

  const id = clean_(payload.RecordId);
  const old = getRecord_(id);

  if (!old || !canAccessDistrict_(u, old.InstitutionDistrictName || old.DistrictName)) {
    throw new Error('Record not found or access denied.');
  }

  if (old.Status !== 'UPDATE_PENDING') {
    throw new Error('This record is not pending correction.');
  }

  // Validate beneficiary and institution details.
  // The same Rural/Urban master validation applies to corrections.
  validateBeneficiary_(payload, false);
  validateInstitutionDetails_(payload);

  const district = canonicalDistrictName_(payload.InstitutionDistrictName);
  const birthDistrict = canonicalDistrictName_(payload.BirthDistrict);
  const familyMembers = normalizeFamilyMembers_(payload.familyMembers);

  assertDistrictAccess_(u, district);

  const aadhaar = digits_(payload.AadhaarNumber);
  const ration = clean_(payload.RationCardNumber).toUpperCase();

  if (digits_(payload.ConfirmAadhaarNumber) !== aadhaar) {
    throw new Error('Aadhaar confirmation does not match.');
  }

  if (
    clean_(payload.ConfirmRationCardNumber).toUpperCase() !== ration
  ) {
    throw new Error('Ration card confirmation does not match.');
  }

  if (aadhaar.length !== 12) {
    throw new Error('Aadhaar number must contain 12 digits.');
  }

  if (!/^[6-9]\d{9}$/.test(digits_(payload.MobileNumber))) {
    throw new Error('Enter a valid mobile number.');
  }

  const dup = findDuplicate_(
    aadhaar, ration, id, payload.MemberName, payload.DateOfBirth
  );

  if (dup) {
    throw new Error(
      'Possible duplicate beneficiary found (' +
      (dup.DuplicateReason || 'IDENTITY_MATCH') + '): ' + dup.RecordId +
      '. Please verify the existing record before resubmitting.'
    );
  }

  const updates = {
    DistrictName: district,
    BirthDistrict: birthDistrict,

    InstitutionDistrictName: canonicalDistrictName_(
      payload.InstitutionDistrictName
    ),
    Geography: clean_(payload.Geography).toUpperCase(),
    HUDName: clean_(payload.HUDName),
    BlockName: clean_(payload.BlockName),
    PHCName: clean_(payload.PHCName),

    HMISCode: clean_(payload.HMISCode),
    SectorName: clean_(payload.SectorName),
    HSCName: clean_(payload.HSCName),
    NINNumber: clean_(payload.NINNumber),

    MemberName: clean_(payload.MemberName),
    DateOfBirth: clean_(payload.DateOfBirth),
    Gender: clean_(payload.Gender).toUpperCase(),

    AadhaarNumber: aadhaar,
    RationCardNumber: ration,
    MobileNumber: digits_(payload.MobileNumber),

    MultipleWorkersInFamily:
      clean_(payload.MultipleWorkersInFamily).toUpperCase(),

    Status: 'VERIFICATION_PENDING',
    UpdatedBy: u.email,
    UpdatedAt: now_(),

    CorrectionRemarks: clean_(payload.UpdateRemarks),
    Version: Number(old.Version || 1) + 1
  };

  // Replacement documents are optional during correction.
  [
    'RationFront',
    'RationBack'
  ].forEach(type => {
    const key = type + 'File';

    if (payload.documents && payload.documents[key]) {
      const doc = uploadOne_(
        payload.documents[key],
        type,
        id,
        u,
        district
      );

      updates[type + 'Url'] = doc.url;
    }
  });

  // Save field-level correction history.
  Object.keys(updates).forEach(k => {
    if (
      old[k] !== undefined &&
      String(old[k]) !== String(updates[k])
    ) {
      appendObject_(
        CFG.SHEETS.HISTORY,
        {
          HistoryId: Utilities.getUuid(),
          RecordId: id,
          FieldName: k,
          OldValue: String(old[k] || ''),
          NewValue: String(updates[k] || ''),
          UpdatedBy: u.email,
          UpdatedAt: now_()
        }
      );
    }
  });

  updateObject_(
    CFG.SHEETS.DATA,
    'RecordId',
    id,
    updates
  );

  saveFamilyMembers_(id, familyMembers, u.email, true);

  logVerification_(
    id,
    'CORRECTION_RESUBMITTED',
    clean_(payload.UpdateRemarks),
    u
  );

  audit_({
    UserId: u.userId,
    Email: u.email,
    Action: 'UPDATE_BENEFICIARY',
    RecordId: id,
    Details: 'Correction resubmitted'
  });

  return {
    ok: true,
    message: 'Corrections saved and sent back for verification.'
  };
}


/*******************************************************
 ADMIN FINAL APPROVAL
*******************************************************/

function adminApprove(token, recordId, remarks) {
  const u = requireRole_(token, ['ADMIN']);

  const rec = getRecord_(recordId);

  if (!rec) {
    throw new Error('Record not found.');
  }

  if (rec.Status !== 'VERIFIED') {
    throw new Error(
      'Only verified records can be finally approved.'
    );
  }

  updateObject_(
    CFG.SHEETS.DATA,
    'RecordId',
    recordId,
    {
      Status: 'APPROVED',
      ApprovedBy: u.email,
      ApprovedAt: now_(),
      UpdatedBy: u.email,
      UpdatedAt: now_(),
      VerifierRemarks: clean_(remarks) || rec.VerifierRemarks
    }
  );

  logVerification_(
    recordId,
    'ADMIN_APPROVED',
    remarks || 'Final approval',
    u
  );

  audit_({
    UserId: u.userId,
    Email: u.email,
    Action: 'ADMIN_APPROVE',
    RecordId: recordId,
    Details: clean_(remarks)
  });

  return {
    ok: true,
    message: 'Beneficiary finally approved.'
  };
}


/*******************************************************
 ADMIN CREATE / UPDATE USER
*******************************************************/

const ROLE_HEADERS_ = ['RoleId','RoleName','Description','BaseRole','PermissionsJson','Status','IsSystem','CreatedAt','UpdatedAt'];
const SYSTEM_ROLES_ = ['ADMIN','DATA_ENTRY','VERIFICATION','UPDATE_USER'];

function ensureRoleMaster_() {
  const ss = getSS_();
  let sh = ss.getSheetByName('Role_Master');
  if (!sh) sh = ss.insertSheet('Role_Master');
  if (sh.getLastRow() === 0) sh.getRange(1,1,1,ROLE_HEADERS_.length).setValues([ROLE_HEADERS_]);
  else ensureHeaders_(sh, ROLE_HEADERS_);
  sh.setFrozenRows(1);
  const existing = sh.getLastRow() > 1 ? sh.getRange(2,2,sh.getLastRow()-1,1).getDisplayValues().flat().map(x=>x.toUpperCase()) : [];
  const now = now_();
  const seeds = [
    ['ADMIN','System administrator','ADMIN',{ADMIN:true,DATA_ENTRY:true,VERIFICATION:true,UPDATE_USER:true}],
    ['DATA_ENTRY','Beneficiary data entry','DATA_ENTRY',{DATA_ENTRY:true}],
    ['VERIFICATION','Beneficiary verification','VERIFICATION',{VERIFICATION:true}],
    ['UPDATE_USER','Beneficiary correction/update','UPDATE_USER',{UPDATE_USER:true}]
  ];
  seeds.forEach(([name,desc,base,perms])=>{ if(!existing.includes(name)) sh.appendRow([Utilities.getUuid(),name,desc,base,JSON.stringify(perms),'ACTIVE',true,now,now]); });
  return sh;
}

function adminListRoles(token) {
  requireRole_(token,['ADMIN']);
  const sh=ensureRoleMaster_();
  const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,ROLE_HEADERS_.length).getValues():[];
  return {ok:true,roles:rows.map(r=>({RoleId:r[0],RoleName:r[1],Description:r[2],BaseRole:r[3],Permissions:(()=>{try{return JSON.parse(r[4]||'{}')}catch(e){return {}}})(),Status:r[5],IsSystem:!!r[6]}))};
}

function adminSaveRole(token,data) {
  requireRole_(token,['ADMIN']); data=data||{};
  const name=clean_(data.RoleName).toUpperCase().replace(/[^A-Z0-9_]/g,'_');
  const desc=clean_(data.Description); const base=clean_(data.BaseRole).toUpperCase();
  if(!/^[A-Z][A-Z0-9_]{2,39}$/.test(name)) throw new Error('Role name must be 3-40 characters (letters, numbers, underscore).');
  if(SYSTEM_ROLES_.includes(name)) throw new Error('System role names are reserved.');
  if(!['DATA_ENTRY','VERIFICATION','UPDATE_USER'].includes(base)) throw new Error('Choose a valid base workflow role.');
  const perms=data.Permissions||{}; const allowed={DATA_ENTRY:!!perms.DATA_ENTRY,VERIFICATION:!!perms.VERIFICATION,UPDATE_USER:!!perms.UPDATE_USER};
  if(!Object.values(allowed).some(Boolean)) throw new Error('Select at least one permission.');
  if(allowed[base]!==true) throw new Error('The selected base role permission must be enabled.');
  const sh=ensureRoleMaster_(); const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,ROLE_HEADERS_.length).getValues():[];
  let row=0;
  rows.forEach((r,i)=>{if(String(r[0])===String(data.RoleId||'') || String(r[1]).toUpperCase()===name) row=i+2;});
  if(row && sh.getRange(row,7).getValue()===true) throw new Error('System roles cannot be edited.');
  const obj=[row?sh.getRange(row,1).getValue():Utilities.getUuid(),name,desc,base,JSON.stringify(allowed),String(data.Status||'ACTIVE').toUpperCase(),false,row?sh.getRange(row,8).getValue():now_(),now_()];
  if(!['ACTIVE','INACTIVE'].includes(obj[5])) throw new Error('Invalid role status.');
  if(row) sh.getRange(row,1,1,obj.length).setValues([obj]); else sh.appendRow(obj);
  return {ok:true,message:'Role saved successfully.'};
}

function adminDeleteRole(token,roleId) {
  requireRole_(token,['ADMIN']); const sh=ensureRoleMaster_();
  const row=findRowByValue_(sh,1,roleId); if(!row) throw new Error('Role not found.');
  if(sh.getRange(row,7).getValue()===true) throw new Error('System roles cannot be deleted.');
  const roleName=String(sh.getRange(row,2).getValue()).toUpperCase();
  const users=getSheet_(CFG.SHEETS.USERS); const vals=users.getLastRow()>1?users.getRange(2,4,users.getLastRow()-1,1).getDisplayValues().flat():[];
  if(vals.some(v=>String(v).toUpperCase()===roleName)) throw new Error('This role is assigned to staff users. Reassign them before deletion.');
  sh.deleteRow(row); return {ok:true,message:'Role deleted.'};
}

function adminSaveUser(token, data) {
  const admin = requireRole_(token, ['ADMIN']);

  data = data || {};

  const email = clean_(data.Email).toLowerCase();
  const name = clean_(data.DisplayName);
  const role = clean_(data.Role).toUpperCase();
  const status = clean_(data.Status || 'ACTIVE').toUpperCase();

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error('Enter a valid email address.');
  }

  if (!name) throw new Error('Enter display name.');

  const roleRows=adminListRoles(token).roles;
  const roleDef=roleRows.find(r=>r.RoleName===role && r.Status==='ACTIVE');
  if (!roleDef) throw new Error('Select an active role.');

  if (!['ACTIVE', 'INACTIVE'].includes(status)) {
    throw new Error('Invalid account status.');
  }

  let districts;

  if (role === 'ADMIN' || roleDef.BaseRole === 'ADMIN') {
    districts = 'ALL';
  } else {
    const selected = data.Districts;

    const normalized = normalizeDistrictList_(selected);

    if (!normalized.length) {
      throw new Error('Select at least one district.');
    }

    districts = normalized.join(',');
  }

  const sh = getSheet_(CFG.SHEETS.USERS);
  const row = findRowByValue_(sh, 2, email);
  // New staff accounts receive a temporary default password unless the admin supplies one.
  const password = String(data.Password || (row ? '' : '12345678'));

  if (!row && password.length < 8) {
    throw new Error('New user password must be at least 8 characters.');
  }

  const salt = row
    ? String(sh.getRange(row, 7).getValue())
    : Utilities.getUuid().replace(/-/g, '');

  const obj = {
    UserId: row ? sh.getRange(row, 1).getValue() : Utilities.getUuid(),
    Email: email,
    DisplayName: name,
    Role: role,
    Districts: districts,
    Status: status,
    PasswordSalt: salt,
    PasswordHash: password
      ? hashPassword_(password, salt)
      : (row ? sh.getRange(row, 8).getValue() : ''),
    MustChangePassword: password
      ? true
      : (row ? sh.getRange(row, 9).getValue() : true),
    CreatedAt: row ? sh.getRange(row, 10).getValue() : now_(),
    UpdatedAt: now_()
  };

  if (row) {
    writeObjectToRow_(sh, row, obj);
  } else {
    appendObject_(CFG.SHEETS.USERS, obj);
  }

  audit_({
    UserId: admin.userId,
    Email: admin.email,
    Action: row ? 'UPDATE_USER_ACCOUNT' : 'CREATE_USER_ACCOUNT',
    Details: email + ' / ' + role + ' / ' + districts
  });

  return {
    ok: true,
    message: 'User account saved successfully.',
    districts: districts
  };
}



/**
 * Run manually from the Apps Script editor only when you need to reset
 * the configured administrator account to the temporary default password.
 * The user must change it after login.
 */
function resetAdminPasswordToDefault() {
  const sh = getSheet_(CFG.SHEETS.USERS);
  const row = findRowByValue_(sh, 2, CFG.ADMIN_EMAIL.toLowerCase());
  if (!row) throw new Error('Configured administrator account was not found. Run setupASHA() first.');

  const salt = Utilities.getUuid().replace(/-/g, '');
  sh.getRange(row, 7, 1, 5).setValues([[
    salt,
    hashPassword_('12345678', salt),
    true,
    sh.getRange(row, 10).getValue() || now_(),
    now_()
  ]]);

  audit_({
    UserId: sh.getRange(row, 1).getValue(),
    Email: CFG.ADMIN_EMAIL.toLowerCase(),
    Action: 'ADMIN_PASSWORD_RESET',
    Details: 'Administrator password reset to temporary default; change required at next login.'
  });

  return { ok: true, email: CFG.ADMIN_EMAIL.toLowerCase(), temporaryPassword: '12345678' };
}

/*******************************************************
 ADMIN LIST USERS
*******************************************************/

function adminListUsers(token) {
  requireRole_(token, ['ADMIN']);

  const sh = getSheet_(CFG.SHEETS.USERS);
  const vals = sh.getDataRange().getValues();

  return {
    ok: true,

    users: vals.slice(1).map(r => ({
      UserId: r[0],
      Email: r[1],
      DisplayName: r[2],
      Role: r[3],
      Districts: r[4],
      Status: r[5],
      MustChangePassword: r[8]
    }))
  };
}


/*******************************************************
 CHANGE PASSWORD
*******************************************************/

function changePassword(token, oldPassword, newPassword) {
  const u = requireSession_(token);

  if (String(newPassword || '').length < 8) {
    throw new Error(
      'New password must be at least 8 characters.'
    );
  }

  const sh = getSheet_(u.role === 'INSTITUTION_USER' ? CFG.SHEETS.INSTITUTION_USERS : CFG.SHEETS.USERS);
  const row = findRowByValue_(sh, 2, u.email);
  if (!row) throw new Error('User account not found.');
  const headers = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
  const col = name => headers.indexOf(name) + 1;
  const saltCol = col('PasswordSalt'), hashCol = col('PasswordHash'), mustCol = col('MustChangePassword'), updatedCol = col('UpdatedAt');
  const salt = String(sh.getRange(row, saltCol).getValue());
  const oldHash = String(sh.getRange(row, hashCol).getValue());
  if (hashPassword_(String(oldPassword || ''), salt) !== oldHash) throw new Error('Current password is incorrect.');
  const newSalt = Utilities.getUuid().replace(/-/g, '');
  sh.getRange(row, saltCol).setValue(newSalt);
  sh.getRange(row, hashCol).setValue(hashPassword_(newPassword, newSalt));
  sh.getRange(row, mustCol).setValue(false);
  sh.getRange(row, updatedCol).setValue(now_());

  const cache = CacheService.getScriptCache();
  const tokenData = getSession_(token);

  tokenData.mustChangePassword = false;

  cache.put(
    'ASHA_SESSION_' + token,
    JSON.stringify(tokenData),
    CFG.SESSION_SECONDS
  );

  audit_({
    UserId: u.userId,
    Email: u.email,
    Action: 'CHANGE_PASSWORD',
    Details: 'Password changed'
  });

  return {
    ok: true,
    message: 'Password changed successfully.'
  };
}


/*******************************************************
 ADMIN DISTRICT REPORT
*******************************************************/

function getDashboardReport(token) {
  requireRole_(token, ['ADMIN']);

  const sh = getSheet_(CFG.SHEETS.DATA);
  const vals = sh.getDataRange().getValues();
  const headers = vals[0] || [];

  const counts = {};

  CFG.DISTRICT_LIST.forEach(d => {
    counts[d] = {
      total: 0,
      pending: 0,
      verified: 0,
      approved: 0,
      returned: 0
    };
  });

  for (let i = 1; i < vals.length; i++) {
    const r = objectFromArray_(headers, vals[i]);

    let district;

    try {
      district = canonicalDistrictName_(r.InstitutionDistrictName || r.DistrictName);
    } catch (e) {
      continue;
    }

    const c = counts[district];

    c.total++;

    if (r.Status === 'VERIFICATION_PENDING') c.pending++;
    if (r.Status === 'VERIFIED') c.verified++;
    if (r.Status === 'APPROVED') c.approved++;
    if (r.Status === 'UPDATE_PENDING') c.returned++;
  }

  return {
    ok: true,
    rows: Object.keys(counts).map(d => ({
      district: d,
      ...counts[d]
    }))
  };
}




/*******************************************************
 ADMIN INSTITUTION-WISE ENTRY & DOCUMENT DASHBOARD
 Aggregates records by the complete institution hierarchy.
 Document URLs are returned only to ADMIN users.
*******************************************************/
function getInstitutionDashboard(token, filters) {
  // Dashboard is available to every authenticated staff role.
  // Records are restricted to the user's assigned district(s).
  const u = requireSession_(token);
  filters = filters || {};

  const dataSh = getSheet_(CFG.SHEETS.DATA);
  const dataVals = dataSh.getDataRange().getDisplayValues();
  if (!dataVals.length) {
    return { ok: true, totals: { records: 0, documents: 0, aadhaarFront: 0, aadhaarBack: 0, rationFront: 0, rationBack: 0, missingAadhaar: 0 }, rows: [] };
  }

  const dataHeaders = dataVals[0].map(v => String(v || '').trim());
  const docSh = getSheet_(CFG.SHEETS.DOCS);
  const docVals = docSh.getDataRange().getDisplayValues();
  const docHeaders = docVals.length ? docVals[0].map(v => String(v || '').trim()) : [];

  const docsByRecord = {};
  const docTotals = { documents: 0, aadhaarFront: 0, aadhaarBack: 0, rationFront: 0, rationBack: 0 };
  for (let i = 1; i < docVals.length; i++) {
    const d = objectFromArray_(docHeaders, docVals[i]);
    const rid = clean_(d.RecordId);
    if (!rid) continue;
    if (!docsByRecord[rid]) docsByRecord[rid] = [];
    docsByRecord[rid].push({
      documentType: clean_(d.DocumentType),
      fileName: clean_(d.FileName),
      driveUrl: clean_(d.DriveUrl),
      uploadedAt: clean_(d.UploadedAt)
    });
    docTotals.documents++;
    const type = clean_(d.DocumentType).toLowerCase();
    if (type === 'aadhaarfront') docTotals.aadhaarFront++;
    if (type === 'aadhaarback') docTotals.aadhaarBack++;
    if (type === 'rationfront') docTotals.rationFront++;
    if (type === 'rationback') docTotals.rationBack++;
  }

  const groups = {};
  let recordTotal = 0;
  let missingAadhaar = 0;
  const wantedDistrict = clean_(filters.district).toLowerCase();
  if (wantedDistrict && wantedDistrict !== 'all' &&
      !canAccessDistrict_(u, filters.district)) {
    throw new Error('You are not assigned to the selected district.');
  }
  const q = clean_(filters.search).toLowerCase();

  for (let i = 1; i < dataVals.length; i++) {
    const r = objectFromArray_(dataHeaders, dataVals[i]);
    const district = clean_(r.InstitutionDistrictName || r.DistrictName);
    if (!canAccessDistrict_(u, district)) continue;
    if (!matchesInstitutionAssignment_(u, r)) continue;
    const geography = clean_(r.Geography);
    const hud = clean_(r.HUDName);
    const block = clean_(r.BlockName);
    const phc = clean_(r.PHCName);
    const unit = geography.toUpperCase() === 'RURAL'
      ? clean_(r.HSCName)
      : clean_(r.SectorName);
    const unitLabel = geography.toUpperCase() === 'RURAL' ? 'HSC' : 'Sector';
    const institutionKey = [district, geography, hud, block, phc, unitLabel, unit].join(' | ');

    if (wantedDistrict && wantedDistrict !== 'all' && district.toLowerCase() !== wantedDistrict) continue;
    if (q && ![district, geography, hud, block, phc, unit, r.MemberName, r.RecordId]
      .some(v => String(v || '').toLowerCase().includes(q))) continue;

    if (!groups[institutionKey]) {
      groups[institutionKey] = {
        key: institutionKey, district, geography, hud, block, phc,
        unitLabel, unit, records: 0, documents: 0,
        aadhaarFront: 0, aadhaarBack: 0, rationFront: 0, rationBack: 0,
        missingAadhaar: 0, recordList: []
      };
    }
    const g = groups[institutionKey];
    const rid = clean_(r.RecordId);
    const docs = docsByRecord[rid] || [];
    const present = {};
    docs.forEach(d => { present[d.documentType.toLowerCase()] = true; });

    g.records++;
    recordTotal++;
    g.documents += docs.length;
    if (present.aadhaarfront) g.aadhaarFront++;
    if (present.aadhaarback) g.aadhaarBack++;
    if (present.rationfront) g.rationFront++;
    if (present.rationback) g.rationBack++;
    if (!present.aadhaarfront || !present.aadhaarback) {
      g.missingAadhaar++;
      missingAadhaar++;
    }

    g.recordList.push({
      recordId: rid,
      memberName: clean_(r.MemberName),
      status: clean_(r.Status),
      documentCount: docs.length,
      aadhaarFront: !!present.aadhaarfront,
      aadhaarBack: !!present.aadhaarback
    });
  }

  const rows = Object.keys(groups).map(k => groups[k]).sort((a, b) =>
    (a.district + a.hud + a.block + a.phc + a.unit).localeCompare(b.district + b.hud + b.block + b.phc + b.unit)
  );

  const visibleDocTotals = rows.reduce((t, r) => {
    t.documents += r.documents;
    t.aadhaarFront += r.aadhaarFront;
    t.aadhaarBack += r.aadhaarBack;
    t.rationFront += r.rationFront;
    t.rationBack += r.rationBack;
    return t;
  }, { documents: 0, aadhaarFront: 0, aadhaarBack: 0, rationFront: 0, rationBack: 0 });

  return {
    ok: true,
    totals: {
      records: recordTotal,
      documents: visibleDocTotals.documents,
      aadhaarFront: visibleDocTotals.aadhaarFront,
      aadhaarBack: visibleDocTotals.aadhaarBack,
      rationFront: visibleDocTotals.rationFront,
      rationBack: visibleDocTotals.rationBack,
      missingAadhaar: missingAadhaar
    },
    rows: rows
  };
}


/*******************************************************
 PUBLIC INSTITUTION DASHBOARD
 No login required. Returns aggregate-only information.
 Never returns beneficiary names, record IDs, Aadhaar/mobile/
 ration-card numbers, family data, or document URLs.
*******************************************************/
function getPublicInstitutionDashboard(filters) {
  filters = filters || {};
  const wantedDistrict = clean_(filters.district).toLowerCase();
  const q = clean_(filters.search).toLowerCase();
  const dataSh = getSheet_(CFG.SHEETS.DATA);
  const dataVals = dataSh.getDataRange().getDisplayValues();
  const docSh = getSheet_(CFG.SHEETS.DOCS);
  const docVals = docSh.getDataRange().getDisplayValues();

  const dataHeaders = dataVals.length ? dataVals[0].map(v => String(v || '').trim()) : [];
  const docHeaders = docVals.length ? docVals[0].map(v => String(v || '').trim()) : [];
  const docsByRecord = {};
  const totals = { records: 0, documents: 0, aadhaarFront: 0, aadhaarBack: 0, rationFront: 0, rationBack: 0, missingAadhaar: 0 };

  for (let i = 1; i < docVals.length; i++) {
    const d = objectFromArray_(docHeaders, docVals[i]);
    const rid = clean_(d.RecordId);
    if (!rid) continue;
    if (!docsByRecord[rid]) docsByRecord[rid] = {};
    const type = clean_(d.DocumentType).toLowerCase();
    if (type) docsByRecord[rid][type] = true;
  }

  const groups = {};
  for (let i = 1; i < dataVals.length; i++) {
    const r = objectFromArray_(dataHeaders, dataVals[i]);
    const district = clean_(r.InstitutionDistrictName || r.DistrictName);
    if (!district) continue;
    if (wantedDistrict && wantedDistrict !== 'all' && district.toLowerCase() !== wantedDistrict) continue;

    const geography = clean_(r.Geography);
    const hud = clean_(r.HUDName);
    const block = clean_(r.BlockName);
    const phc = clean_(r.PHCName);
    const unit = geography.toUpperCase() === 'RURAL' ? clean_(r.HSCName) : clean_(r.SectorName);
    const unitLabel = geography.toUpperCase() === 'RURAL' ? 'HSC' : 'Sector';
    if (q && ![district, geography, hud, block, phc, unit].some(v => String(v || '').toLowerCase().includes(q))) continue;

    const key = [district, geography, hud, block, phc, unitLabel, unit].join(' | ');
    if (!groups[key]) groups[key] = {
      district, geography, hud, block, phc, unitLabel, unit,
      records: 0, documents: 0, aadhaarFront: 0, aadhaarBack: 0,
      rationFront: 0, rationBack: 0, missingAadhaar: 0,
      pending: 0, updatePending: 0, verified: 0, approved: 0
    };

    const g = groups[key];
    const rid = clean_(r.RecordId);
    const docs = docsByRecord[rid] || {};
    g.records++;
    totals.records++;
    const docCount = Object.keys(docs).length;
    g.documents += docCount;
    totals.documents += docCount;
    if (docs.aadhaarfront) { g.aadhaarFront++; totals.aadhaarFront++; }
    if (docs.aadhaarback) { g.aadhaarBack++; totals.aadhaarBack++; }
    if (docs.rationfront) { g.rationFront++; totals.rationFront++; }
    if (docs.rationback) { g.rationBack++; totals.rationBack++; }
    if (!docs.aadhaarfront || !docs.aadhaarback) { g.missingAadhaar++; totals.missingAadhaar++; }

    const status = clean_(r.Status).toUpperCase();
    if (status === 'VERIFICATION_PENDING') g.pending++;
    else if (status === 'UPDATE_PENDING') g.updatePending++;
    else if (status === 'VERIFIED') g.verified++;
    else if (status === 'APPROVED' || status === 'ADMIN_APPROVED') g.approved++;
  }

  const rows = Object.keys(groups).map(k => groups[k]).sort((a, b) =>
    (a.district + a.hud + a.block + a.phc + a.unit).localeCompare(b.district + b.hud + b.block + b.phc + b.unit)
  );
  return { ok: true, districts: CFG.DISTRICT_LIST, totals, rows };
}


/*******************************************************
 PUBLIC DISTRICT-WISE REPORT
 No login. Aggregate counts only; no beneficiary data returned.
*******************************************************/
function getPublicDistrictReport() {
  const sh = getSheet_(CFG.SHEETS.DATA);
  const vals = sh.getDataRange().getValues();
  const headers = vals[0] || [];

  const counts = {};
  CFG.DISTRICT_LIST.forEach(d => {
    counts[d] = { total: 0, pending: 0, returned: 0, verified: 0, approved: 0 };
  });

  for (let i = 1; i < vals.length; i++) {
    const r = objectFromArray_(headers, vals[i]);
    let district;
    try {
      district = canonicalDistrictName_(r.InstitutionDistrictName || r.DistrictName);
    } catch (e) { continue; }

    const c = counts[district];
    const s = clean_(r.Status).toUpperCase();
    c.total++;
    if (s === 'VERIFICATION_PENDING') c.pending++;
    else if (s === 'UPDATE_PENDING') c.returned++;
    else if (s === 'VERIFIED') c.verified++;
    else if (s === 'APPROVED') c.approved++;
  }

  const rows = CFG.DISTRICT_LIST.map(d => Object.assign({ district: d }, counts[d]));
  const totals = rows.reduce((t, r) => {
    ['total', 'pending', 'returned', 'verified', 'approved'].forEach(k => t[k] += r[k]);
    return t;
  }, { total: 0, pending: 0, returned: 0, verified: 0, approved: 0 });

  return { ok: true, generatedAt: now_(), totals: totals, rows: rows };
}


/*******************************************************
 ADMIN VIEW: DOCUMENTS FOR ONE BENEFICIARY RECORD
*******************************************************/
function getInstitutionRecordDocuments(token, recordId) {
  requireRole_(token, ['ADMIN']);
  const id = clean_(recordId);
  if (!id) throw new Error('Record ID is required.');

  const rec = getRecord_(id);
  if (!rec) throw new Error('Beneficiary record not found.');

  const sh = getSheet_(CFG.SHEETS.DOCS);
  const vals = sh.getDataRange().getDisplayValues();
  if (vals.length < 2) return { ok: true, recordId: id, memberName: clean_(rec.MemberName), documents: [] };

  const headers = vals[0].map(v => String(v || '').trim());
  const documents = [];
  for (let i = 1; i < vals.length; i++) {
    const d = objectFromArray_(headers, vals[i]);
    if (clean_(d.RecordId) !== id) continue;
    documents.push({
      documentType: clean_(d.DocumentType),
      fileName: clean_(d.FileName),
      driveUrl: clean_(d.DriveUrl),
      uploadedAt: clean_(d.UploadedAt)
    });
  }

  return {
    ok: true,
    recordId: id,
    memberName: clean_(rec.MemberName),
    documents: documents
  };
}

/*******************************************************
 DOCUMENT UPLOADS
*******************************************************/


function uploadDocuments_(u, docs, recordId, district) {
  docs = docs || {};
  // Aadhaar front and back are mandatory for every new beneficiary submission.
  if (!docs.AadhaarFront || !docs.AadhaarBack) {
    throw new Error('Aadhaar Card Front Side and Back Side uploads are mandatory.');
  }

  const aliases = {
    AadhaarFront: ['AadhaarFront'],
    AadhaarBack: ['AadhaarBack'],
    RationFront: ['RationFront', 'RationFrontFile'],
    RationBack: ['RationBack', 'RationBackFile']
  };
  const result = {
    AadhaarFrontUrl: '',
    AadhaarBackUrl: '',
    RationFrontUrl: '',
    RationBackUrl: ''
  };

  Object.keys(aliases).forEach(type => {
    const suppliedKey = aliases[type].find(key => docs[key]);
    if (!suppliedKey) return; // Ration-card photographs remain optional.
    const doc = uploadOne_(docs[suppliedKey], type, recordId, u, district);
    result[type + 'Url'] = doc.url;
  });

  return result;
}

function uploadOne_(file, type, recordId, u, district) {
  if (!file || !file.data || !file.mimeType) {
    throw new Error('Invalid document upload: ' + type);
  }

  const allowed = [
    'image/jpeg',
    'image/jpg',
    'image/png',
    'application/pdf'
  ];

  if (!allowed.includes(String(file.mimeType).toLowerCase())) {
    throw new Error('Only JPG, PNG or PDF files are allowed.');
  }

  const bytes = Utilities.base64Decode(String(file.data));

  if (bytes.length > CFG.MAX_FILE_BYTES) {
    throw new Error('Each document must be 10 MB or smaller.');
  }

  const folderId = CFG.DRIVE_FOLDER_ID ||
    PropertiesService.getScriptProperties()
      .getProperty('ASHA_DRIVE_FOLDER_ID');

  if (!folderId) {
    throw new Error(
      'Document folder is not configured. Run setupASHA().'
    );
  }

  const safeName = String(file.name || type)
    .replace(/[^\w.\-]/g, '_')
    .slice(0, 100);

  const blob = Utilities.newBlob(
    bytes,
    file.mimeType,
    safeName
  );

  const folder = DriveApp.getFolderById(folderId);
  const driveFile = folder.createFile(blob);

  shareDocumentWithAssignedStaff_(
    driveFile,
    district,
    u.email
  );

  appendObject_(
    CFG.SHEETS.DOCS,
    {
      DocumentId: Utilities.getUuid(),
      RecordId: recordId,
      DocumentType: type,
      FileName: safeName,
      DriveFileId: driveFile.getId(),
      DriveUrl: driveFile.getUrl(),
      UploadedBy: u.email,
      UploadedAt: now_()
    }
  );

  return {
    id: driveFile.getId(),
    url: driveFile.getUrl()
  };
}


/*******************************************************
 SHARE DOCUMENT WITH ASSIGNED STAFF
*******************************************************/

function shareDocumentWithAssignedStaff_(
  driveFile,
  district,
  uploaderEmail
) {
  const sh = getSheet_(CFG.SHEETS.USERS);
  const vals = sh.getDataRange().getValues();

  const districtName = canonicalDistrictName_(district);

  for (let i = 1; i < vals.length; i++) {
    const email = String(vals[i][1] || '').toLowerCase();
    const role = String(vals[i][3] || '').toUpperCase();
    const assigned = parseDistricts_(vals[i][4]);
    const status = String(vals[i][5] || '').toUpperCase();

    if (
      !email ||
      email === String(uploaderEmail).toLowerCase() ||
      status !== 'ACTIVE'
    ) {
      continue;
    }

    const hasAccess =
      role === 'ADMIN' ||
      assigned.includes('ALL') ||
      assigned.some(d => districtKey_(d) === districtKey_(districtName));

    if (
      hasAccess &&
      ['ADMIN', 'VERIFICATION', 'UPDATE_USER'].includes(role)
    ) {
      try {
        driveFile.addViewer(email);
      } catch (err) {
        // Check Drive sharing permissions if Workspace policy blocks access.
      }
    }
  }
}


/*******************************************************
 BENEFICIARY VALIDATION
*******************************************************/
function validateBeneficiary_(p, requireDocs) {
  const required = [
    'BirthDistrict',
    'MemberName',
    'DateOfBirth',
    'Gender',
    'AadhaarNumber',
    'ConfirmAadhaarNumber',
    'RationCardNumber',
    'ConfirmRationCardNumber',
    'MobileNumber',
    'MultipleWorkersInFamily'
  ];

  required.forEach(k => {
    if (!clean_(p[k])) {
      throw new Error('Required field missing: ' + k);
    }
  });

p.DateOfBirth = normalizeDOB_(
  p.DateOfBirth || p.DOB || p.dateOfBirth,
  'Beneficiary Date of Birth'
);
  if (
    !['MALE', 'FEMALE', 'OTHER']
      .includes(String(p.Gender).toUpperCase())
  ) {
    throw new Error('Select a valid gender.');
  }

  if (
    !['YES', 'NO']
      .includes(String(p.MultipleWorkersInFamily).toUpperCase())
  ) {
    throw new Error(
      'Select Yes or No for multiple workers in family.'
    );
  }
}

/*******************************************************
 FAMILY MEMBER DETAILS
 The browser sends: name, relationship, gender, DateOfBirth,
 workerCategory (camelCase). Both camelCase and PascalCase
 field names are accepted here.
*******************************************************/

function normalizeFamilyMembers_(rows) {
  if (!Array.isArray(rows) || rows.length === 0) {
    throw new Error('Add at least one family member.');
  }

  if (rows.length > 50) {
    throw new Error('Maximum 50 family members are allowed.');
  }

  const currentYear = new Date().getFullYear();

  return rows.map((r, index) => {
    const rowNo = index + 1;

    const name = clean_(
      r.name || r.Name || r.FamilyMemberName || r.MemberName
    );

    const relationship = clean_(
      r.relationship || r.Relationship
    ).toUpperCase();

    const gender = clean_(
      r.gender || r.Gender
    ).toUpperCase();

    const worker = clean_(
      r.workerCategory || r.WorkerCategory || r.Worker
    ).toUpperCase();

    // Read DOB from supported form field names.
    const rawDOB = clean_(
      r.DateOfBirth ||
      r.DOB ||
      r.dateOfBirth ||
      r.dob ||
      r.date_of_birth ||
      ''
    );

    let formattedDOB = '';

    if (!rawDOB) {
      throw new Error(
        'Family Member Date of Birth is required - Row ' + rowNo + '.'
      );
    }

    // Accept DD-MM-YYYY.
    if (/^\d{2}-\d{2}-\d{4}$/.test(rawDOB)) {

      formattedDOB = validateAndFormatDOB_(
        rawDOB,
        'Family Member Date of Birth - Row ' + rowNo
      );

    // Accept HTML date input: YYYY-MM-DD.
    } else if (/^\d{4}-\d{2}-\d{2}$/.test(rawDOB)) {

      const parts = rawDOB.split('-');

      const convertedDOB =
        parts[2] + '-' + parts[1] + '-' + parts[0];

      formattedDOB = validateAndFormatDOB_(
        convertedDOB,
        'Family Member Date of Birth - Row ' + rowNo
      );

    // Legacy year-only entry.
    } else if (/^\d{4}$/.test(rawDOB)) {

      const year = Number(rawDOB);

      if (year < 1900 || year > currentYear) {
        throw new Error(
          'Family Member Year of Birth - Row ' + rowNo +
          ' must be between 1900 and ' + currentYear + '.'
        );
      }

      formattedDOB = '01-01-' + rawDOB;

    } else {

      throw new Error(
        'Family Member Date of Birth - Row ' + rowNo +
        ' must be in DD-MM-YYYY format (e.g. 15-08-1995).'
      );
    }

    if (!name) {
      throw new Error(
        'Family Member Name is required - Row ' + rowNo + '.'
      );
    }

    if (!relationship) {
      throw new Error(
        'Relationship is required - Row ' + rowNo + '.'
      );
    }

    if (!['MALE', 'FEMALE', 'OTHER', 'TRANSGENDER'].includes(gender)) {
      throw new Error(
        'Select a valid Gender - Row ' + rowNo + '.'
      );
    }

    if (!worker) {
      throw new Error(
        'Worker Category is required - Row ' + rowNo + '.'
      );
    }

    return {
      FamilyMemberName: name,
      Relationship: relationship,
      Gender: gender,
      DateOfBirth: formattedDOB,
      WorkerCategory: worker
    };
  });
}

function saveFamilyMembers_(recordId, members, email, replaceExisting) {
  const sh = getSheet_(CFG.SHEETS.FAMILY);
  if (replaceExisting && sh.getLastRow() >= 2) {
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const recordCol = headers.indexOf('RecordId') + 1;
    if (recordCol > 0) {
      const ids = sh.getRange(2, recordCol, sh.getLastRow() - 1, 1).getDisplayValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === String(recordId)) sh.deleteRow(i + 2);
      }
    }
  }
  members.forEach(m => appendObject_(CFG.SHEETS.FAMILY, {
    FamilyMemberId: Utilities.getUuid(),
    RecordId: recordId,
    FamilyMemberName: m.FamilyMemberName,
    Relationship: m.Relationship,
    Gender: m.Gender,
    DateOfBirth: m.DateOfBirth,
    WorkerCategory: m.WorkerCategory,
    CreatedBy: email,
    CreatedAt: now_(),
    UpdatedBy: email,
    UpdatedAt: now_()
  }));
}

function getFamilyMembers_(recordId) {
  const sh = getSheet_(CFG.SHEETS.FAMILY);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1)
    .map(row => objectFromArray_(headers, row))
    .filter(r => String(r.RecordId) === String(recordId))
    .map(r => ({
      FamilyMemberName: r.FamilyMemberName,
      Relationship: r.Relationship,
      Gender: r.Gender,
      DateOfBirth: r.DateOfBirth,
      WorkerCategory: r.WorkerCategory
    }));
}



function normalizeDOB_(value, fieldName) {
  fieldName = fieldName || 'Date of Birth';

  const raw = clean_(value);

  if (!raw) {
    throw new Error(fieldName + ' is required.');
  }

  let dob = raw;

  // HTML date input: YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}$/.test(dob)) {
    const p = dob.split('-');
    dob = p[2] + '-' + p[1] + '-' + p[0];
  }

  // Required format: DD-MM-YYYY
  const match = dob.match(/^(\d{2})-(\d{2})-(\d{4})$/);

  if (!match) {
    throw new Error(
      fieldName + ' must be in DD-MM-YYYY format.'
    );
  }

  const day = Number(match[1]);
  const month = Number(match[2]);
  const year = Number(match[3]);

  const date = new Date(year, month - 1, day);

  if (
    date.getFullYear() !== year ||
    date.getMonth() !== month - 1 ||
    date.getDate() !== day
  ) {
    throw new Error(fieldName + ' is not a valid date.');
  }

  const today = new Date();
  today.setHours(23, 59, 59, 999);

  if (year < 1900 || date > today) {
    throw new Error(fieldName + ' must be a valid date.');
  }

  return dob;
}


/*******************************************************
 DASHBOARD STATISTICS
*******************************************************/

function getStats_(u) {
  const sh = getSheet_(CFG.SHEETS.DATA);
  const vals = sh.getDataRange().getValues();
  const headers = vals[0] || [];

  const stats = {
    total: 0,
    verificationPending: 0,
    updatePending: 0,
    verified: 0,
    approved: 0
  };

  for (let i = 1; i < vals.length; i++) {
    const r = objectFromArray_(headers, vals[i]);

    if (!canAccessDistrict_(u, r.InstitutionDistrictName || r.DistrictName) || !matchesInstitutionAssignment_(u, r)) {
      continue;
    }

    stats.total++;

    if (r.Status === 'VERIFICATION_PENDING') {
      stats.verificationPending++;
    }

    if (r.Status === 'UPDATE_PENDING') {
      stats.updatePending++;
    }

    if (r.Status === 'VERIFIED') {
      stats.verified++;
    }

    if (r.Status === 'APPROVED') {
      stats.approved++;
    }
  }

  return stats;
}


function validateAndFormatDOB_(value, fieldName) {
  const dob = clean_(value);
  const label = fieldName || 'Date of Birth';

  const match = dob.match(/^(\d{2})-(\d{2})-(\d{4})$/);

  if (!match) {
    throw new Error(label + ' must be in DD-MM-YYYY format.');
  }

  const day = Number(match[1]);
  const month = Number(match[2]);
  const year = Number(match[3]);

  if (year < 1900) {
    throw new Error(label + ' year must be 1900 or later.');
  }

  const date = new Date(Date.UTC(year, month - 1, day));

  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    throw new Error('Enter a valid ' + label + '.');
  }

  const today = Utilities.formatDate(
    new Date(),
    CFG.TIME_ZONE,
    'yyyy-MM-dd'
  );

  const enteredDate =
    year + '-' +
    String(month).padStart(2, '0') + '-' +
    String(day).padStart(2, '0');

  if (enteredDate > today) {
    throw new Error(label + ' cannot be a future date.');
  }

  return (
    String(day).padStart(2, '0') + '-' +
    String(month).padStart(2, '0') + '-' +
    String(year)
  );
}


/*******************************************************
 INSTITUTION USER MANAGEMENT AND ASSIGNMENT SCOPE
*******************************************************/
function institutionUserList(token) {
  requireRole_(token, ['ADMIN']);
  const sh = getSheet_(CFG.SHEETS.INSTITUTION_USERS);
  const vals = sh.getDataRange().getValues();
  return { ok:true, users: vals.slice(1).filter(r => r[0]).map(r => ({
    UserId:r[0], Email:r[1], DisplayName:r[2], Status:r[3],
    AssignmentLevel:r[7], District:r[8], Geography:r[9], HUD:r[10], Block:r[11], PHC:r[12], HSC:r[13], Sector:r[14]
  })) };
}

function institutionUserSave(token, data) {
  const admin = requireRole_(token, ['ADMIN']);
  data = data || {};
  const email = clean_(data.Email).toLowerCase();
  const name = clean_(data.DisplayName);
  const status = clean_(data.Status || 'ACTIVE').toUpperCase();
  const level = clean_(data.AssignmentLevel).toUpperCase();
  const district = canonicalDistrictName_(data.District);
  const geography = clean_(data.Geography).toUpperCase();
  const hud = clean_(data.HUD), block = clean_(data.Block), phc = clean_(data.PHC);
  const hsc = clean_(data.HSC), sector = clean_(data.Sector);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Enter a valid email address.');
  if (!name) throw new Error('Enter display name.');
  if (!['ACTIVE','INACTIVE'].includes(status)) throw new Error('Invalid account status.');
  if (!['PHC','HSC','SECTOR'].includes(level)) throw new Error('Select PHC, Rural HSC or Urban Sector assignment.');
  if (!['RURAL','URBAN'].includes(geography)) throw new Error('Select Rural or Urban geography.');
  if (!hud || !block || !phc) throw new Error('Select HUD, Block and PHC.');
  if (level === 'HSC' && (geography !== 'RURAL' || !hsc)) throw new Error('Rural HSC assignment requires a selected HSC.');
  if (level === 'SECTOR' && (geography !== 'URBAN' || !sector)) throw new Error('Urban Sector assignment requires a Sector name.');
  if (level === 'PHC' && geography === 'RURAL' && !phc) throw new Error('Select PHC.');
  const master = readLocationMaster_();
  const norm = v => clean_(v).toLowerCase();
  const valid = master.some(r => norm(getMasterValue_(r,['District Name','District']))===norm(district) && norm(getMasterValue_(r,['geography','Geography']))===norm(geography) && norm(getMasterValue_(r,['HUD Name','HUD']))===norm(hud) && norm(getMasterValue_(r,['Block Name','Block']))===norm(block) && norm(getMasterValue_(r,['PHC Name','PHC']))===norm(phc) && (level!=='HSC' || norm(getMasterValue_(r,['HSC Name','HSC']))===norm(hsc)));
  if (!valid) throw new Error('Selected institution hierarchy was not found in Location_Master.');
  const staffExisting = findRowByValue_(getSheet_(CFG.SHEETS.USERS), 2, email);
  const sh = getSheet_(CFG.SHEETS.INSTITUTION_USERS);
  const row = findRowByValue_(sh, 2, email);
  if (staffExisting && !row) throw new Error('This email is already registered as a staff user. Use a different email address.');
  const password = String(data.Password || (row ? '' : '12345678'));
  if (!row && password.length < 8) throw new Error('Password must be at least 8 characters.');
  const salt = row ? String(sh.getRange(row,5).getValue()) : Utilities.getUuid().replace(/-/g,'');
  const oldHash = row ? sh.getRange(row,6).getValue() : '';
  const obj = { UserId:row?sh.getRange(row,1).getValue():Utilities.getUuid(), Email:email, DisplayName:name, Status:status,
    PasswordSalt:salt, PasswordHash:password?hashPassword_(password,salt):oldHash,
    MustChangePassword:password?true:(row?sh.getRange(row,7).getValue():true),
    AssignmentLevel:level, District:district, Geography:geography, HUD:hud, Block:block, PHC:phc,
    HSC:level==='HSC'?hsc:'', Sector:level==='SECTOR'?sector:'', CreatedAt:row?sh.getRange(row,16).getValue():now_(), UpdatedAt:now_() };
  if (row) writeObjectToRow_(sh,row,obj); else appendObject_(CFG.SHEETS.INSTITUTION_USERS,obj);
  audit_({UserId:admin.userId,Email:admin.email,Action:row?'UPDATE_INSTITUTION_USER':'CREATE_INSTITUTION_USER',Details:email+' / '+level+' / '+district+' / '+phc});
  return {ok:true,message:'Institution user account saved successfully.'};
}

function institutionUserDeactivate(token, userId) {
  const admin = requireRole_(token, ['ADMIN']);
  const sh = getSheet_(CFG.SHEETS.INSTITUTION_USERS);
  const vals = sh.getDataRange().getValues();
  const idx = vals.findIndex((r,i)=>i>0 && String(r[0])===String(userId));
  if (idx < 1) throw new Error('Institution user not found.');
  sh.getRange(idx+1,4).setValue('INACTIVE');
  sh.getRange(idx+1,17).setValue(now_());
  audit_({UserId:admin.userId,Email:admin.email,Action:'DEACTIVATE_INSTITUTION_USER',Details:String(vals[idx][1])});
  return {ok:true,message:'Institution user deactivated. Existing beneficiary records were preserved.'};
}

function matchesInstitutionAssignment_(u, r) {
  if (!u || u.role !== 'INSTITUTION_USER') return true;
  const a = u.institution || {};
  const eq = (x,y) => clean_(x).toLowerCase() === clean_(y).toLowerCase();
  if (!eq(r.InstitutionDistrictName || r.DistrictName,a.district) || !eq(r.Geography,a.geography) || !eq(r.HUDName,a.hud) || !eq(r.BlockName,a.block) || !eq(r.PHCName,a.phc)) return false;
  if (a.assignmentLevel === 'HSC') return eq(r.HSCName,a.hsc);
  if (a.assignmentLevel === 'SECTOR') return eq(r.SectorName,a.sector);
  return true;
}

/*******************************************************
 DISTRICT ACCESS CONTROL
*******************************************************/

function getAllowedDistricts_(u) {
  if (u.role === 'ADMIN' || u.districts.includes('ALL')) {
    return CFG.DISTRICT_LIST;
  }

  const allowedKeys = u.districts.map(d => districtKey_(d));

  return CFG.DISTRICT_LIST.filter(
    d => allowedKeys.includes(districtKey_(d))
  );
}


function canAccessDistrict_(u, district) {
  if (u.role === 'ADMIN' || u.districts.includes('ALL')) {
    return true;
  }

  const key = districtKey_(district);

  return u.districts.some(
    d => districtKey_(d) === key
  );
}


function assertDistrictAccess_(u, district) {
  const officialName = canonicalDistrictName_(district);

  if (!canAccessDistrict_(u, officialName)) {
    throw new Error(
      'You are not assigned to this district.'
    );
  }

  return officialName;
}


/*******************************************************
 SESSION AND ROLE CONTROL
*******************************************************/

function requireSession_(token) {
  const u = getSession_(token);

  if (!u) {
    throw new Error('Session expired. Please log in again.');
  }

  // Extend both stores on every authenticated request. CacheService is only
  // an optimization: ScriptProperties is the persistent fallback because
  // Google may evict cache entries before their requested TTL.
  saveSession_(token, u);
  return u;
}

/**
 * Lightweight session heartbeat. Does not load dashboard data.
 * The browser calls this periodically while a staff member is signed in.
 */
function keepSessionAlive(token) {
  const u = requireSession_(token);
  return {
    ok: true,
    expiresInSeconds: CFG.SESSION_SECONDS,
    user: { email: u.email, role: u.role }
  };
}


function requireRole_(token, roles) {
  const u = requireSession_(token);
  if (roles.includes('ADMIN')) {
    if (u.role !== 'ADMIN') throw new Error('You do not have permission for this action.');
    return u;
  }
  if (roles.includes(u.role)) return u;
  const sh=ensureRoleMaster_();
  const vals=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,ROLE_HEADERS_.length).getValues():[];
  const role=vals.find(r=>String(r[1]).toUpperCase()===String(u.role).toUpperCase() && String(r[5]).toUpperCase()==='ACTIVE');
  if(role) {
    let perms={}; try{perms=JSON.parse(role[4]||'{}')}catch(e){}
    const permitted=roles.some(required=>required!=='ADMIN' && perms[required]===true);
    if(permitted) return u;
  }
  throw new Error('You do not have permission for this action.');
}


function sessionPropertyKey_(token) {
  return 'ASHA_SESSION_' + String(token || '');
}

function saveSession_(token, userData) {
  if (!token || !userData) throw new Error('Invalid session data.');

  const record = {
    user: userData,
    expiresAt: Date.now() + (CFG.SESSION_SECONDS * 1000)
  };
  const serialized = JSON.stringify(record);

  // Persistent fallback first, then fast cache.
  PropertiesService.getScriptProperties().setProperty(
    sessionPropertyKey_(token), serialized
  );
  CacheService.getScriptCache().put(
    sessionPropertyKey_(token), serialized, CFG.SESSION_SECONDS
  );
}

function removeSession_(token) {
  if (!token) return;
  const key = sessionPropertyKey_(token);
  CacheService.getScriptCache().remove(key);
  PropertiesService.getScriptProperties().deleteProperty(key);
}

function getSession_(token) {
  if (!token) return null;

  const key = sessionPropertyKey_(token);
  let raw = CacheService.getScriptCache().get(key);
  if (!raw) {
    raw = PropertiesService.getScriptProperties().getProperty(key);
  }
  if (!raw) return null;

  try {
    const parsed = JSON.parse(raw);

    // Backward compatibility for sessions created by the previous version,
    // which stored the user object directly in CacheService.
    if (parsed && parsed.user && parsed.expiresAt) {
      if (Number(parsed.expiresAt) < Date.now()) {
        removeSession_(token);
        return null;
      }
      return parsed.user;
    }

    if (parsed && parsed.userId && parsed.email && parsed.role) {
      return parsed;
    }
    return null;
  } catch (e) {
    return null;
  }
}




/*******************************************************
 PUBLIC APPLICATION TRACKING - VIEW ONLY
 Requires Application ID + registered mobile.
 Returns application details with Aadhaar masked. No public update.
*******************************************************/
function trackPublicApplication(recordId, mobileNumber) {
  const id = clean_(recordId).toUpperCase();
  const mobile = digits_(mobileNumber);

  if (!id || !/^[6-9]\d{9}$/.test(mobile)) {
    throw new Error('Enter a valid Application ID and registered 10-digit mobile number.');
  }

  const rec = getRecord_(id);
  if (!rec || digits_(rec.MobileNumber) !== mobile) {
    // Use the same response for unknown ID and mobile mismatch.
    throw new Error('Application not found. Check the Application ID and registered mobile number.');
  }

  const sh = getSheet_(CFG.SHEETS.VERIFY);
  const values = sh.getDataRange().getDisplayValues();
  const headers = values.length ? values[0].map(v => String(v || '').trim()) : [];
  const idCol = headers.indexOf('RecordId');
  const history = [];

  if (idCol >= 0) {
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][idCol] || '').trim().toUpperCase() !== id) continue;
      const row = objectFromArray_(headers, values[i]);
      history.push({
        action: clean_(row.Action),
        remarks: clean_(row.Remarks),
        actionAt: clean_(row.ActionAt)
      });
    }
  }
  history.sort((a, b) => String(a.actionAt).localeCompare(String(b.actionAt)));

  // Whitelist public display fields. Never return the full Aadhaar number,
  // internal user IDs, audit data, or correction-history field values.
  const record = {};
  [
    'RecordId','SchemeName','StateName','DistrictName','BirthDistrict',
    'InstitutionDistrictName','Geography','HUDName','BlockName','PHCName',
    'SectorName','HSCName','NINNumber','HMISCode','MemberName','DateOfBirth',
    'Gender','RationCardNumber','MobileNumber','MultipleWorkersInFamily',
    'AadhaarFrontUrl','AadhaarBackUrl','RationFrontUrl','RationBackUrl',
    'Status','CreatedAt','UpdatedAt','VerifierRemarks','CorrectionRemarks'
  ].forEach(k => record[k] = rec[k] == null ? '' : rec[k]);

  record.AadhaarMasked = maskAadhaar_(rec.AadhaarNumber);
  record.FamilyMembers = getFamilyMembers_(id);

  return {
    ok: true,
    application: {
      recordId: rec.RecordId,
      memberName: rec.MemberName,
      districtName: rec.InstitutionDistrictName || rec.DistrictName,
      submittedAt: rec.CreatedAt,
      updatedAt: rec.UpdatedAt,
      status: rec.Status,
      verifierRemarks: String(rec.Status || '').toUpperCase() === 'UPDATE_PENDING'
        ? clean_(rec.VerifierRemarks) : '',
      canModify: false,
      record: record
    },
    record: record,
    history: history
  };
}


/*******************************************************
 PUBLIC APPLICANT MODIFICATION - DISABLED
 Public applicant tracking is strictly view-only.
 Staff-side UPDATE_USER correction workflow remains enabled.
*******************************************************/
function verifyPublicApplicantForModification(recordId, mobileNumber) {
  throw new Error('Applicant modification is disabled. Track Your Application is view-only. Please contact the relevant office for corrections.');
}

function submitPublicApplicantModification(editToken, payload) {
  throw new Error('Applicant modification is disabled. Track Your Application is view-only. Please contact the relevant office for corrections.');
}


/*******************************************************
 RECORD LOOKUP
*******************************************************/

function getRecord_(id) {
  const sh = getSheet_(CFG.SHEETS.DATA);
  const row = findRowByValue_(sh, 1, id);

  return row ? rowToObject_(sh, row) : null;
}


function findDuplicate_(aadhaar, ration, excludeId, memberName, dateOfBirth) {
  const sh = getSheet_(CFG.SHEETS.DATA);
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return null;

  const headers = vals[0] || [];
  const normalizeName = value => clean_(value)
    .replace(/\s+/g, ' ')
    .toLowerCase();

  // Sheet date cells may be Date objects, ISO strings, or DD-MM-YYYY text.
  const normalizeDate = value => {
    if (value instanceof Date && !isNaN(value.getTime())) {
      return Utilities.formatDate(value, CFG.TIME_ZONE, 'dd-MM-yyyy');
    }

    const raw = clean_(value);
    if (!raw) return '';

    let m = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return m[3] + '-' + m[2] + '-' + m[1];

    m = raw.match(/^(\d{2})[-/](\d{2})[-/](\d{4})$/);
    if (m) return m[1] + '-' + m[2] + '-' + m[3];

    return raw;
  };

  const inputAadhaar = digits_(aadhaar);
  const inputRation = clean_(ration).toUpperCase();
  const inputName = normalizeName(memberName);
  const inputDOB = normalizeDate(dateOfBirth);
  const excludedId = clean_(excludeId);

  for (let i = 1; i < vals.length; i++) {
    const r = objectFromArray_(headers, vals[i]);
    const existingId = clean_(r.RecordId);

    if (excludedId && existingId === excludedId) continue;

    const existingAadhaar = digits_(r.AadhaarNumber);
    const existingRation = clean_(r.RationCardNumber).toUpperCase();

    // Aadhaar is the primary unique identity key.
    if (
      inputAadhaar && existingAadhaar &&
      inputAadhaar === existingAadhaar
    ) {
      r.DuplicateReason = 'AADHAAR';
      return r;
    }

    // A ration card is shared by family members. Do not block on ration-card
    // number alone; require beneficiary name and DOB to match as well.
    if (
      inputRation && existingRation && inputRation === existingRation &&
      inputName && normalizeName(r.MemberName) === inputName &&
      inputDOB && normalizeDate(r.DateOfBirth) === inputDOB
    ) {
      r.DuplicateReason = 'RATION_AND_BENEFICIARY';
      return r;
    }
  }

  return null;
}


/*******************************************************
 SHEET HELPERS
*******************************************************/

function ensureHeaders_(sh, requiredHeaders) {
  if (sh.getLastRow() === 0 || sh.getLastColumn() === 0) {
    sh.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    return;
  }
  const current = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]
    .map(v => String(v || '').trim());
  requiredHeaders.forEach(header => {
    if (!current.includes(header)) {
      const nextCol = sh.getLastColumn() + 1;
      sh.getRange(1, nextCol).setValue(header);
      current.push(header);
    }
  });
}


function getSheet_(name) {
  const sh = getSS_().getSheetByName(name);

  if (!sh) {
    throw new Error(
      'Sheet ' + name + ' not found. Run setupASHA() first.'
    );
  }

  return sh;
}


function findRowByValue_(sh, col, value) {
  if (sh.getLastRow() < 2) {
    return 0;
  }

  const vals = sh.getRange(
    2, col, sh.getLastRow() - 1, 1
  ).getDisplayValues();

  for (let i = 0; i < vals.length; i++) {
    if (
      String(vals[i][0]).trim().toLowerCase() ===
      String(value).trim().toLowerCase()
    ) {
      return i + 2;
    }
  }

  return 0;
}


function rowToObject_(sh, row) {
  const h = sh.getRange(
    1, 1, 1, sh.getLastColumn()
  ).getValues()[0];

  const v = sh.getRange(
    row, 1, 1, h.length
  ).getValues()[0];

  return objectFromArray_(h, v);
}


function objectFromArray_(headers, values) {
  const o = {};

  headers.forEach((h, i) => {
    if (h) {
      o[h] = values[i] instanceof Date
        ? Utilities.formatDate(
            values[i],
            CFG.TIME_ZONE,
            'yyyy-MM-dd HH:mm:ss'
          )
        : values[i];
    }
  });

  return o;
}


function appendObject_(sheetName, obj) {
  const sh = getSheet_(sheetName);

  const headers = sh.getRange(
    1, 1, 1, sh.getLastColumn()
  ).getValues()[0];

  sh.appendRow(
    headers.map(h => obj[h] === undefined ? '' : obj[h])
  );
}


function writeObjectToRow_(sh, row, obj) {
  const headers = sh.getRange(
    1, 1, 1, sh.getLastColumn()
  ).getValues()[0];

  sh.getRange(
    row, 1, 1, headers.length
  ).setValues([
    headers.map(h => obj[h] === undefined ? '' : obj[h])
  ]);
}


function updateObject_(sheetName, keyField, keyValue, updates) {
  const sh = getSheet_(sheetName);

  const headers = sh.getRange(
    1, 1, 1, sh.getLastColumn()
  ).getValues()[0];

  const keyCol = headers.indexOf(keyField) + 1;

  if (keyCol < 1) {
    throw new Error('Key field not found: ' + keyField);
  }

  const row = findRowByValue_(sh, keyCol, keyValue);

  if (!row) {
    throw new Error('Record not found.');
  }

  Object.keys(updates).forEach(k => {
    const c = headers.indexOf(k) + 1;

    if (c > 0) {
      sh.getRange(row, c).setValue(updates[k]);
    }
  });
}


/*******************************************************
 VERIFICATION AND AUDIT LOGS
*******************************************************/

function logVerification_(id, action, remarks, u) {
  appendObject_(
    CFG.SHEETS.VERIFY,
    {
      LogId: Utilities.getUuid(),
      RecordId: id,
      Action: action,
      Remarks: remarks || '',
      ActionBy: u.email,
      ActionAt: now_()
    }
  );
}


function audit_(o) {
  try {
    appendObject_(
      CFG.SHEETS.AUDIT,
      {
        AuditId: Utilities.getUuid(),
        UserId: o.UserId || '',
        Email: o.Email || '',
        Action: o.Action || '',
        RecordId: o.RecordId || '',
        Details: o.Details || '',
        CreatedAt: now_()
      }
    );
  } catch (e) {
    // Audit logging must not interrupt the main operation.
  }
}


/*******************************************************
 SECURITY AND FORMATTING HELPERS
*******************************************************/

function hashPassword_(password, salt) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(salt) + '|' + String(password),
    Utilities.Charset.UTF_8
  );

  return bytes.map(b =>
    ('0' + ((b + 256) % 256).toString(16)).slice(-2)
  ).join('');
}


function maskAadhaar_(v) {
  const s = digits_(v);

  return s.length === 12
    ? 'XXXX-XXXX-' + s.slice(-4)
    : 'Not available';
}


function parseDistricts_(v) {
  const entered = String(v || '')
    .split(',')
    .map(x => x.trim())
    .filter(Boolean);

  return entered.map(d => {
    if (districtKey_(d) === 'all') {
      return 'ALL';
    }

    // Convert recognized districts to official master-list names.
    try {
      return canonicalDistrictName_(d);
    } catch (e) {
      return d;
    }
  });
}


function clean_(v) {
  return String(
    v === undefined || v === null ? '' : v
  ).trim();
}


function digits_(v) {
  return String(v || '').replace(/\D/g, '');
}


function now_() {
  return Utilities.formatDate(
    new Date(),
    CFG.TIME_ZONE,
    'yyyy-MM-dd HH:mm:ss'
  );
}


/******************************************************
 ONE-TIME ADMIN PASSWORD RESET
 Run manually from Apps Script editor. Copy the returned password
 immediately, then sign in and change it in the portal.
*******************************************************/
function resetAdminPasswordOnce() {
  const email = CFG.ADMIN_EMAIL.toLowerCase();
  const sh = getSheet_(CFG.SHEETS.USERS);
  let row = findRowByValue_(sh, 2, email);
  const password = Utilities.getUuid().replace(/-/g, '') + 'Aa9!';
  const salt = Utilities.getUuid().replace(/-/g, '');
  if (!row) {
    sh.appendRow([Utilities.getUuid(), email, 'Portal Administrator', 'ADMIN', 'ALL', 'ACTIVE', salt, hashPassword_(password, salt), true, now_(), now_()]);
  } else {
    sh.getRange(row, 1, 1, 11).setValues([[
      sh.getRange(row, 1).getValue(), email, 'Portal Administrator', 'ADMIN', 'ALL', 'ACTIVE',
      salt, hashPassword_(password, salt), true, sh.getRange(row, 10).getValue() || now_(), now_()
    ]]);
  }
  return { ok: true, email: email, temporaryPassword: password, message: 'Password reset. Copy the temporary password now and change it after login.' };
}

function diagnoseAndResetAdminLogin() {
  const ss = SpreadsheetApp.openById(CFG.SPREADSHEET_ID);
  const sh = ss.getSheetByName('Users');

  if (!sh) throw new Error('Users sheet not found.');

  const headers = sh.getRange(1, 1, 1, 11).getDisplayValues()[0];
  const expected = [
    'UserId', 'Email', 'DisplayName', 'Role', 'Districts',
    'Status', 'PasswordSalt', 'PasswordHash',
    'MustChangePassword', 'CreatedAt', 'UpdatedAt'
  ];

  if (headers.join('|') !== expected.join('|')) {
    throw new Error('Users headers/order incorrect. No password changed.');
  }

  const lastRow = sh.getLastRow();
  if (lastRow < 2) throw new Error('No admin account found.');

  const emails = sh.getRange(2, 2, lastRow - 1, 1)
    .getDisplayValues();

  let row = 0;
  for (let i = 0; i < emails.length; i++) {
    if (emails[i][0].trim().toLowerCase() ===
        CFG.ADMIN_EMAIL.toLowerCase()) {
      row = i + 2;
      break;
    }
  }

  if (!row) throw new Error('Admin email not found in column B.');

  const salt = Utilities.getUuid().replace(/-/g, '');
  const hash = hashPassword_('12345678', salt);

  sh.getRange(row, 7, 1, 5).setValues([[
    salt, hash, true,
    sh.getRange(row, 10).getValue() || now_(),
    now_()
  ]]);

  SpreadsheetApp.flush();

  const saved = sh.getRange(row, 7, 1, 3).getValues()[0];
  const verified = hashPassword_('12345678', saved[0]) === saved[1];

  return {
    success: verified,
    spreadsheetId: ss.getId(),
    sheetName: sh.getName(),
    adminRow: row,
    accountStatus: sh.getRange(row, 6).getDisplayValue(),
    passwordVerification: verified ? 'PASSED' : 'FAILED',
    temporaryPassword: verified ? '12345678' : 'Not verified'
  };
}
function diagnoseStaffLoginEmail() {

  // Change this to the email you enter on the login page
  const email = 'your-email@gmail.com'.trim().toLowerCase();

  const ss = getSS_();
  const sheets = ['Users', 'Institution_Users'];

  sheets.forEach(name => {

    const sh = ss.getSheetByName(name);

    if (!sh) {
      Logger.log(name + ': SHEET NOT FOUND');
      return;
    }

    const data = sh.getDataRange().getDisplayValues();

    let found = false;

    for (let i = 1; i < data.length; i++) {

      const sheetEmail =
        String(data[i][1]).trim().toLowerCase();

      if (sheetEmail === email) {

        found = true;

        const status = name === 'Users'
          ? data[i][5]
          : data[i][3];

        Logger.log(
          name +
          ' | Row: ' + (i + 1) +
          ' | Email: ' + sheetEmail +
          ' | Status: ' + status
        );
      }
    }

    if (!found) {
      Logger.log(name + ': EMAIL NOT FOUND');
    }

  });
}

/** Add-on: edit details with compulsory remarks (staff and applicant). */

const APPLICANT_EDITABLE_ = ['VERIFICATION_PENDING', 'UPDATE_PENDING'];

/** Applicant proves identity: Record ID + mobile + full Aadhaar. */
function startApplicantEdit(recordId, mobile, aadhaar) {
  const id = clean_(recordId).toUpperCase();
  const cache = CacheService.getScriptCache();
  const tryKey = 'EDIT_TRY_' + id;
  const tries = Number(cache.get(tryKey) || 0);
  if (tries >= 5) throw new Error('Too many attempts. Try again after 15 minutes.');

  const rec = getRecord_(id);
  if (!rec || digits_(rec.MobileNumber) !== digits_(mobile) ||
      digits_(rec.AadhaarNumber) !== digits_(aadhaar)) {
    cache.put(tryKey, String(tries + 1), 900);
    throw new Error('Details do not match our records.');
  }
  if (APPLICANT_EDITABLE_.indexOf(rec.Status) < 0) {
    throw new Error('This application can no longer be edited online. Contact the office.');
  }

  const editToken = Utilities.getUuid() + Utilities.getUuid();
  cache.put('EDIT_' + editToken, id, 1800);
  const view = { AadhaarMasked: maskAadhaar_(rec.AadhaarNumber) };
  ['RecordId','MemberName','DateOfBirth','Gender','MobileNumber','RationCardNumber',
   'MultipleWorkersInFamily','BirthDistrict'].forEach(k => view[k] = rec[k]);
  return { ok: true, editToken: editToken, record: view };
}

function saveApplicantEdit(editToken, payload) {
  const cache = CacheService.getScriptCache();
  const id = cache.get('EDIT_' + editToken);
  if (!id) throw new Error('Edit session expired. Please start again.');
  const result = applyEdit_(id, payload, { userId: '', email: 'APPLICANT' }, false);
  cache.remove('EDIT_' + editToken);
  return result;
}

function saveStaffEdit(token, payload) {
  let u = requireSession_(token);
  if (u.role !== 'ADMIN') u = requireRole_(token, ['UPDATE_USER']);
  return applyEdit_(clean_(payload.RecordId), payload, u, true);
}

function applyEdit_(id, p, actor, isStaff) {
  p = p || {};
  const remarks = clean_(p.EditRemarks);
  if (remarks.length < 5) throw new Error('Enter edit remarks (at least 5 characters).');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('The portal is busy. Please try again.');
  try {
    const old = getRecord_(id);
    if (!old) throw new Error('Record not found.');
    const oldDistrict = old.InstitutionDistrictName || old.DistrictName;
    if (isStaff && !canAccessDistrict_(actor, oldDistrict)) throw new Error('Access denied.');
    if (!isStaff && APPLICANT_EDITABLE_.indexOf(old.Status) < 0) {
      throw new Error('This application can no longer be edited online.');
    }

    // Only the fields ticked in "What do you want to correct?" can change.
    const chosen = Array.isArray(p.Fields) ? p.Fields : [];
    const has = k => chosen.indexOf(k) >= 0;
    const updates = {};

    if (has('MemberName')) {
      const name = clean_(p.MemberName).toUpperCase();
      if (!name || /\d/.test(name)) throw new Error('Enter a valid name without numbers.');
      updates.MemberName = name;
    }
    if (has('DateOfBirth')) updates.DateOfBirth = normalizeDOB_(p.DateOfBirth, 'Date of Birth');
    if (has('Gender')) {
      updates.Gender = clean_(p.Gender).toUpperCase();
      if (['MALE', 'FEMALE', 'OTHER'].indexOf(updates.Gender) < 0) throw new Error('Select a valid gender.');
    }
    if (has('BirthDistrict')) updates.BirthDistrict = canonicalDistrictName_(p.BirthDistrict);
    if (has('MobileNumber')) {
      updates.MobileNumber = digits_(p.MobileNumber);
      if (!/^[6-9]\d{9}$/.test(updates.MobileNumber)) throw new Error('Enter a valid mobile number.');
    }
    if (has('RationCardNumber')) {
      updates.RationCardNumber = clean_(p.RationCardNumber).toUpperCase();
      if (!updates.RationCardNumber) throw new Error('Enter the ration card number.');
    }
    if (has('MultipleWorkersInFamily')) {
      updates.MultipleWorkersInFamily = clean_(p.MultipleWorkersInFamily).toUpperCase();
      if (['YES', 'NO'].indexOf(updates.MultipleWorkersInFamily) < 0) throw new Error('Select Yes or No.');
    }
    if (has('AadhaarNumber')) {
      updates.AadhaarNumber = digits_(p.AadhaarNumber);
      if (updates.AadhaarNumber.length !== 12 ||
          updates.AadhaarNumber !== digits_(p.ConfirmAadhaarNumber)) {
        throw new Error('Aadhaar must be 12 digits and match the confirmation.');
      }
    }

    const docTypes = ['AadhaarFront', 'AadhaarBack', 'RationFront', 'RationBack'].filter(has);
    docTypes.forEach(type => {
      if (!(p.documents && p.documents[type])) throw new Error('Choose a file for ' + type + '.');
    });
    if (!Object.keys(updates).length && !docTypes.length) {
      throw new Error('Tick at least one item to correct.');
    }

    if (['MemberName', 'DateOfBirth', 'RationCardNumber', 'AadhaarNumber'].some(has)) {
      const next = Object.assign({}, old, updates);
      const dup = findDuplicate_(next.AadhaarNumber, next.RationCardNumber, id,
                                 next.MemberName, next.DateOfBirth);
      if (dup) throw new Error('Possible duplicate record: ' + dup.RecordId);
    }

    const district = oldDistrict;
    docTypes.forEach(type => {
      updates[type + 'Url'] = uploadOne_(p.documents[type], type, id, actor, district).url;
    });

    // Field-level history, with Aadhaar masked.
    ensureHeaders_(getSheet_(CFG.SHEETS.HISTORY), HEADERS.Correction_History.concat(['Remarks']));
    const show = (k, v) => k === 'AadhaarNumber' ? maskAadhaar_(v)
      : k === 'DateOfBirth' ? dobText_(v) : clean_(v);
    Object.keys(updates).forEach(k => {
      const same = k === 'DateOfBirth'
        ? dobText_(old[k]) === dobText_(updates[k])
        : clean_(old[k]) === clean_(updates[k]);
      if (same) return;
      appendObject_(CFG.SHEETS.HISTORY, {
        HistoryId: Utilities.getUuid(), RecordId: id, FieldName: k,
        OldValue: show(k, old[k]), NewValue: show(k, updates[k]),
        UpdatedBy: actor.email, UpdatedAt: now_(), Remarks: remarks
      });
    });

    // Keep these as text so Sheets does not reinterpret them.
    ['DateOfBirth', 'AadhaarNumber', 'RationCardNumber', 'MobileNumber']
      .forEach(k => { if (k in updates) updates[k] = "'" + updates[k]; });

    Object.assign(updates, {
      Status: 'VERIFICATION_PENDING',
      CorrectionRemarks: (isStaff ? '[Staff] ' : '[Applicant] ') + remarks,
      VerifiedBy: '', VerifiedAt: '', ApprovedBy: '', ApprovedAt: '',
      UpdatedBy: actor.email, UpdatedAt: now_(),
      Version: Number(old.Version || 1) + 1
    });
    updateObject_(CFG.SHEETS.DATA, 'RecordId', id, updates);

    logVerification_(id, isStaff ? 'STAFF_EDITED' : 'APPLICANT_EDITED', remarks, actor);
    audit_({ UserId: actor.userId, Email: actor.email, Action: 'EDIT_BENEFICIARY',
             RecordId: id, Details: remarks });
    return { ok: true, message: 'Changes saved and sent for verification.' };
  } finally {
    lock.releaseLock();
  }
}

/** Any stored date form to DD-MM-YYYY. */
function dobText_(v) {
  const s = clean_(v).replace(/^'/, '');
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[3] + '-' + m[2] + '-' + m[1] : s;
}
