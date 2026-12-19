/*******************************************************
 DATA TRANSFER (ADMIN ONLY) - CSV EXPORT / IMPORT
 Add this as a NEW file (DataTransfer.gs) in the same
 Apps Script project as Code.gs. Nothing in Code.gs changes.

 Datasets:
   Role_Master, Users, Institution_Users, Districts,
   Location_Master, Beneficiary_Data, Document_Uploads,
   Verification_Log, Correction_History, Audit_Log,
   Family_Members

 Public functions (called from the browser):
   adminTransferInfo(token)
   adminExportChunk(token, sheetName, offset, limit)
   adminImportChunk(token, sheetName, headers, rows, opts)
   adminBackupSpreadsheet(token)
*******************************************************/

const DT_EXPORT_CHUNK_ = 1000;   // rows per export request
const DT_IMPORT_MAX_   = 500;    // hard server cap per import request

/** Dataset definitions. Built lazily so file load order never matters. */
function dtConfig_() {
  return {
    Role_Master: {
      label: 'Role Master', headers: ROLE_HEADERS_,
      key: ['RoleName'], bools: ['IsSystem']
    },
    Users: {
      label: 'Staff Users', headers: HEADERS.Users,
      key: ['Email'], bools: ['MustChangePassword'],
      secrets: ['PasswordSalt', 'PasswordHash']
    },
    Institution_Users: {
      label: 'Institution Users', headers: HEADERS.Institution_Users,
      key: ['Email'], bools: ['MustChangePassword'],
      secrets: ['PasswordSalt', 'PasswordHash']
    },
    Districts: {
      label: 'Districts', headers: HEADERS.Districts,
      key: ['DistrictName'], bools: ['Active']
    },
    Location_Master: {
      label: 'Location Master', headers: HEADERS.Location_Master,
      key: ['District Name', 'geography', 'HUD Name', 'Block Name', 'PHC Name', 'HSC Name'],
      nums: ['S.No']
    },
    Beneficiary_Data: {
      label: 'Beneficiary Data', headers: HEADERS.Beneficiary_Data,
      key: ['RecordId'], nums: ['Version'], sensitive: true
    },
    Document_Uploads: {
      label: 'Document Uploads', headers: HEADERS.Document_Uploads, key: ['DocumentId']
    },
    Verification_Log: {
      label: 'Verification Log', headers: HEADERS.Verification_Log, key: ['LogId']
    },
    Correction_History: {
      label: 'Correction History', headers: HEADERS.Correction_History, key: ['HistoryId']
    },
    Audit_Log: {
      label: 'Audit Log', headers: HEADERS.Audit_Log, key: ['AuditId']
    },
    Family_Members: {
      label: 'Family Members', headers: HEADERS.Family_Members, key: ['FamilyMemberId']
    }
  };
}

function dtCfg_(name) {
  const c = dtConfig_()[String(name || '')];
  if (!c) throw new Error('Unknown dataset: ' + name);
  return c;
}

function dtSheet_(name) {
  const cfg = dtCfg_(name);
  if (name === 'Role_Master') return ensureRoleMaster_();
  const ss = getSS_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  ensureHeaders_(sh, cfg.headers);
  sh.setFrozenRows(1);
  return sh;
}

function dtHeaders_(sh) {
  if (sh.getLastColumn() < 1) return [];
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]
    .map(v => String(v || '').trim());
}

/** Key text used to match file rows with existing rows (case-insensitive). */
function dtKey_(parts) {
  if (!clean_(parts[0])) return '';
  return parts.map(p => clean_(p).toLowerCase()).join('|');
}

/*******************************************************
 INFO
*******************************************************/
function adminTransferInfo(token) {
  requireRole_(token, ['ADMIN']);
  const cfgAll = dtConfig_();
  const datasets = Object.keys(cfgAll).map(name => {
    const cfg = cfgAll[name];
    const sh = dtSheet_(name);
    return {
      name: name,
      label: cfg.label,
      rows: Math.max(0, sh.getLastRow() - 1),
      headers: dtHeaders_(sh),
      key: cfg.key,
      sensitive: !!cfg.sensitive,
      secrets: cfg.secrets || []
    };
  });
  return {
    ok: true,
    datasets: datasets,
    exportChunk: DT_EXPORT_CHUNK_,
    importChunkAppend: 400,
    importChunkUpsert: 100
  };
}

/*******************************************************
 EXPORT (chunked; browser assembles the CSV)
 Password salt/hash columns are always blanked.
*******************************************************/
function adminExportChunk(token, sheetName, offset, limit) {
  const u = requireRole_(token, ['ADMIN']);
  const cfg = dtCfg_(sheetName);
  const sh = dtSheet_(sheetName);
  const headers = dtHeaders_(sh);
  const total = Math.max(0, sh.getLastRow() - 1);

  offset = Math.max(0, Number(offset) || 0);
  limit = Math.min(DT_EXPORT_CHUNK_, Math.max(1, Number(limit) || DT_EXPORT_CHUNK_));
  const n = Math.max(0, Math.min(limit, total - offset));

  let rows = n ? sh.getRange(2 + offset, 1, n, headers.length).getDisplayValues() : [];
  const secretIdx = (cfg.secrets || []).map(s => headers.indexOf(s)).filter(i => i >= 0);
  if (secretIdx.length) {
    rows = rows.map(r => { secretIdx.forEach(i => { r[i] = ''; }); return r; });
  }

  if (offset === 0) {
    audit_({
      UserId: u.userId, Email: u.email, Action: 'EXPORT_SHEET',
      Details: sheetName + ' (' + total + ' rows)'
    });
  }

  return { ok: true, headers: headers, rows: rows, total: total, next: offset + n, done: offset + n >= total };
}

/*******************************************************
 BACKUP: full copy of the spreadsheet in the owner's My Drive
 (kept outside the shared documents folder on purpose).
*******************************************************/
function adminBackupSpreadsheet(token) {
  const u = requireRole_(token, ['ADMIN']);
  const name = 'WHV Portal Backup ' + now_().replace(/[: ]/g, '-');
  const copy = DriveApp.getFileById(getSS_().getId()).makeCopy(name);
  audit_({ UserId: u.userId, Email: u.email, Action: 'BACKUP_SPREADSHEET', Details: name });
  return { ok: true, name: name, url: copy.getUrl() };
}

/*******************************************************
 IMPORT (chunked)
   opts.mode    : 'APPEND' (add new, skip existing)
                  'UPSERT' (add new + update existing by key)
   opts.dryRun  : true  -> validate only, nothing is written
                  (anything other than false is treated as true)
   opts.startRow: file row number of the first row in this chunk
*******************************************************/
function adminImportChunk(token, sheetName, headers, rows, opts) {
  const actor = requireRole_(token, ['ADMIN']);
  opts = opts || {};
  const mode = String(opts.mode || '').toUpperCase() === 'UPSERT' ? 'UPSERT' : 'APPEND';
  const dryRun = opts.dryRun !== false;
  const firstFileRow = Math.max(2, Number(opts.startRow) || 2);
  const cfg = dtCfg_(sheetName);

  if (!Array.isArray(headers) || !Array.isArray(rows)) throw new Error('Invalid import data.');
  if (rows.length > DT_IMPORT_MAX_) throw new Error('Too many rows in one request.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('The portal is busy. Please try again.');

  try {
    const sh = dtSheet_(sheetName);
    const sheetHeaders = dtHeaders_(sh);
    const nCols = sheetHeaders.length;

    // ---- header checks
    const fileHeaders = headers.map(h => String(h == null ? '' : h).replace(/^\uFEFF/, '').trim());
    const seen = {};
    fileHeaders.forEach(h => {
      if (!h) throw new Error('The file has an empty column heading.');
      if (seen[h]) throw new Error('Duplicate column in file: ' + h);
      seen[h] = true;
      if (sheetHeaders.indexOf(h) < 0) {
        throw new Error('Unknown column "' + h + '" for ' + sheetName + '. Use the exported file or the template.');
      }
    });
    const keyRequired = sheetName === 'Location_Master' ? cfg.key.slice(0, 5) : cfg.key;
    keyRequired.forEach(k => {
      if (!seen[k]) throw new Error('Required key column missing: ' + k);
    });

    // ---- existing keys (reads key columns only)
    const nData = Math.max(0, sh.getLastRow() - 1);
    const readCol = idx => nData
      ? sh.getRange(2, idx + 1, nData, 1).getDisplayValues().map(r => String(r[0]).trim())
      : [];
    const keyCols = cfg.key.map(k => readCol(sheetHeaders.indexOf(k)));
    const keyMap = {};
    for (let i = 0; i < nData; i++) {
      const k = dtKey_(cfg.key.map((_, j) => keyCols[j][i]));
      if (k && keyMap[k] === undefined) keyMap[k] = i + 2;
    }

    // ---- Aadhaar uniqueness for Beneficiary_Data
    let aadhaarOwner = null;
    if (sheetName === 'Beneficiary_Data' && seen['AadhaarNumber']) {
      const A = readCol(sheetHeaders.indexOf('AadhaarNumber'));
      const R = readCol(sheetHeaders.indexOf('RecordId'));
      aadhaarOwner = {};
      for (let i = 0; i < nData; i++) {
        const d = digits_(A[i]);
        if (d && !aadhaarOwner[d]) aadhaarOwner[d] = R[i];
      }
    }

    // ---- roles allowed for Users
    const ctx = { roles: null };
    if (sheetName === 'Users') {
      ctx.roles = SYSTEM_ROLES_.slice();
      const rs = ensureRoleMaster_();
      if (rs.getLastRow() > 1) {
        rs.getRange(2, 1, rs.getLastRow() - 1, 6).getDisplayValues().forEach(r => {
          if (String(r[5]).toUpperCase() === 'ACTIVE') ctx.roles.push(String(r[1]).toUpperCase());
        });
      }
    }

    const res = {
      ok: true, dryRun: dryRun, mode: mode, total: rows.length,
      inserted: 0, updated: 0, unchanged: 0, skipped: 0, errorCount: 0, errors: []
    };
    const addErr = (i, msg) => {
      res.errorCount++;
      if (res.errors.length < 100) res.errors.push({ row: firstFileRow + i, message: msg });
    };

    const pendingKeys = {};
    const toAppend = [];
    const toUpdate = [];

    rows.forEach((raw, i) => {
      if (!Array.isArray(raw) || raw.every(c => clean_(c) === '')) return;   // blank line
      if (raw.length > fileHeaders.length) { addErr(i, 'More cells than column headings.'); return; }

      const o = {};
      fileHeaders.forEach((h, j) => { o[h] = clean_(raw[j]); });

      const key = dtKey_(cfg.key.map(k => o[k] || ''));
      if (!key) { addErr(i, 'Missing ' + cfg.key[0] + '.'); return; }
      if (pendingKeys[key]) { addErr(i, 'Duplicate key inside the file: ' + key); return; }

      const existingRow = keyMap[key];
      if (existingRow && mode === 'APPEND') { res.skipped++; return; }
      const isNew = !existingRow;

      let err = dtPrepare_(sheetName, o, isNew, actor, ctx);
      if (!err && !isNew) {
        (cfg.secrets || []).forEach(s => { if (o[s] === '') delete o[s]; });   // blank never wipes a secret
      }
      if (!err) err = dtConvert_(cfg, o);
      if (!err && aadhaarOwner && o.AadhaarNumber !== undefined) {
        const d = digits_(o.AadhaarNumber);
        const owner = aadhaarOwner[d];
        if (d && owner && owner.toLowerCase() !== clean_(o.RecordId).toLowerCase()) {
          err = 'Aadhaar number already belongs to record ' + owner + '.';
        }
      }
      if (err) { addErr(i, err); return; }

      pendingKeys[key] = true;
      if (aadhaarOwner && o.AadhaarNumber) aadhaarOwner[digits_(o.AadhaarNumber)] = o.RecordId;
      if (isNew) toAppend.push(o); else toUpdate.push({ row: existingRow, o: o });
    });

    const isTextCol = h => !(cfg.bools || []).includes(h) && !(cfg.nums || []).includes(h);

    // ---- updates (only the columns present in the file are touched)
    toUpdate.forEach(u => {
      const cols = Object.keys(u.o).map(k => sheetHeaders.indexOf(k)).filter(c => c >= 0);
      const rng = sh.getRange(u.row, 1, 1, nCols);
      const shown = rng.getDisplayValues()[0];
      const differing = cols.filter(c => !dtSame_(cfg, sheetHeaders[c], shown[c], u.o[sheetHeaders[c]]));
      // Auto-stamped UpdatedAt/UpdatedBy alone do not make a row "changed".
      const real = differing.filter(c => {
        const h = sheetHeaders[c];
        return !((h === 'UpdatedAt' || h === 'UpdatedBy') && !seen[h]);
      });
      if (!real.length) { res.unchanged++; return; }
      if (!dryRun) {
        const vals = rng.getValues();
        const fm = rng.getNumberFormats();
        differing.forEach(c => {
          const h = sheetHeaders[c];
          vals[0][c] = u.o[h];
          if (isTextCol(h)) fm[0][c] = '@';
        });
        rng.setNumberFormats(fm);
        rng.setValues(vals);
      }
      res.updated++;
    });

    // ---- appends (one block write)
    res.inserted = toAppend.length;
    if (!dryRun && toAppend.length) {
      const n = toAppend.length;
      const startRow = sh.getLastRow() + 1;
      const need = startRow + n - 1;
      if (need > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
      sheetHeaders.forEach((h, c) => {
        if (isTextCol(h)) sh.getRange(startRow, c + 1, n, 1).setNumberFormat('@');
      });
      const vals = toAppend.map(o => sheetHeaders.map(h => (o[h] === undefined ? '' : o[h])));
      sh.getRange(startRow, 1, n, nCols).setValues(vals);
    }

    if (!dryRun && (res.inserted || res.updated)) {
      audit_({
        UserId: actor.userId, Email: actor.email, Action: 'IMPORT_SHEET',
        Details: sheetName + ' [' + mode + '] inserted=' + res.inserted + ', updated=' + res.updated +
                 ', skipped=' + res.skipped + ', errors=' + res.errorCount
      });
    }
    return res;
  } finally {
    lock.releaseLock();
  }
}

/** True when the sheet value and file value are the same. */
function dtSame_(cfg, header, shown, incoming) {
  const a = String(shown == null ? '' : shown).trim();
  const b = String(incoming == null ? '' : incoming).trim();
  if ((cfg.bools || []).includes(header)) return a.toUpperCase() === b.toUpperCase();
  return a === b;
}

/** Booleans and numbers. Returns an error string or ''. */
function dtConvert_(cfg, o) {
  const keys = Object.keys(o);
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i], v = o[k];
    if ((cfg.bools || []).includes(k)) {
      if (v === '' || v === true || v === false) continue;
      const t = String(v).toUpperCase();
      if (t === 'TRUE') o[k] = true;
      else if (t === 'FALSE') o[k] = false;
      else return k + ' must be TRUE or FALSE.';
    } else if ((cfg.nums || []).includes(k)) {
      if (v === '') continue;
      const n = Number(v);
      if (!isFinite(n)) return k + ' must be a number.';
      o[k] = n;
    }
  }
  return '';
}

/** Per-dataset validation and defaults. Returns an error string or ''. */
function dtPrepare_(sheet, o, isNew, actor, ctx) {
  const up = v => clean_(v).toUpperCase();
  const has = k => Object.prototype.hasOwnProperty.call(o, k);
  const need = k => (isNew || has(k)) && !clean_(o[k]);
  const stamp = now_();
  const validEmail = e => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e);
  const validDistrict = d => { try { canonicalDistrictName_(d); return true; } catch (e) { return false; } };
  const me = String(actor.email || '').toLowerCase();

  switch (sheet) {

    case 'Role_Master': {
      if (need('RoleName')) return 'RoleName is required.';
      if (has('RoleName')) {
        o.RoleName = up(o.RoleName);
        if (!/^[A-Z][A-Z0-9_]{2,39}$/.test(o.RoleName)) return 'RoleName must be 3-40 characters: letters, numbers, underscore.';
        if (!isNew && SYSTEM_ROLES_.includes(o.RoleName)) return 'System roles are protected and cannot be changed by import.';
      }
      if (need('BaseRole')) return 'BaseRole is required.';
      if (has('BaseRole')) {
        o.BaseRole = up(o.BaseRole);
        if (!SYSTEM_ROLES_.includes(o.BaseRole)) return 'BaseRole must be ADMIN, DATA_ENTRY, VERIFICATION or UPDATE_USER.';
      }
      if (isNew || has('Status')) {
        o.Status = up(o.Status) || 'ACTIVE';
        if (!['ACTIVE', 'INACTIVE'].includes(o.Status)) return 'Status must be ACTIVE or INACTIVE.';
      }
      if (isNew && !clean_(o.PermissionsJson)) {
        const p = {}; p[o.BaseRole] = true; o.PermissionsJson = JSON.stringify(p);
      }
      if (has('PermissionsJson')) {
        try {
          const p = JSON.parse(o.PermissionsJson);
          if (!p || typeof p !== 'object' || Array.isArray(p)) throw new Error('x');
        } catch (e) { return 'PermissionsJson is not a valid JSON object.'; }
      }
      if (isNew) {
        o.RoleId = o.RoleId || Utilities.getUuid();
        o.IsSystem = SYSTEM_ROLES_.includes(o.RoleName);
        o.CreatedAt = o.CreatedAt || stamp;
      }
      o.UpdatedAt = o.UpdatedAt || stamp;
      return '';
    }

    case 'Users':
    case 'Institution_Users': {
      const inst = sheet === 'Institution_Users';
      if (need('Email')) return 'Email is required.';
      if (has('Email')) {
        o.Email = clean_(o.Email).toLowerCase();
        if (!validEmail(o.Email)) return 'Invalid email address.';
        if (o.Email === String(CFG.ADMIN_EMAIL).toLowerCase()) return 'The primary administrator account is protected.';
      }
      if (need('DisplayName')) return 'DisplayName is required.';
      if (isNew || has('Status')) {
        o.Status = up(o.Status) || 'ACTIVE';
        if (!['ACTIVE', 'INACTIVE'].includes(o.Status)) return 'Status must be ACTIVE or INACTIVE.';
        if (o.Email === me && o.Status !== 'ACTIVE') return 'You cannot deactivate your own account.';
      }
      if (!inst) {
        if (need('Role')) return 'Role is required.';
        if (has('Role')) {
          o.Role = up(o.Role);
          if (!ctx.roles.includes(o.Role)) return 'Role "' + o.Role + '" is not an active role. Import Role_Master first.';
          if (o.Email === me && o.Role !== 'ADMIN') return 'You cannot change your own role.';
        }
        if (isNew || has('Districts')) {
          const list = parseDistricts_(o.Districts);
          if (!list.length) return 'Districts is required (ALL or a comma-separated list).';
          const bad = list.find(d => d !== 'ALL' && !validDistrict(d));
          if (bad) return 'Unknown district: ' + bad;
          o.Districts = list.includes('ALL') ? 'ALL' : list.join(',');
        }
      } else {
        if (isNew || has('District')) {
          if (!validDistrict(o.District)) return 'Unknown district: ' + o.District;
          o.District = canonicalDistrictName_(o.District);
        }
        if (isNew || has('AssignmentLevel')) {
          o.AssignmentLevel = up(o.AssignmentLevel);
          if (!['PHC', 'HSC', 'SECTOR'].includes(o.AssignmentLevel)) return 'AssignmentLevel must be PHC, HSC or SECTOR.';
        }
        if (isNew || has('Geography')) {
          o.Geography = up(o.Geography);
          if (!['RURAL', 'URBAN'].includes(o.Geography)) return 'Geography must be RURAL or URBAN.';
        }
      }
      if (isNew) {
        o.UserId = o.UserId || Utilities.getUuid();
        o.CreatedAt = o.CreatedAt || stamp;
        if (!o.PasswordSalt || !o.PasswordHash) {
          // Staff sign in with email OTP, so this random password is never used.
          const salt = Utilities.getUuid().replace(/-/g, '');
          o.PasswordSalt = salt;
          o.PasswordHash = hashPassword_(Utilities.getUuid() + 'aA9!', salt);
        }
        if (o.MustChangePassword === undefined || o.MustChangePassword === '') o.MustChangePassword = true;
      }
      o.UpdatedAt = o.UpdatedAt || stamp;
      return '';
    }

    case 'Districts': {
      if (need('DistrictName')) return 'DistrictName is required.';
      if (has('DistrictName')) {
        if (!validDistrict(o.DistrictName)) return 'Unknown district: ' + o.DistrictName;
        o.DistrictName = canonicalDistrictName_(o.DistrictName);
      }
      if (isNew) {
        o.StateName = o.StateName || 'TAMIL NADU';
        if (o.Active === undefined || o.Active === '') o.Active = true;
      }
      return '';
    }

    case 'Location_Master': {
      const must = ['District Name', 'geography', 'HUD Name', 'Block Name', 'PHC Name'];
      for (let i = 0; i < must.length; i++) if (need(must[i])) return must[i] + ' is required.';
      if (isNew || has('District Name')) {
        if (!validDistrict(o['District Name'])) return 'Unknown district: ' + o['District Name'];
        o['District Name'] = canonicalDistrictName_(o['District Name']);
      }
      if (isNew || has('geography')) {
        o.geography = up(o.geography);
        if (!['RURAL', 'URBAN'].includes(o.geography)) return 'geography must be RURAL or URBAN.';
      }
      if (o.geography === 'RURAL') {
        if ((isNew || has('HSC Name')) && !clean_(o['HSC Name'])) return 'HSC Name is required for RURAL rows.';
        if ((isNew || has('NIN No')) && !clean_(o['NIN No'])) return 'NIN No is required for RURAL rows.';
      }
      return '';
    }

    case 'Beneficiary_Data': {
      if (need('RecordId')) return 'RecordId is required.';
      if (has('RecordId')) o.RecordId = up(o.RecordId);
      if (isNew && need('MemberName')) return 'MemberName is required.';
      ['DistrictName', 'InstitutionDistrictName', 'BirthDistrict'].forEach(k => {
        if (has(k) && clean_(o[k]) && validDistrict(o[k])) o[k] = canonicalDistrictName_(o[k]);
      });
      const dn = ['DistrictName', 'InstitutionDistrictName', 'BirthDistrict'];
      for (let i = 0; i < dn.length; i++) {
        if (has(dn[i]) && clean_(o[dn[i]]) && !validDistrict(o[dn[i]])) return 'Unknown district in ' + dn[i] + ': ' + o[dn[i]];
      }
      if (isNew && !clean_(o.DistrictName) && !clean_(o.InstitutionDistrictName)) return 'DistrictName is required.';
      if (isNew || has('AadhaarNumber')) {
        o.AadhaarNumber = digits_(o.AadhaarNumber);
        if (o.AadhaarNumber.length !== 12) return 'AadhaarNumber must be 12 digits.';
      }
      if (isNew || has('MobileNumber')) {
        o.MobileNumber = digits_(o.MobileNumber);
        if (!/^[6-9]\d{9}$/.test(o.MobileNumber)) return 'MobileNumber must be a valid 10-digit number.';
      }
      if (has('DateOfBirth') && clean_(o.DateOfBirth) &&
          !/^(\d{2}[-\/]\d{2}[-\/]\d{4}|\d{4}-\d{2}-\d{2})/.test(o.DateOfBirth)) {
        return 'DateOfBirth must look like DD-MM-YYYY.';
      }
      if (has('Gender')) o.Gender = up(o.Gender);
      if (has('RationCardNumber')) o.RationCardNumber = up(o.RationCardNumber);
      if (isNew || has('Status')) {
        o.Status = up(o.Status) || 'VERIFICATION_PENDING';
        if (!['VERIFICATION_PENDING', 'UPDATE_PENDING', 'VERIFIED', 'APPROVED'].includes(o.Status)) {
          return 'Status must be VERIFICATION_PENDING, UPDATE_PENDING, VERIFIED or APPROVED.';
        }
      }
      if (isNew) {
        o.SchemeName = o.SchemeName || 'MTM';
        o.StateName = o.StateName || 'TAMIL NADU';
        if (o.Version === undefined || o.Version === '') o.Version = 1;
        o.CreatedAt = o.CreatedAt || stamp;
        o.CreatedBy = o.CreatedBy || actor.email;
      }
      o.UpdatedAt = o.UpdatedAt || stamp;
      o.UpdatedBy = o.UpdatedBy || actor.email;
      return '';
    }

    default:
      return '';   // log / child tables: key presence is already checked
  }
}
