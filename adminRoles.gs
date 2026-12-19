/*******************************************************
 ADMIN ROLES, PERMISSIONS AND DISTRICT MANAGEMENT
 Add as a NEW file (AdminRoles.gs). Used together with the
 patched Code.gs and DataTransfer.gs from the same delivery.

 Permissions stored in Role_Master.PermissionsJson
   Workflow  : DATA_ENTRY, VERIFICATION, UPDATE_USER
   Admin     : MANAGE_USERS, MANAGE_ROLES, MANAGE_DISTRICTS, DATA_TRANSFER

 The built-in ADMIN role always has everything.
 Final approval (adminApprove) stays ADMIN-only on purpose.

 Safety rules for delegated (non-ADMIN) administrators:
   - cannot grant a permission they do not hold
   - cannot create/edit ADMIN accounts or higher-privileged users
   - cannot edit their own account
   - can manage users/institution users only inside their own districts
   - MANAGE_DISTRICTS and DATA_TRANSFER also need access to ALL districts
   - only ADMIN can import Role_Master / Users / Institution_Users / Districts
*******************************************************/

const WORKFLOW_PERMS_ = ['DATA_ENTRY', 'VERIFICATION', 'UPDATE_USER'];
const ADMIN_PERMS_ = ['MANAGE_USERS', 'MANAGE_ROLES', 'MANAGE_DISTRICTS', 'DATA_TRANSFER'];
const ALL_PERMS_ = WORKFLOW_PERMS_.concat(ADMIN_PERMS_);
const DISTRICT_CACHE_KEY_ = 'WHV_DISTRICTS_V1';

/*******************************************************
 DISTRICT LIST (Districts sheet is the source of truth;
 CFG.DISTRICT_LIST is only the first-time seed / fallback)
*******************************************************/
function readDistrictRows_() {
  try {
    const sh = getSS_().getSheetByName(CFG.SHEETS.DISTRICTS);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues().map(r => ({
      name: String(r[0]).trim(),
      state: String(r[1]).trim() || 'TAMIL NADU',
      active: String(r[2]).trim().toUpperCase() !== 'FALSE'
    })).filter(r => r.name);
  } catch (e) {
    return [];
  }
}

/** { all: every known district, active: districts open for new entries } */
function loadDistrictInfo_() {
  try {
    const cached = CacheService.getScriptCache().get(DISTRICT_CACHE_KEY_);
    if (cached) return JSON.parse(cached);
  } catch (e) { /* cache is optional */ }

  const rows = readDistrictRows_();
  const seen = {};
  const all = [];
  const active = [];
  rows.forEach(r => {
    const k = r.name.toLowerCase();
    if (seen[k]) return;
    seen[k] = true;
    all.push(r.name);
    if (r.active) active.push(r.name);
  });
  // Districts defined in code but missing from the sheet stay recognised and active.
  CFG.DISTRICT_LIST.forEach(d => {
    const k = d.toLowerCase();
    if (!seen[k]) { seen[k] = true; all.push(d); active.push(d); }
  });
  const byName = (a, b) => a.localeCompare(b);
  const info = { all: all.sort(byName), active: active.sort(byName) };
  try { CacheService.getScriptCache().put(DISTRICT_CACHE_KEY_, JSON.stringify(info), 300); } catch (e) { /* ignore */ }
  return info;
}

function getDistrictList_() { return loadDistrictInfo_().all.slice(); }
function getActiveDistrictList_() { return loadDistrictInfo_().active.slice(); }
function invalidateDistrictCache_() {
  try { CacheService.getScriptCache().remove(DISTRICT_CACHE_KEY_); } catch (e) { /* ignore */ }
}

/** Makes sure every built-in district exists in the Districts sheet. */
function seedDistrictsSheet_() {
  const ss = getSS_();
  let sh = ss.getSheetByName(CFG.SHEETS.DISTRICTS);
  if (!sh) sh = ss.insertSheet(CFG.SHEETS.DISTRICTS);
  ensureHeaders_(sh, HEADERS.Districts);
  const have = {};
  readDistrictRows_().forEach(r => { have[r.name.toLowerCase()] = true; });
  CFG.DISTRICT_LIST.forEach(d => {
    if (!have[d.toLowerCase()]) sh.appendRow([d, 'TAMIL NADU', true]);
  });
  invalidateDistrictCache_();
  return sh;
}

function adminListDistricts(token) {
  const u = requirePerm_(token, 'MANAGE_DISTRICTS');
  requireAllScope_(u);
  const sh = seedDistrictsSheet_();

  // record counts per district
  const counts = {};
  try {
    const data = getSheet_(CFG.SHEETS.DATA);
    const n = Math.max(0, data.getLastRow() - 1);
    if (n) {
      const headers = data.getRange(1, 1, 1, data.getLastColumn()).getDisplayValues()[0].map(h => String(h).trim());
      const a = headers.indexOf('InstitutionDistrictName'), b = headers.indexOf('DistrictName');
      const colA = a >= 0 ? data.getRange(2, a + 1, n, 1).getDisplayValues() : null;
      const colB = b >= 0 ? data.getRange(2, b + 1, n, 1).getDisplayValues() : null;
      for (let i = 0; i < n; i++) {
        const name = String((colA && colA[i][0]) || (colB && colB[i][0]) || '').trim().toLowerCase();
        if (name) counts[name] = (counts[name] || 0) + 1;
      }
    }
  } catch (e) { /* counts are informational */ }

  const rows = readDistrictRows_().map(r => ({
    DistrictName: r.name,
    StateName: r.state,
    Active: r.active,
    Records: counts[r.name.toLowerCase()] || 0
  })).sort((x, y) => x.DistrictName.localeCompare(y.DistrictName));
  return { ok: true, districts: rows };
}

function adminSaveDistrict(token, data) {
  const u = requirePerm_(token, 'MANAGE_DISTRICTS');
  requireAllScope_(u);
  data = data || {};
  const name = clean_(data.DistrictName).replace(/\s+/g, ' ');
  if (!/^[A-Za-z][A-Za-z .'\-]{1,59}$/.test(name)) {
    throw new Error('District name must be 2-60 characters: letters, spaces, dot, hyphen or apostrophe.');
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('The portal is busy. Please try again.');
  try {
    const sh = seedDistrictsSheet_();
    const vals = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 3).getDisplayValues();
    let row = 0;
    vals.forEach((r, i) => { if (String(r[0]).trim().toLowerCase() === name.toLowerCase()) row = i + 2; });

    if (row) {
      if (data.Active === undefined) throw new Error('This district already exists.');
      const active = data.Active === true || String(data.Active).toUpperCase() === 'TRUE';
      sh.getRange(row, 3).setValue(active);
      audit_({ UserId: u.userId, Email: u.email, Action: active ? 'DISTRICT_ACTIVATED' : 'DISTRICT_DEACTIVATED', Details: String(vals[row - 2][0]) });
      invalidateDistrictCache_();
      return { ok: true, message: 'District ' + (active ? 'activated.' : 'deactivated. Existing records and users are not affected.') };
    }

    const state = clean_(data.StateName).toUpperCase() || 'TAMIL NADU';
    sh.appendRow([name, state, true]);
    audit_({ UserId: u.userId, Email: u.email, Action: 'DISTRICT_ADDED', Details: name });
    invalidateDistrictCache_();
    return { ok: true, message: 'District added.' };
  } finally {
    lock.releaseLock();
  }
}

/*******************************************************
 ROLE DEFINITIONS AND PERMISSIONS
*******************************************************/
function parsePerms_(raw) {
  try {
    const p = JSON.parse(raw || '{}');
    return p && typeof p === 'object' && !Array.isArray(p) ? p : {};
  } catch (e) {
    return {};
  }
}

function readRoleDefs_() {
  const sh = ensureRoleMaster_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, ROLE_HEADERS_.length).getValues().map(r => ({
    RoleId: r[0], RoleName: String(r[1]).toUpperCase(), Description: r[2],
    BaseRole: String(r[3]).toUpperCase(), Permissions: parsePerms_(r[4]),
    Status: String(r[5]).toUpperCase(), IsSystem: r[6] === true
  }));
}

function getRoleDef_(roleName, defs) {
  const key = String(roleName || '').toUpperCase();
  return (defs || readRoleDefs_()).find(r => r.RoleName === key) || null;
}

/** Effective permission flags for a session user. */
function getUserPerms_(u, defs) {
  const out = {};
  ALL_PERMS_.forEach(p => { out[p] = false; });
  if (!u) return out;
  if (u.role === 'ADMIN') { ALL_PERMS_.forEach(p => { out[p] = true; }); return out; }
  if (u.role === 'INSTITUTION_USER') return out;
  const def = getRoleDef_(u.role, defs);
  if (def && def.Status === 'ACTIVE') ALL_PERMS_.forEach(p => { out[p] = def.Permissions[p] === true; });
  return out;
}

function requirePerm_(token, perm) {
  const u = requireSession_(token);
  if (u.role === 'ADMIN') return u;
  if (getUserPerms_(u)[perm]) return u;
  throw new Error('You do not have permission for this action.');
}

function requireAnyPerm_(token, perms) {
  const u = requireSession_(token);
  if (u.role === 'ADMIN') return u;
  const mine = getUserPerms_(u);
  if (perms.some(p => mine[p])) return u;
  throw new Error('You do not have permission for this action.');
}

function hasAllScope_(u) {
  return u.role === 'ADMIN' || (u.districts || []).includes('ALL');
}

function requireAllScope_(u) {
  if (hasAllScope_(u)) return u;
  throw new Error('This action needs access to all districts.');
}

/** Permissions held by `perms` that the actor does not hold. */
function missingPerms_(actor, perms, defs) {
  const mine = getUserPerms_(actor, defs);
  return ALL_PERMS_.filter(p => perms[p] === true && !mine[p]);
}

function assertPermsWithin_(actor, perms) {
  if (actor.role === 'ADMIN') return;
  const bad = missingPerms_(actor, perms);
  if (bad.length) throw new Error('You cannot grant permissions you do not hold: ' + bad.join(', ') + '.');
}

/** '' when the actor may manage a user with this role/districts, otherwise the reason. */
function userChangeProblem_(actor, roleName, roleDef, districtsStr, prev, email, defs) {
  if (actor.role === 'ADMIN') return '';
  if (email && String(email).toLowerCase() === String(actor.email).toLowerCase()) {
    return 'You cannot change your own account.';
  }
  const rn = String(roleName || '').toUpperCase();
  if (rn === 'ADMIN' || (roleDef && roleDef.BaseRole === 'ADMIN')) {
    return 'Only an administrator can manage administrator accounts.';
  }
  if (!roleDef) return 'Select an active role.';
  if (missingPerms_(actor, roleDef.Permissions || {}, defs).length) {
    return 'This role has permissions above your own level.';
  }
  if (prev) {
    const pr = String(prev.role || '').toUpperCase();
    if (pr === 'ADMIN') return 'Only an administrator can manage administrator accounts.';
    const pd = getRoleDef_(pr, defs);
    if (pd && missingPerms_(actor, pd.Permissions || {}, defs).length) {
      return 'This user has a higher access level than yours.';
    }
  }
  if (!hasAllScope_(actor)) {
    const within = list => parseDistricts_(list).every(d => d !== 'ALL' && canAccessDistrict_(actor, d));
    if (!within(districtsStr)) return 'You can assign only districts within your own access.';
    if (prev && !within(prev.districts)) return 'This user has access outside your districts.';
  }
  return '';
}

function assertCanManageUser_(actor, roleName, roleDef, districtsStr, prev, email) {
  const problem = userChangeProblem_(actor, roleName, roleDef, districtsStr, prev, email);
  if (problem) throw new Error(problem);
}

/*******************************************************
 ROLE MANAGEMENT
*******************************************************/
function adminListRoles(token) {
  const actor = requireAnyPerm_(token, ['MANAGE_ROLES', 'MANAGE_USERS']);
  const defs = readRoleDefs_();
  let roles = defs;
  if (actor.role !== 'ADMIN') {
    roles = defs.filter(r => r.BaseRole !== 'ADMIN' && missingPerms_(actor, r.Permissions, defs).length === 0);
  }
  return {
    ok: true,
    roles: roles,
    catalog: { workflow: WORKFLOW_PERMS_, admin: ADMIN_PERMS_ },
    myPermissions: getUserPerms_(actor, defs)
  };
}

function adminSaveRole(token, data) {
  const actor = requirePerm_(token, 'MANAGE_ROLES');
  data = data || {};
  const name = clean_(data.RoleName).toUpperCase().replace(/[^A-Z0-9_]/g, '_');
  const desc = clean_(data.Description);
  let base = clean_(data.BaseRole).toUpperCase();

  if (!/^[A-Z][A-Z0-9_]{2,39}$/.test(name)) throw new Error('Role name must be 3-40 characters (letters, numbers, underscore).');
  if (SYSTEM_ROLES_.includes(name) || name === 'NONE' || name === 'INSTITUTION_USER') throw new Error('System role names are reserved.');

  const perms = data.Permissions || {};
  const allowed = {};
  ALL_PERMS_.forEach(p => { allowed[p] = !!perms[p]; });
  if (!ALL_PERMS_.some(p => allowed[p])) throw new Error('Select at least one permission.');

  const wf = WORKFLOW_PERMS_.filter(p => allowed[p]);
  if (wf.length) {
    if (!wf.includes(base)) throw new Error('Choose a base workflow that matches an enabled workflow permission.');
  } else {
    base = 'NONE';   // administration-only role
  }
  const status = String(data.Status || 'ACTIVE').toUpperCase();
  if (!['ACTIVE', 'INACTIVE'].includes(status)) throw new Error('Invalid role status.');

  assertPermsWithin_(actor, allowed);

  const sh = ensureRoleMaster_();
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, ROLE_HEADERS_.length).getValues() : [];
  let row = 0;
  rows.forEach((r, i) => {
    if (String(r[0]) === String(data.RoleId || '') || String(r[1]).toUpperCase() === name) row = i + 2;
  });
  if (row && sh.getRange(row, 7).getValue() === true) throw new Error('System roles cannot be edited.');
  if (row) assertPermsWithin_(actor, parsePerms_(sh.getRange(row, 5).getValue()));

  const obj = [
    row ? sh.getRange(row, 1).getValue() : Utilities.getUuid(), name, desc, base,
    JSON.stringify(allowed), status, false, row ? sh.getRange(row, 8).getValue() : now_(), now_()
  ];
  if (row) sh.getRange(row, 1, 1, obj.length).setValues([obj]); else sh.appendRow(obj);
  audit_({ UserId: actor.userId, Email: actor.email, Action: row ? 'UPDATE_ROLE' : 'CREATE_ROLE', Details: name + ' ' + JSON.stringify(allowed) });
  return { ok: true, message: 'Role saved successfully.' };
}

/** Guard used by adminDeleteRole in Code.gs. */
function assertCanDeleteRole_(actor, sh, row) {
  if (actor.role !== 'ADMIN') assertPermsWithin_(actor, parsePerms_(sh.getRange(row, 5).getValue()));
  audit_({ UserId: actor.userId, Email: actor.email, Action: 'DELETE_ROLE', Details: String(sh.getRange(row, 2).getValue()) });
}

/** Users the actor is allowed to see in the staff list. */
function filterManageableUsers_(actor, users) {
  if (actor.role === 'ADMIN') return users;
  const defs = readRoleDefs_();
  return users.filter(u => !userChangeProblem_(actor, u.Role, getRoleDef_(u.Role, defs), u.Districts, null, '', defs));
}
