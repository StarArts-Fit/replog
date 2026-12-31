/**
 * RepLog – Google Apps Script backend for the RepLog Google Sheet.
 * Paste this whole file into Extensions > Apps Script (replace everything in Code.gs).
 *
 * Logins: each person has a username + password (stored hashed in the Users tab).
 * INVITE_CODE below is what a new person must enter once to create an account
 * (and what Ani enters once to set a login on the existing U001 record).
 * After any change: Deploy > Manage deployments > pencil > Version: New version > Deploy.
 * Version 2026-12-31a: watch answers start on their own line and end with the time they were sent, so an old message left on
 *                      the watch is easy to spot. A late message from an earlier activity can no longer replace the running one.
 * Version 2026-12-29a: sugar. FoodLog columns N sugar_g (total) and O added_sugar_g (added automatically; older rows are not
 *                      changed), su / as on every food entry, daily sugar in totals and Reports, goal type "Added sugar limit
 *                      per day" (36 g suggested). Claude food key op 'sugar' sets sugar on saved rows by id.
 *                      📷 photo: a sizes box, careful meat estimates, the biggest guess, and a question when a size is unclear.
 * Version 2026-12-21f: faster opening: read-only actions (init, history, food, getGoals, week) read each tab once
 *                      and reuse it (ROWS_MEMO); actions that write never use it.
 * Version 2026-12-21e: 📷 photo access. Only the admin (U001) has it by default; the admin turns it on per user
 *                      (Script Properties pa_<uid> = 'own' their own key, billed to them | 'admin' the admin's key and credit).
 *                      action photoAccess (admin only): list users / set access. Off = button hidden, calls refused.
 * Version 2026-12-21d: 📷 photo is a conversation: foodPhoto takes history [{a, fix}] and revises the same estimate;
 *                      My foods (Script Properties mf_<uid>, action myFoods, claudeFood op 'myfoods') go with every photo;
 *                      items carry source (photo | my food | label).
 * Version 2026-12-21c: authorize() to run once in the editor (grants every permission RepLog uses, writes nothing);
 *                      the 📷 photo says so in plain words if Google's permission is missing.
 * Version 2026-12-21b: fiber. FoodLog column M fiber_g (added automatically; older rows are not changed), fb on every
 *                      food entry (Food screen, edit, paste lines, 📷 estimates, Claude food key), daily fiber in totals
 *                      and Reports, goal type "Fiber per day". Claude food key op 'fiber' sets fiber on saved rows by id.
 * Version 2026-12-21a: watch / machine calories for cardio (Sets column AB kcal_manual, used instead of the estimate),
 *                      edit a saved activity (actions getActivity / editActivity), elliptical level + mph per interval
 *                      (l in set_details), interval rounds, food photo with the user's own Claude API key
 *                      (actions photoSetup / foodPhoto; key and balance kept in Script Properties), version in init and ping.
 * Version 2026-12-19a: init and the food action also send burn (workout kcal per day) for the Food screen.
 * Version 2026-12-18a: Food log (FoodLog tab, added automatically; actions food / saveFood / deleteFood / importFood),
 *                      daily food goals (Food kcal per day, Protein per day), food in Reports (history sends it),
 *                      template items keep target minutes, a note and an interval pattern (min, note, segs),
 *                      Claude food key (Settings > Claude food key; doPost action claudeFood: food entries only).
 *                      Effort: per-set effort (e in set_details), setEffort fills in a skipped effort after the workout;
 *                      strength goals count every machine with the same core name (45° and Seated Leg Press);
 *                      init sends lastWeighIn for the weigh-in reminder.
 * Version 2026-12-17a: reps, lifting and resting time for each set, and treadmill / bike / rower intervals
 *                      (Sets columns Z total_reps and AA set_details, added automatically). Older rows are not changed.
 * Version 2026-12-12b: tire flip logged as trips like the sled; its volume (lb lifted) is left blank. Run fixTripVolume once.
 * Version 2026-12-12a: no duplicate activities: each save carries the phone's activity id (Sets column Y, client_id);
 *                      a retried save of the same activity returns the row already saved instead of adding another.
 * Version 2026-11-07i: Apple Watch shortcut (Set / Pause / End / Status) via a per-user watch key.
 * Version 2026-11-08k: watch answers say what the next Set / Pause tap will do.
 * Version 2026-11-08j: Reports (history action: the logged-in user's own activities and weigh-ins only).
 * Version 2026-12-10b: sled push / pull logged as trips; its volume (lb lifted) is left blank. Run fixSledVolume once.
 * Version 2026-12-10a: workout templates (Templates tab; actions saveTemplate / deleteTemplate; init sends templates).
 * Version 2026-12-08b: watch answers put the NEXT step first, in three short lines.
 * Version 2026-12-08a: init also sends "recent": the last workout's activities in order (to offer
 *                      "Repeat last workout") and the last weight / reps / sets used on each machine.
 */

const VERSION = '2026-12-31a';
const API_KEY = 'SET_BY_GITHUB_ACTION';   // = the invite code
const SESSION_DAYS = 180;                                   // stay logged in this long per phone

/* ---------------- Web endpoints ---------------- */

function doGet(e) {
  const p = (e && e.parameter) || {};
  // No action = open the phone app (Index.html)
  if (!p.action) {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('RepLog')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
  }
  // Health check only. All data access goes through the logged-in app.
  if (p.action === 'ping' && p.key === API_KEY) {
    return out({ ok: true, version: VERSION, sheet: SpreadsheetApp.getActive().getName(), timeZone: Session.getScriptTimeZone() });
  }
  return out({ ok: false, error: 'not allowed' });
}

// The hosted app (GitHub Pages) sends {token, action, payload} here; same rules as the in-Google app.
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'bad request' }); }
  // Apple Watch shortcut: {action:'watch', key, cmd} -> a short plain-text answer for the watch screen.
  // It starts with a line break, so text the shortcut puts in front of it ("Do you want to continue?") doesn't run into it.
  if (b.action === 'watch') return ContentService.createTextOutput('\n' + watchCmd(b.key, b.cmd)).setMimeType(ContentService.MimeType.TEXT);
  // Claude adds food you send it as a photo or text: {action:'claudeFood', key, op, ...}. The key works for food entries only.
  if (b.action === 'claudeFood') return out(claudeFood(b));
  return ContentService.createTextOutput(api(b.token, b.action, b.payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- Called by the phone app (google.script.run) ---------------- */

function api(token, action, payload) {
  const b = payload || {};
  const writes = ['signup', 'login', 'requestReset', 'resetPassword', 'logWeight', 'startWorkout', 'logSet', 'endWorkout', 'cancelWorkout', 'logout', 'saveProfile', 'saveGoal', 'setGoalStatus', 'liveSync', 'watchKey', 'claudeKey', 'saveTemplate', 'deleteTemplate', 'saveFood', 'deleteFood', 'importFood', 'setEffort', 'editActivity', 'photoSetup', 'myFoods', 'photoAccess'];
  const lock = LockService.getScriptLock();
  if (writes.indexOf(action) >= 0) lock.waitLock(20000);
  ROWS_MEMO = READ_ONLY_ACTIONS.indexOf(action) >= 0 ? {} : null;
  try {
    let res;
    if (action === 'signup') res = signup(b);
    else if (action === 'login') res = login(b);
    else if (action === 'requestReset') res = requestReset(b);
    else if (action === 'resetPassword') res = resetPassword(b);
    else {
      const userId = sessionUser(token);
      if (!userId) return JSON.stringify({ ok: false, error: 'Please log in again.', code: 'auth' });
      b.user_id = userId;                       // never trust a user_id sent by the phone
      if (['logSet', 'endWorkout', 'cancelWorkout'].indexOf(action) >= 0) {
        const w = findBy('Workouts', 'workout_id', b.workout_id);
        if (!w) return JSON.stringify({ ok: false, code: 'no_workout', error: 'This workout is no longer in the Sheet.' });
        if (w.user_id !== userId) return JSON.stringify({ ok: false, error: 'That workout belongs to another user.' });
      }
      switch (action) {
        case 'init':
          res = {
            ok: true,
            version: VERSION,
            photo: photoStatus(userId),             // 📷 food photo: key saved?, balance
            features: { setDetails: true, kcalManual: true, editActivity: true },          // tells the phone this script saves reps and times per set
            goals: goalsFor(userId),
            user: publicUser(findBy('Users', 'user_id', userId)),
            latestWeightKg: latestKg(userId),
            latestWeightLb: latestLb(userId),
            lastWeighIn: lastWeighIn(userId),        // yyyy-mm-dd of the latest BodyLog entry, for the weigh-in reminder
            week: weekStats(userId),
            machines: rows('Machines'),
            lookup: rows('MET_Lookup').filter(r => typeof r.met === 'number'),
            recent: recentFor(userId),
            templates: templatesFor(userId),
            food: foodFor(userId, 14),              // last 14 days, for the home card and the Food screen
            burn: burnFor(userId, 14)               // workout kcal per day, same 14 days
          };
          break;
        case 'logWeight':     res = logWeight(b); break;
        case 'startWorkout':  res = startWorkout(b); break;
        case 'logSet':        res = logSet(b); break;
        case 'endWorkout':    res = endWorkout(b); break;
        case 'cancelWorkout': res = cancelWorkout(b); break;
        case 'week':          res = { ok: true, week: weekStats(userId) }; break;
        case 'getGoals':      res = { ok: true, goals: goalsFor(userId) }; break;
        case 'saveGoal':      res = saveGoal(b); break;
        case 'setGoalStatus': res = setGoalStatus(b); break;
        case 'saveProfile':   res = saveProfile(b); break;
        case 'logout':        res = logout(token); break;
        case 'liveSync':      res = liveSync(b); break;
        case 'watchKey':      res = watchKey(userId); break;
        case 'claudeKey':     res = claudeKey(userId); break;
        case 'history':       res = history(userId); break;
        case 'saveTemplate':  res = saveTemplate(b); break;
        case 'deleteTemplate': res = deleteTemplate(b); break;
        case 'food':          res = { ok: true, food: foodFor(userId, Number(b.days) || 14), burn: burnFor(userId, Number(b.days) || 14) }; break;
        case 'saveFood':      res = saveFood(b); break;
        case 'deleteFood':    res = deleteFood(b); break;
        case 'importFood':    res = importFood(b); break;
        case 'setEffort':     res = setEffort(userId, b); break;
        case 'getActivity':   res = getActivity(userId, b); break;
        case 'editActivity':  res = editActivity(userId, b); break;
        case 'photoSetup':    res = photoSetup(userId, b); break;
        case 'foodPhoto':     res = foodPhoto(userId, b); break;
        case 'myFoods':       res = photoAccessOf(userId) === 'off' ? noPhoto() : myFoods(userId, b); break;
        case 'photoAccess':   res = photoAccessAdmin(userId, b); break;   // no lock: the Claude call takes several seconds
        default:              res = { ok: false, error: 'unknown action' };
      }
    }
    return JSON.stringify(res);
  } catch (err) {
    return JSON.stringify({ ok: false, error: String(err) });
  } finally {
    ROWS_MEMO = null;
    if (writes.indexOf(action) >= 0) lock.releaseLock();
  }
}

/* ---------------- Profile & goals (each user edits only their own) ---------------- */

// Users columns the app may change: B name, D phone, E sex, F birth_year, H height_in, K activity, L experience, M resting HR, N injuries
const PROFILE_COLS = { full_name: 2, phone: 4, sex: 5, birth_year: 6, height_in: 8, activity_level: 11, experience: 12, resting_hr_bpm: 13, injuries_limits: 14 };

function saveProfile(b) {
  const hit = userRowIndex('user_id', b.user_id);
  if (!hit) return { ok: false, error: 'User not found.' };
  const sh = sheet('Users');
  Object.keys(PROFILE_COLS).forEach(k => {
    if (b[k] === undefined) return;
    let v = b[k];
    if (['birth_year', 'height_in', 'resting_hr_bpm'].indexOf(k) >= 0) v = (v === '' || v === null) ? '' : Number(v);
    sh.getRange(hit.row, PROFILE_COLS[k]).setValue(v);
  });
  SpreadsheetApp.flush();
  return { ok: true, user: publicUser(userRowIndex('user_id', b.user_id).user) };
}

// Machine ids whose name holds every core word of machine id's name ("45° Leg Press" -> leg, press).
const LIFT_FILLER = ['machine', 'plate', 'loaded', 'selectorized', 'seated', 'standing', 'hammer', 'strength', 'the', 'and', 'with'];
function liftWords(name) {
  return String(name || '').toLowerCase().replace(/[^a-z ]+/g, ' ').split(/\s+/).filter(w => w.length > 2 && LIFT_FILLER.indexOf(w) < 0);
}
function sameLift(id, machines) {
  const me = machines.find(m => m.machine_id === id);
  const core = me ? liftWords(me.name) : [];
  if (!core.length) return [id];
  return machines.filter(m => { const w = liftWords(m.name); return core.every(c => w.indexOf(c) >= 0); }).map(m => m.machine_id).concat([id]);
}

// Goals with live progress. Strength goals keep the machine id at the start of notes ("M001 · ...").
function goalsFor(userId) {
  const goals = rows('Goals').filter(g => g.user_id === userId && g.status !== 'Dropped');
  const lb = latestLb(userId), week = weekStats(userId);
  const sets = rows('Sets').filter(x => x.user_id === userId);
  const machines = goals.some(g => g.goal_type === 'Strength (load x reps)') ? rows('Machines') : [];
  const food = goals.some(g => /per day$/.test(g.goal_type)) ? foodToday(userId) : null;
  return goals.map(g => {
    let current = null;
    switch (g.goal_type) {
      case 'Target body weight':      current = lb; break;
      case 'Workouts per week':       current = week.workouts; break;
      case 'Active kcal per week':    current = week.kcal; break;
      case 'Active minutes per week': current = week.minutes; break;
      case 'Food kcal per day':       current = food.kcal; break;
      case 'Protein per day':         current = food.protein; break;
      case 'Fiber per day':           current = food.fiber; break;
      case 'Added sugar limit per day': current = food.added; break;
      case 'Strength (load x reps)': {
        const m = String(g.notes || '').match(/^(M\d+)/), reps = Number((String(g.unit).match(/x\s*(\d+)/) || [])[1] || 0);
        if (m) {
          // Any machine with the same core name counts, e.g. "45° Leg Press" also matches "Leg Press (horizontal)".
          const ids = sameLift(m[1], machines);
          const best = sets.filter(x => ids.indexOf(x.machine_id) >= 0 && (!reps || Number(x.reps_per_set) >= reps))
                           .reduce((mx, x) => Math.max(mx, Number(x.load_lb) || 0), 0);
          current = best || null;
        }
        break;
      }
    }
    return {
      goal_id: g.goal_id, goal_type: g.goal_type, target_value: g.target_value, unit: g.unit,
      start_value: g.start_value, start_date: g.start_date, by_date: g.by_date, status: g.status,
      notes: g.notes, current: current
    };
  });
}

// b: goal_id (empty = new), goal_type, target_value, unit, start_value, by_date (yyyy-mm-dd), notes
function saveGoal(b) {
  const types = ['Target body weight', 'Workouts per week', 'Active kcal per week', 'Active minutes per week',
                 'Strength (load x reps)', 'Body fat %', 'Waist', 'Streak (weeks)', 'Food kcal per day', 'Protein per day', 'Fiber per day',
                 'Added sugar limit per day'];
  if (types.indexOf(b.goal_type) < 0) return { ok: false, error: 'Pick a goal type.' };
  if (b.target_value === '' || isNaN(Number(b.target_value))) return { ok: false, error: 'Enter a target number.' };
  const byDate = b.by_date ? new Date(b.by_date + 'T12:00:00') : '';
  const sh = sheet('Goals');
  if (b.goal_id) {
    const list = rows('Goals');
    const i = list.findIndex(g => g.goal_id === b.goal_id);
    if (i < 0 || list[i].user_id !== b.user_id) return { ok: false, error: 'Goal not found.' };
    sh.getRange(i + 2, 3, 1, 4).setValues([[b.goal_type, Number(b.target_value), b.unit || '', b.start_value === '' ? '' : Number(b.start_value)]]);
    sh.getRange(i + 2, 8).setValue(byDate);
    sh.getRange(i + 2, 12).setValue(b.notes || '');
  } else {
    const id = 'G' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMddHHmmss');
    addRow('Goals',
      [id, b.user_id, b.goal_type, Number(b.target_value), b.unit || '', b.start_value === '' || b.start_value == null ? '' : Number(b.start_value),
       dateOnly(new Date()), byDate, '', '', 'Active', b.notes || ''],
      { I: '=IF(H{r}="","",ROUND((H{r}-TODAY())/7,1))',
        J: '=IF(OR(H{r}="",F{r}="",I{r}="",I{r}<=0),"",ROUND((D{r}-F{r})/I{r},2))' },
      { G: 'yyyy-mm-dd', H: 'yyyy-mm-dd', I: '0.0', J: '0.00' });
  }
  SpreadsheetApp.flush();
  return { ok: true, goals: goalsFor(b.user_id) };
}

// b: goal_id, status (Active | Achieved | Paused | Dropped). Dropped = removed from the app, kept in the Sheet.
function setGoalStatus(b) {
  const list = rows('Goals'), i = list.findIndex(g => g.goal_id === b.goal_id);
  if (i < 0 || list[i].user_id !== b.user_id) return { ok: false, error: 'Goal not found.' };
  if (['Active', 'Achieved', 'Paused', 'Dropped'].indexOf(b.status) < 0) return { ok: false, error: 'Unknown status.' };
  sheet('Goals').getRange(i + 2, 11).setValue(b.status);
  SpreadsheetApp.flush();
  return { ok: true, goals: goalsFor(b.user_id) };
}

/* ---------------- Logins ---------------- */

// Users tab gets three extra columns the first time: username, pw_salt, pw_hash (salt + hash hidden).
function ensureAuthColumns() {
  const sh = sheet('Users');
  if (sh.getRange('P1').getValue() === 'username') return;
  sh.getRange('P1:R1').setValues([['username', 'pw_salt', 'pw_hash']]);
  sh.getRange('O1').copyFormatToRange(sh, 16, 18, 1, 1);
  sh.getRange('P1').setNote('Login name = email, lower case. Passwords are never stored, only a salted hash (columns Q-R, hidden).');
  sh.hideColumns(17, 2);
}

// Salted SHA-256, repeated so a stolen hash is slow to guess. Good for family use, not bank-grade.
function hashPassword(password, salt) {
  let h = salt + ':' + password, bytes;
  for (let i = 0; i < 300; i++) {
    bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h, Utilities.Charset.UTF_8);
    h = Utilities.base64Encode(bytes) + salt;
  }
  return Utilities.base64Encode(bytes);
}
function sha(text) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}
function cleanUsername(u) { return String(u || '').trim().toLowerCase(); }

function userRowIndex(key, value) {   // { row (1-based sheet row), user } or null
  if (value === undefined || value === null || value === '') return null;
  const list = rows('Users');
  for (let i = 0; i < list.length; i++) if (String(list[i][key]).toLowerCase() === String(value).toLowerCase() && value !== '') return { row: i + 2, user: list[i] };
  return null;
}
function setCredentials(row, username, password) {
  const salt = Utilities.getUuid();
  // 'h' prefix: a hash starting with + would otherwise be read by Sheets as a formula
  sheet('Users').getRange(row, 16, 1, 3).setValues([[username, salt, 'h' + hashPassword(password, salt)]]);
}
function publicUser(u) {
  if (!u) return null;
  return { user_id: u.user_id, full_name: u.full_name, username: u.username, units: u.units,
           email: u.email, phone: u.phone, sex: u.sex, birth_year: u.birth_year, height_in: u.height_in,
           activity_level: u.activity_level, experience: u.experience, resting_hr_bpm: u.resting_hr_bpm,
           injuries_limits: u.injuries_limits };
}

// b: invite, full_name, email (required, becomes the username), phone (optional), password
function signup(b) {
  ensureAuthColumns();
  if (b.invite !== API_KEY) return { ok: false, error: 'Invite code is not right.' };
  const email = cleanUsername(b.email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, error: 'Enter a valid email address.' };
  if (String(b.password || '').length < 8) return { ok: false, error: 'Password must be at least 8 characters.' };
  if (findLogin(email)) return { ok: false, error: 'This email already has a login. Log in instead.' };
  // Existing person without a login (e.g. U001) -> claim that record by email, else by phone
  let hit = userRowIndex('email', email) || (b.phone && userRowIndex('phone', b.phone));
  if (hit && hit.user.username) return { ok: false, error: 'This record already has a login. Log in instead.' };
  let userId;
  const claimed = !!hit;
  if (hit) {
    userId = hit.user.user_id;
    if (!hit.user.email) sheet('Users').getRange(hit.row, 3).setValue(email);   // matched by phone: store the email
  } else {
    if (!b.full_name) return { ok: false, error: 'Enter your full name.' };
    const r = registerUser({ full_name: b.full_name, email: email, phone: b.phone });
    if (!r.ok) return r;
    userId = r.user_id;
    hit = userRowIndex('user_id', userId);
  }
  setCredentials(hit.row, email, b.password);
  return { ok: true, token: newSession(userId), user_id: userId, claimed: claimed };
}

// A login is found by username (= email for new logins) or by the email on the Users row.
function findLogin(id) {
  const v = cleanUsername(id);
  if (!v) return null;
  const hit = userRowIndex('username', v) || userRowIndex('email', v);
  return hit && hit.user.username && hit.user.pw_hash ? hit : null;
}

// b: username, password
function login(b) {
  ensureAuthColumns();
  const username = cleanUsername(b.username);
  const cache = CacheService.getScriptCache(), key = 'fail_' + username;
  const fails = Number(cache.get(key) || 0);
  if (fails >= 5) return { ok: false, error: 'Too many tries. Wait 10 minutes and try again.' };
  const hit = findLogin(username);
  const stored = hit ? String(hit.user.pw_hash) : '', tried = hit ? hashPassword(String(b.password || ''), hit.user.pw_salt) : '';
  if (!hit || (stored !== tried && stored !== 'h' + tried)) {
    cache.put(key, String(fails + 1), 600);
    return { ok: false, error: 'Email or password is not right.' };
  }
  cache.remove(key);
  return { ok: true, token: newSession(hit.user.user_id), user_id: hit.user.user_id };
}

// Sessions tab: one row per logged-in phone. Only a hash of the token is stored.
function sessionsSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Sessions');
  if (!sh) {
    sh = ss.insertSheet('Sessions');
    sh.getRange('A1:D1').setValues([['token_hash', 'user_id', 'created', 'expires']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function newSession(userId) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  const now = new Date(), exp = new Date(now.getTime() + SESSION_DAYS * 86400000);
  sessionsSheet().appendRow(['h' + sha(token), userId, now, exp]);
  return token;
}
function sessionUser(token) {
  if (!token) return null;
  const h = sha(String(token));
  const cache = CacheService.getScriptCache();
  const cached = cache.get('s_' + h);
  if (cached) return cached;
  const v = sessionsSheet().getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    const stored = String(v[i][0]);
    if ((stored === 'h' + h || stored === h) && new Date(v[i][3]) > new Date()) { cache.put('s_' + h, v[i][1], 600); return v[i][1]; }
  }
  return null;
}
function logout(token) {
  const h = sha(String(token || ''));
  const sh = sessionsSheet(), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === h || String(v[i][0]) === 'h' + h) sh.deleteRow(i + 1);
  CacheService.getScriptCache().remove('s_' + h);
  return { ok: true };
}
function ownsWorkout(userId, workoutId) {
  const w = findBy('Workouts', 'workout_id', workoutId);
  return !!w && w.user_id === userId;
}

/* ---------------- Forgot password: emailed 6-digit code ---------------- */
// Sent from the Sheet owner's Gmail via MailApp. Code valid 15 minutes, 5 tries, one email per minute.

// b: username (email). Same answer whether or not it exists, so it can't be used to probe accounts.
function requestReset(b) {
  ensureAuthColumns();
  const generic = { ok: true, message: 'If that email has a RepLog login, a code is on its way. Check your inbox and spam folder.' };
  const hit = findLogin(b.username);
  const cache = CacheService.getScriptCache();
  if (!hit || !hit.user.email || String(hit.user.email).indexOf('@') < 0) return generic;
  const uid = hit.user.user_id;
  if (cache.get('resetwait_' + uid)) return generic;
  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put('reset_' + uid, sha(code + uid) + '|0', 900);
  cache.put('resetwait_' + uid, '1', 60);
  MailApp.sendEmail(hit.user.email, 'RepLog password reset code',
    'Your RepLog reset code is ' + code + '\n\nIt works for 15 minutes. If you did not ask for this, ignore this email; your password stays the same.');
  return generic;
}

// b: username (email), code, password (new)
function resetPassword(b) {
  const hit = findLogin(b.username);
  if (!hit) return { ok: false, error: 'Code expired. Ask for a new one.' };
  const uid = hit.user.user_id;
  const cache = CacheService.getScriptCache(), key = 'reset_' + uid;
  const saved = cache.get(key);
  if (!saved) return { ok: false, error: 'Code expired. Ask for a new one.' };
  const [codeHash, triesText] = saved.split('|'), tries = Number(triesText);
  if (tries >= 5) { cache.remove(key); return { ok: false, error: 'Too many wrong codes. Ask for a new one.' }; }
  if (sha(String(b.code || '').trim() + uid) !== codeHash) {
    cache.put(key, codeHash + '|' + (tries + 1), 900);
    return { ok: false, error: 'That code is not right.' };
  }
  if (String(b.password || '').length < 8) return { ok: false, error: 'Password must be at least 8 characters.' };
  cache.remove(key);
  setCredentials(hit.row, hit.user.username, b.password);
  const sh = sessionsSheet(), v = sh.getDataRange().getValues();   // log out other phones
  for (let i = v.length - 1; i >= 1; i--) if (v[i][1] === uid) sh.deleteRow(i + 1);
  return { ok: true, token: newSession(uid), user_id: uid };
}

// Run once from the editor after pasting: Google asks you to allow RepLog to send email as you.
function authorizeEmail() {
  Logger.log('Email allowed. Emails left today: ' + MailApp.getRemainingDailyQuota());
}

/* Owner tool (backup for people with no email on file): reset someone's password. Fill in the two values, choose adminResetPassword
   in the function list, click Run, then clear the password from the code again. */
function adminResetPassword() {
  const USERNAME = '';        // their login email (or older username)
  const NEW_PASSWORD = '';    // at least 8 characters
  ensureAuthColumns();
  const hit = findLogin(USERNAME);
  if (!hit || NEW_PASSWORD.length < 8) { Logger.log('Not found, or password too short.'); return; }
  setCredentials(hit.row, hit.user.username, NEW_PASSWORD);
  // log out that user's phones
  const sh = sessionsSheet(), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (v[i][1] === hit.user.user_id) sh.deleteRow(i + 1);
  Logger.log('Password reset for ' + USERNAME + ' (' + hit.user.user_id + '). Now clear NEW_PASSWORD from the code.');
}

// This week (Monday to today): workouts, minutes, kcal, plus weekly kcal target from Goals
function weekStats(userId) {
  const now = new Date();
  const monday = dateOnly(now);
  monday.setDate(monday.getDate() - ((monday.getDay() + 6) % 7));
  const ws = rows('Workouts').filter(w => w.user_id === userId && w.date && new Date(w.date) >= monday);
  const ss = rows('Sets').filter(s => s.user_id === userId && s.date && new Date(s.date) >= monday);
  const goal = rows('Goals').find(g => g.user_id === userId && g.goal_type === 'Active kcal per week' && g.status === 'Active');
  const sum = (arr, k) => arr.reduce((t, x) => t + (typeof x[k] === 'number' ? x[k] : 0), 0);
  return {
    workouts: ws.length,
    minutes: Math.round(sum(ss, 'duration_min')),
    kcal: Math.round(sum(ss, 'kcal')),
    kcalTarget: goal ? goal.target_value : null
  };
}

/* ---------------- Actions ---------------- */

// b: full_name, email, phone, sex, birth_year, height_in, units, activity_level, experience, resting_hr, injuries
function registerUser(b) {
  const users = rows('Users');
  const hit = users.find(u => (b.email && u.email === b.email) || (b.phone && String(u.phone) === String(b.phone)));
  if (hit) return { ok: true, user_id: hit.user_id, existing: true };
  if (!b.full_name || (!b.email && !b.phone)) return { ok: false, error: 'name and email or phone required' };
  const id = 'U' + ('000' + (users.length + 1)).slice(-3);
  addRow('Users',
    [id, b.full_name, b.email || '', b.phone || '', b.sex || '', b.birth_year || '', '', b.height_in || '', '',
     b.units || 'lb / in', b.activity_level || '', b.experience || '', b.resting_hr || '', b.injuries || '', new Date()],
    { G: '=IF(F{r}="","",YEAR(TODAY())-F{r})', I: '=IF(H{r}="","",ROUND(H{r}*2.54,1))' },
    { O: 'yyyy-mm-dd hh:mm' });
  return { ok: true, user_id: id, existing: false };
}

// b: user_id, weight_lb, body_fat_pct (0.22 = 22%), waist_in, notes
function logWeight(b) {
  if (!b.user_id || !b.weight_lb) return { ok: false, error: 'user_id and weight_lb required' };
  const today = dateOnly(new Date());
  // One weigh-in per person per day: saving again today updates today's row instead of adding another
  const sh = sheet('BodyLog'), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) {
    if (v[i][1] === b.user_id && v[i][0] instanceof Date && v[i][0].getTime() === today.getTime()) {
      sh.getRange(i + 1, 3).setValue(Number(b.weight_lb));
      SpreadsheetApp.flush();
      return { ok: true, updated: true, latestWeightKg: latestKg(b.user_id), latestWeightLb: latestLb(b.user_id) };
    }
  }
  addRow('BodyLog',
    [today, b.user_id, Number(b.weight_lb), '', b.body_fat_pct || '', b.waist_in || '', b.notes || ''],
    { D: '=IF(C{r}="","",ROUND(C{r}*0.45359237,1))' },
    { A: 'yyyy-mm-dd', D: '0.0' });
  SpreadsheetApp.flush();
  return { ok: true, updated: false, latestWeightKg: latestKg(b.user_id), latestWeightLb: latestLb(b.user_id) };
}

// b: user_id, start (ISO time, optional)
function startWorkout(b) {
  if (!b.user_id) return { ok: false, error: 'user_id required' };
  const start = b.start ? new Date(b.start) : new Date();
  let id = 'W' + Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
  const existing = rows('Workouts').map(w => w.workout_id);
  let n = 2;
  while (existing.indexOf(id) >= 0) id = id.split('_')[0] + '_' + (n++);   // never reuse a workout ID
  addRow('Workouts',
    [id, b.user_id, dateOnly(start), start, '', '', '', '', '', b.notes || ''],
    {
      F: '=IF(OR(D{r}="",E{r}=""),"",ROUND((E{r}-D{r})*1440,0))',
      G: '=COUNTIF(Sets!$B:$B,A{r})',
      H: '=ROUND(SUMIF(Sets!$B:$B,A{r},Sets!$Q:$Q),0)',
      I: '=SUMIF(Sets!$B:$B,A{r},Sets!$R:$R)'
    },
    { C: 'yyyy-mm-dd', D: 'h:mm am/pm', E: 'h:mm am/pm', F: '0', G: '0', H: '0', I: '#,##0' });
  return { ok: true, workout_id: id };
}

// b: workout_id, user_id, machine_id, load_lb, reps, sets, start, end (ISO), rpe, met_override, body_kg, photo_url, notes,
//    set_details (JSON text, see cleanDetails)
function logSet(b) {
  if (!b.workout_id || !b.machine_id || !b.start || !b.end) return { ok: false, error: 'workout_id, machine_id, start, end required' };
  ensureSplitHeaders();
  ensureClientIdHeader();
  ensureDetailHeaders();
  ensureManualHeader();
  // Same activity sent again (the first save got through but its answer was lost): return that row, add nothing.
  if (b.client_id) {
    const prev = findSetRow(b.client_id);
    if (prev) return setResult(prev, 'already saved');
  }
  const start = new Date(b.start), end = new Date(b.end);
  const kg = b.body_kg || latestKg(b.user_id);
  const trips = isTripMachine(b.machine_id);
  const det = cleanDetails(b.set_details);
  const totalReps = det ? det.reduce((t, x) => t + (x.r || 0), 0) : 0;
  const id = 'S' + Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 1000);
  const r = addRow('Sets',
    [id, b.workout_id, dateOnly(start), b.user_id || '', b.machine_id, '',
     num(b.load_lb), num(b.reps), num(b.sets), start, end, num(b.rpe), num(b.met_override), kg || '',
     '', '', '', '', b.photo_url || '', b.notes || '',
     num(b.work_min), num(b.rest_min), num(b.pause_min), '', b.client_id || '',
     totalReps || '', det ? JSON.stringify(det) : '', manualKcal(b.kcal_manual)],
    {
      F: '=IFERROR(INDEX(Machines!$B:$B,MATCH(E{r},Machines!$A:$A,0)),"")',
      // active minutes = end - start, minus paused minutes
      O: '=IF(OR(J{r}="",K{r}=""),"",ROUND((K{r}-J{r})*1440-N(W{r}),2))',
      P: '=IF(M{r}<>"",M{r},IF(L{r}="",IFERROR(INDEX(Machines!$I:$I,MATCH(E{r},Machines!$A:$A,0)),""),' +
         'IFERROR(INDEX(Machines!$H:$H,MATCH(E{r},Machines!$A:$A,0))+(INDEX(Machines!$J:$J,MATCH(E{r},Machines!$A:$A,0))' +
         '-INDEX(Machines!$H:$H,MATCH(E{r},Machines!$A:$A,0)))*(L{r}-1)/9,"")))',
      Q: kcalFormula(),
      // volume = weight x total reps (or reps x sets when reps were not logged set by set); blank for sled trips (a trip is not a lift)
      R: trips ? '=""' : '=IF(G{r}="","",G{r}*IF(N(Z{r})>0,Z{r},H{r}*I{r}))',
      // comparison only: the same activity if every active minute were counted at the machine MET
      X: '=IF(OR(O{r}="",P{r}="",N{r}=""),"",ROUND(P{r}*N{r}*O{r}/60,1))'
    },
    { C: 'yyyy-mm-dd', J: 'h:mm:ss am/pm', K: 'h:mm:ss am/pm', N: '0.0', O: '0.00', P: '0.00', Q: '0.0', R: '#,##0',
      U: '0.00', V: '0.00', W: '0.00', X: '0.0', Z: '0', AA: '@', AB: '0' });
  SpreadsheetApp.flush();
  return setResult(r, kg ? '' : 'No body weight found: add a BodyLog entry so calories can be calculated');
}

// kcal: the watch's or machine's number when one was entered (column AB); otherwise, with a work/rest split,
// work minutes at the machine MET + rest minutes at REST_MET, else all active minutes at the MET.
function kcalFormula() { return '=IF(N(AB{r})>0,AB{r},IF(OR(O{r}="",P{r}="",N{r}=""),"",IF(U{r}<>"",ROUND((P{r}*U{r}+' + REST_MET + '*N(V{r}))*N{r}/60,1),ROUND(P{r}*N{r}*O{r}/60,1))))'; }
function manualKcal(x) { const v = Number(x); return x !== '' && x != null && isFinite(v) && v > 0 && v < 5000 ? Math.round(v) : ''; }

// Adds column AB (kcal_manual) to the Sets tab the first time it is needed.
function ensureManualHeader() {
  const sh = sheet('Sets');
  if (sh.getMaxColumns() < 28) sh.insertColumnsAfter(sh.getMaxColumns(), 28 - sh.getMaxColumns());
  if (sh.getRange('AB1').getValue() !== '') return;
  sh.getRange('AB1').setValue('kcal_manual');
  sh.getRange('T1').copyFormatToRange(sh, 28, 28, 1, 1);
  sh.getRange('AB1').setNote('Calories from the Apple Watch (Active) or the machine, typed on the phone. When filled in, kcal (column Q) uses it instead of the MET estimate.');
}

// The answer logSet sends back, read from Sets row r.
function setResult(r, warning) {
  const v = sheet('Sets').getRange(r, 1, 1, 24).getValues()[0];
  return { ok: true, set_id: v[0], machine_name: v[5], duration_min: v[14], met_used: v[15], kcal: v[16], volume_lb: v[17],
           kcal_whole_time: v[23], warning: warning || '' };
}

// Sets column Y holds the phone's activity id, so a repeated save can be recognised.
function ensureClientIdHeader() {
  const sh = sheet('Sets');
  if (sh.getRange('Y1').getValue() !== '') return;
  sh.getRange('Y1').setValue('client_id');
  sh.getRange('T1').copyFormatToRange(sh, 25, 25, 1, 1);
  sh.getRange('Y1').setNote('Activity id from the phone. Used only to skip a save that arrives twice. Do not edit.');
}

// set_details as sent by the phone -> a checked list, or null.
//   Sets:      [{r: reps, w: lifting seconds, x: resting seconds after the set}, ...]   (w, x missing = not timed)
//   Intervals: [{m: minutes, v: speed or watts}, ...]
function cleanDetails(text) {
  if (!text) return null;
  let a;
  try { a = typeof text === 'string' ? JSON.parse(text) : text; } catch (e) { return null; }
  if (!Array.isArray(a) || !a.length) return null;
  const ok = v => typeof v === 'number' && isFinite(v) && v >= 0;
  const out = a.slice(0, 60).map(x => {
    const o = {};
    ['r', 'w', 'x', 'm', 'v', 'l'].forEach(k => { if (x && ok(x[k])) o[k] = Math.round(x[k] * 100) / 100; });
    if (x && ok(x.e) && x.e >= 1 && x.e <= 10) o.e = Math.round(x.e);   // effort of this set, 1-10 (optional)
    return o;
  });
  return out.some(o => Object.keys(o).length) ? out : null;
}

// Adds columns Z-AA to the Sets tab the first time they are needed.
function ensureDetailHeaders() {
  const sh = sheet('Sets');
  if (sh.getMaxColumns() < 27) sh.insertColumnsAfter(sh.getMaxColumns(), 27 - sh.getMaxColumns());
  if (sh.getRange('Z1').getValue() !== '') return;
  sh.getRange('Z1:AA1').setValues([['total_reps', 'set_details']]);
  sh.getRange('T1').copyFormatToRange(sh, 26, 27, 1, 1);
  sh.getRange('Z1').setNote('Reps of all sets added up, e.g. 10 + 10 + 8 = 28. Used for volume. Blank on older rows (volume then uses reps x sets).');
  sh.getRange('AA1').setNote('Written by the app. Sets: r = reps, w = lifting seconds, x = resting seconds after the set. Intervals: m = minutes, v = speed or watts, l = level (elliptical).');
}

// Row number of the Sets row with this client_id, or 0.
function findSetRow(clientId) {
  const sh = sheet('Sets'), last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 25, last - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === clientId) return i + 2;   // newest first
  return 0;
}

// Sled push / pull and tire flip: reps are TRIPS (one length of the turf), so weight x trips is not "lb lifted".
const TRIP_MACHINES = ['M046', 'M047'];
function isTripMachine(id) {
  if (TRIP_MACHINES.indexOf(id) >= 0) return true;
  const m = findBy('Machines', 'machine_id', id);
  return !!m && /sled.*(push|pull)|tire\s*flip/i.test(String(m.name || ''));
}

/* One-time fix (run from the editor: pick fixTripVolume, click Run): clears "lb lifted" on past sled and tire flip rows,
   whose reps were counted as steps. Reps and sets stay as logged; calories are not affected. */
function fixTripVolume() {
  const sh = sheet('Sets'), last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, 5, last - 1, 1).getValues();
  let n = 0;
  ids.forEach((r, i) => {
    if (!isTripMachine(r[0])) return;
    sh.getRange(i + 2, 18).setFormula('=""');                       // R volume_lb
    const note = sh.getRange(i + 2, 20), t = String(note.getValue() || '');
    if (t.indexOf('reps were steps') < 0) note.setValue((t ? t + ' · ' : '') + 'reps were steps; volume cleared');
    n++;
  });
  Logger.log('Sled / tire flip rows fixed: ' + n);
}
function fixSledVolume() { fixTripVolume(); }   // old name, still works

// Rest between sets is counted at 1.5 MET: Compendium 07041 "Standing (fidgeting)".
// The Compendium has no rest-between-sets entry; this is the closest standing value.
const REST_MET = 1.5;

// Adds the work/rest/pause columns (U-X) to the Sets tab the first time they are needed.
function ensureSplitHeaders() {
  const sh = sheet('Sets');
  if (sh.getRange('U1').getValue() !== '') return;
  sh.getRange('U1:X1').setValues([['work_min', 'rest_min', 'pause_min', 'kcal_whole_time (calc)']]);
  sh.getRange('T1').copyFormatToRange(sh, 21, 24, 1, 1);
  sh.getRange('U1').setNote('Minutes spent doing sets (work/rest split). Blank = split not used.');
  sh.getRange('V1').setNote('Minutes resting between sets, counted at REST_MET = 1.5 (Compendium 07041, standing fidgeting).');
  sh.getRange('W1').setNote('Minutes paused (phone call, waiting). Excluded from duration and calories.');
  sh.getRange('X1').setNote('Comparison only: kcal if all active minutes were counted at the machine MET (the method without a split).');
}

// b: workout_id, end (ISO, optional)
function endWorkout(b) {
  const sh = sheet('Workouts');
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues().map(x => x[0]);
  const i = ids.indexOf(b.workout_id);
  if (i < 0) return { ok: false, error: 'workout not found' };
  sh.getRange(i + 2, 5).setValue(b.end ? new Date(b.end) : new Date());
  SpreadsheetApp.flush();
  return Object.assign({ ok: true }, workoutSummary(b.workout_id));
}

// b: workout_id, user_id. Deletes the workout row and all its activity rows (Sets).
function cancelWorkout(b) {
  if (!b.workout_id) return { ok: false, error: 'workout_id required' };
  let removed = 0;
  [['Sets', 2], ['Workouts', 1]].forEach(([name, col]) => {
    const sh = sheet(name);
    const last = sh.getLastRow();
    if (last < 2) return;
    const ids = sh.getRange(2, col, last - 1, 1).getValues();
    const users = sh.getRange(2, name === 'Sets' ? 4 : 2, last - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {          // bottom-up so row numbers stay valid
      if (ids[i][0] === b.workout_id && (!b.user_id || users[i][0] === b.user_id)) {
        sh.deleteRow(i + 2);
        if (name === 'Sets') removed++;
      }
    }
  });
  return { ok: true, removedActivities: removed };
}

/* One-time repair: run fixFormats from the editor to show minutes and kcal as numbers
   (Google had auto-formatted some of them as clock times). */
function fixFormats() {
  const sets = sheet('Sets'), n = Math.max(sets.getMaxRows() - 1, 1);
  [['N', '0.0'], ['O', '0.00'], ['P', '0.00'], ['Q', '0.0'], ['R', '#,##0'], ['U', '0.00'], ['V', '0.00'], ['W', '0.00'], ['X', '0.0']]
    .forEach(([c, f]) => sets.getRange(c + '2:' + c + (n + 1)).setNumberFormat(f));
  const w = sheet('Workouts'), m = Math.max(w.getMaxRows() - 1, 1);
  [['F', '0'], ['G', '0'], ['H', '0'], ['I', '#,##0']].forEach(([c, f]) => w.getRange(c + '2:' + c + (m + 1)).setNumberFormat(f));
  sheet('BodyLog').getRange('D2:D' + Math.max(sheet('BodyLog').getMaxRows(), 2)).setNumberFormat('0.0');
  Logger.log('Formats fixed.');
}

/* ---------------- Helpers ---------------- */

function workoutSummary(workoutId) {
  const w = findBy('Workouts', 'workout_id', workoutId);
  const sets = rows('Sets').filter(s => s.workout_id === workoutId).map(s => ({
    set_id: s.set_id, machine_id: s.machine_id, machine: s.machine_name, load_lb: s.load_lb, reps: s.reps_per_set, sets: s.sets,
    duration_min: s.duration_min, kcal: s.kcal, volume_lb: s.volume_lb, det: cleanDetails(s.set_details),
    rpe: typeof s.rpe_1_10 === 'number' ? s.rpe_1_10 : '', met_override: s.met_override
  }));
  return { workout: w, sets: sets };
}

function latestLb(userId) {
  const logs = rows('BodyLog').filter(r => r.user_id === userId && typeof r.weight_lb === 'number');
  if (!logs.length) return null;
  logs.sort((a, b) => new Date(a.date) - new Date(b.date));
  return logs[logs.length - 1].weight_lb;
}

function lastWeighIn(userId) {
  const logs = rows('BodyLog').filter(r => r.user_id === userId && typeof r.weight_lb === 'number' && r.date);
  if (!logs.length) return '';
  const d = logs.reduce((mx, r) => new Date(r.date) > mx ? new Date(r.date) : mx, new Date(0));
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

// b: set_id, rpe (1-10). Adds an effort to an activity saved without one (end-of-workout fix). Calories update by formula.
function setEffort(userId, b) {
  const rpe = Number(b.rpe);
  if (!b.set_id || !(rpe >= 1 && rpe <= 10)) return { ok: false, error: 'set_id and an effort from 1 to 10 are needed' };
  const sh = sheet('Sets'), last = sh.getLastRow();
  if (last < 2) return { ok: false, error: 'activity not found' };
  const v = sh.getRange(2, 1, last - 1, 4).getValues();
  for (let i = 0; i < v.length; i++) {
    if (v[i][0] !== b.set_id) continue;
    if (v[i][3] !== userId) return { ok: false, error: 'That activity belongs to another user.' };
    sh.getRange(i + 2, 12).setValue(Math.round(rpe));
    SpreadsheetApp.flush();
    const k = sh.getRange(i + 2, 17).getValue();
    return { ok: true, set_id: b.set_id, rpe: Math.round(rpe), kcal: k };
  }
  return { ok: false, error: 'activity not found' };
}

function latestKg(userId) {
  const lb = latestLb(userId);
  if (lb == null) return null;
  return Math.round(lb * 0.45359237 * 10) / 10;   // same as BodyLog column D, without waiting for the formula
}

function sheet(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Tab not found: ' + name);
  return sh;
}

// Reads a tab into objects. Header "duration_min (calc)" becomes key "duration_min".
// During a read-only action ROWS_MEMO keeps each tab's rows, so a tab is read from the Sheet once per request.
let ROWS_MEMO = null;
const READ_ONLY_ACTIONS = ['init', 'history', 'food', 'getGoals', 'week'];
function rows(name) {
  if (ROWS_MEMO) {
    if (!ROWS_MEMO[name]) ROWS_MEMO[name] = rowsFromSheet(name);
    return ROWS_MEMO[name].slice();
  }
  return rowsFromSheet(name);
}
function rowsFromSheet(name) {
  const v = sheet(name).getDataRange().getValues();
  const keys = v[0].map(h => String(h).split(' ')[0]);
  return v.slice(1).filter(r => r[0] !== '').map(r => {
    const o = {};
    keys.forEach((k, j) => o[k] = r[j]);
    return o;
  });
}

function findBy(name, key, value) {
  return rows(name).find(r => r[key] === value) || null;
}

function addRow(name, values, formulas, formats) {
  const sh = sheet(name);
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, values.length).setValues([values]);
  Object.keys(formulas || {}).forEach(c => sh.getRange(c + r).setFormula(formulas[c].replace(/\{r\}/g, r)));
  Object.keys(formats || {}).forEach(c => sh.getRange(c + r).setNumberFormat(formats[c]));
  return r;
}

function dateOnly(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function num(x) { return (x === undefined || x === null || x === '') ? '' : Number(x); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------------- Reports ---------------- */
// Everything the Reports screen needs for ONE user: their saved activities and weigh-ins.
// The phone does the slicing (dates, machines, grouping, comparisons), so this stays one quick read.
function history(userId) {
  const tz = Session.getScriptTimeZone();
  const day = d => (d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '');
  const iso = d => (d instanceof Date ? d.toISOString() : '');
  const n = x => (typeof x === 'number' ? Math.round(x * 100) / 100 : null);
  const sets = rows('Sets').filter(s => s.user_id === userId && s.date instanceof Date).map(s => ({
    id: s.set_id, kman: n(s.kcal_manual), d: day(s.date), t: iso(s.start_time), w: s.workout_id, m: s.machine_id,
    load: n(s.load_lb), reps: n(s.reps_per_set), sets: n(s.sets), rpe: n(s.rpe_1_10),
    min: n(s.duration_min), work: n(s.work_min), rest: n(s.rest_min), pause: n(s.pause_min),
    kcal: n(s.kcal), vol: n(s.volume_lb), tot: n(s.total_reps), det: cleanDetails(s.set_details),
    note: String(s.notes || '').split(' · ')[0]        // cardio setting, used when making a template from a day
  }));
  const weights = rows('BodyLog').filter(r => r.user_id === userId && r.date instanceof Date && typeof r.weight_lb === 'number')
    .map(r => ({ d: day(r.date), lb: r.weight_lb })).sort((a, b) => a.d < b.d ? -1 : 1);
  return { ok: true, sets: sets, weights: weights, goals: goalsFor(userId), today: day(new Date()), food: foodFor(userId, 0) };
}

/* ---------------- Repeat last workout + last-used values ---------------- */
// lastWorkout: the activities of this user's most recent workout that has any, in the order they were done.
// lastByMachine: for every machine this user has used, the values from the latest time it was used.
// The phone uses these to offer "Repeat last workout" and to pre-fill weight, reps and sets.
function recentFor(userId) {
  const tz = Session.getScriptTimeZone();
  const day = d => (d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '');
  const n = x => (typeof x === 'number' ? Math.round(x * 100) / 100 : null);
  const sets = rows('Sets')
    .filter(s => s.user_id === userId && s.machine_id && s.start_time instanceof Date)
    .sort((a, b) => a.start_time - b.start_time);
  const item = s => ({
    machine_id: s.machine_id, d: day(s.start_time),
    load: n(s.load_lb), reps: n(s.reps_per_set), sets: n(s.sets), rpe: n(s.rpe_1_10), det: cleanDetails(s.set_details),
    note: String(s.notes || '').split(' · ')[0]       // cardio setting saved first, e.g. "4 mph" or "Vigorous effort"
  });
  const lastByMachine = {};
  sets.forEach(s => { lastByMachine[s.machine_id] = item(s); });   // later rows overwrite earlier ones
  let lastWorkout = null;
  if (sets.length) {
    const wid = sets[sets.length - 1].workout_id;
    const list = sets.filter(s => s.workout_id === wid);
    lastWorkout = { workout_id: wid, d: day(list[0].start_time), items: list.map(item) };
  }
  return { lastWorkout: lastWorkout, lastByMachine: lastByMachine };
}

/* ---------------- Workout templates ---------------- */
// Templates tab: one row per template. items_json holds the activities in order:
// [{machine_id, load, reps, sets, setting, effort, min, note, segs}]. summary is a readable copy of the list (not read back).
// min = target minutes, note = short target text (e.g. "90 W, damper 4"), segs = interval pattern [{m: minutes, v: speed or watts}].
const TEMPLATE_HEADERS = ['template_id', 'user_id', 'name', 'items_json', 'summary', 'updated'];

function templatesSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Templates');
  if (!sh) {
    sh = ss.insertSheet('Templates');
    sh.getRange(1, 1, 1, TEMPLATE_HEADERS.length).setValues([TEMPLATE_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('D:D').setNumberFormat('@');   // keep the JSON as plain text
  }
  return sh;
}

function templatesFor(userId) {
  templatesSheet();
  return rows('Templates').filter(t => t.user_id === userId).map(t => {
    let items = [];
    try { items = JSON.parse(t.items_json || '[]'); } catch (e) { items = []; }
    return { template_id: t.template_id, name: String(t.name), items: items,
             updated: t.updated instanceof Date ? t.updated.toISOString() : '' };
  }).sort((a, b) => a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1);
}

// b: template_id (empty = new), name, items
function saveTemplate(b) {
  const name = String(b.name || '').trim().slice(0, 60);
  if (!name) return { ok: false, error: 'Give the template a name.' };
  const items = (Array.isArray(b.items) ? b.items : []).slice(0, 40).filter(it => it && it.machine_id).map(it => ({
    machine_id: String(it.machine_id), load: num(it.load) === '' ? null : num(it.load),
    reps: num(it.reps) === '' ? null : num(it.reps), sets: num(it.sets) === '' ? null : num(it.sets),
    setting: num(it.setting) === '' ? null : num(it.setting), effort: it.effort ? String(it.effort) : null,
    lvl: num(it.lvl) === '' || !(Number(it.lvl) > 0) ? null : Number(it.lvl),
    min: num(it.min) === '' || !(Number(it.min) > 0) ? null : Number(it.min),
    note: it.note ? String(it.note).trim().slice(0, 80) || null : null,
    segs: Array.isArray(it.segs) ? it.segs.slice(0, 60).map(x => {
      const o = { m: Number(x && x.m), v: Number(x && x.v) };
      if (x && Number(x.l) > 0) o.l = Number(x.l);
      return o;
    }).filter(x => x.m > 0 && x.v > 0) : null
  }));
  items.forEach(it => { if (it.segs && !it.segs.length) it.segs = null; });
  if (!items.length) return { ok: false, error: 'Add at least one activity.' };
  const sh = templatesSheet();
  const mine = templatesFor(b.user_id);
  if (mine.some(t => t.name.toLowerCase() === name.toLowerCase() && t.template_id !== b.template_id))
    return { ok: false, error: 'You already have a template called "' + name + '".' };
  const names = {};
  rows('Machines').forEach(m => names[m.machine_id] = m.name);
  const summary = items.map((it, i) => (i + 1) + '. ' + (names[it.machine_id] || it.machine_id) +
    (it.load || it.reps ? ' ' + (it.load ? it.load + ' lb ' : '') + (it.sets || '–') + 'x' + (it.reps || '–') : '') +
    (it.setting != null ? ' ' + it.setting : '') + (it.min ? ' ' + it.min + ' min' : '') + (it.note ? ' (' + it.note + ')' : '')).join('; ');
  const values = [name, JSON.stringify(items), summary, new Date()];
  if (b.template_id) {
    const ids = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
    const i = ids.findIndex(r => r[0] === b.template_id && r[1] === b.user_id);
    if (i < 1) return { ok: false, error: 'That template is no longer in the Sheet.' };
    sh.getRange(i + 1, 3, 1, 4).setValues([values]);
  } else {
    const id = 'T' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 1000);
    addRow('Templates', [id, b.user_id].concat(values), {}, { F: 'yyyy-mm-dd h:mm am/pm' });
    b.template_id = id;
  }
  SpreadsheetApp.flush();
  return { ok: true, template_id: b.template_id, templates: templatesFor(b.user_id) };
}

// b: template_id. Deletes only the logged-in user's own template.
function deleteTemplate(b) {
  const sh = templatesSheet();
  const ids = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
  const i = ids.findIndex(r => r[0] === b.template_id && r[1] === b.user_id);
  if (i >= 1) sh.deleteRow(i + 1);
  return { ok: true, templates: templatesFor(b.user_id) };
}

/* ---------------- Live activity + Apple Watch ---------------- */
// The running activity's timer lives on the phone AND here, as a list of taps (events), so the phone
// and the watch can both press Set / Pause / End. Kept in Script Properties (one entry per user).
// live = { aid, name, split, base:{t,phase,paused,work,rest,pause,setsDone}, events:[{id,t,c,src}] }

function liveGet(userId) { const v = PropertiesService.getScriptProperties().getProperty('live_' + userId); return v ? JSON.parse(v) : null; }
function livePut(userId, L) {
  const p = PropertiesService.getScriptProperties();
  if (L) p.setProperty('live_' + userId, JSON.stringify(L)); else p.deleteProperty('live_' + userId);
}

// Same rules as the phone's buttons. Returns seconds in each bucket up to `now` (ms).
function liveReplay(L, now) {
  const b = L.base || {};
  const st = { phase: b.phase || 'work', paused: !!b.paused, work: b.work || 0, rest: b.rest || 0, pause: b.pause || 0,
               setsDone: b.setsDone || 0, seg: b.t, ended: null };
  const ev = (L.events || []).slice().sort((x, y) => x.t - y.t || (x.id < y.id ? -1 : 1));
  const close = t => { const k = st.paused ? 'pause' : st.phase; st[k] += Math.max(0, t - st.seg) / 1000; st.seg = Math.max(st.seg, t); };
  for (const e of ev) {
    if (st.ended) break;
    if (e.c === 'set') {
      if (st.paused || !L.split) continue;
      close(e.t);
      if (st.phase === 'work') { st.setsDone++; st.phase = 'rest'; } else st.phase = 'work';
    } else if (e.c === 'pause') {
      close(e.t); st.paused = !st.paused;
    } else if (e.c === 'end') {
      const wasPaused = st.paused; close(e.t);
      if (!wasPaused && L.split && st.phase === 'work' && (st.setsDone > 0 || st.rest > 0)) st.setsDone++;
      st.ended = e.t;
    }
  }
  if (!st.ended && now) close(now);
  return st;
}

// Phone sends its copy (or {clear:true}); server merges the taps from both sides and returns them.
function liveSync(b) {
  const userId = b.user_id;
  let cur = liveGet(userId);
  if (b.clear) { if (cur && (!b.aid || cur.aid === b.aid)) livePut(userId, null); return { ok: true }; }
  const L = b.live;
  if (!L || !L.aid) return { ok: false, error: 'no activity' };
  // A slow message about an earlier activity (or a second open copy of the app) must not replace the newer one the watch is using.
  if (cur && cur.aid !== L.aid && Number((L.base || {}).t) < Number((cur.base || {}).t)) return { ok: true, old: true, events: L.events || [], now: Date.now() };
  if (!cur || cur.aid !== L.aid) cur = { aid: L.aid, name: L.name, split: !!L.split, base: L.base, events: [] };
  const have = {};
  cur.events.forEach(e => have[e.id] = true);
  (L.events || []).forEach(e => { if (e && e.id && !have[e.id]) { cur.events.push({ id: e.id, t: Number(e.t), c: e.c, src: e.src || 'phone' }); have[e.id] = true; } });
  cur.events.sort((x, y) => x.t - y.t);
  livePut(userId, cur);
  return { ok: true, events: cur.events, now: Date.now() };
}

// Makes a new watch key for this user (the old one stops working). Only a hash is stored.
function watchKey(userId) {
  const p = PropertiesService.getScriptProperties();
  const old = p.getProperty('wku_' + userId);
  if (old) p.deleteProperty('wk_' + old);
  const key = 'rl' + Utilities.getUuid().replace(/-/g, '');
  const h = sha(key).replace(/[^A-Za-z0-9]/g, '');
  p.setProperty('wk_' + h, userId);
  p.setProperty('wku_' + userId, h);
  return { ok: true, key: key };
}

function clockText(sec) { sec = Math.max(0, Math.floor(sec)); return Math.floor(sec / 60) + ':' + String(sec % 60).padStart(2, '0'); }

// Called by the Apple Watch shortcut. cmd: Set | Pause | End | Status (first word is enough).
function watchCmd(key, cmd) {
  const h = sha(String(key || '')).replace(/[^A-Za-z0-9]/g, '');
  const userId = key ? PropertiesService.getScriptProperties().getProperty('wk_' + h) : null;
  if (!userId) return 'Watch key not recognised. Make a new one in RepLog: Settings > Apple Watch.';
  const c = String(cmd || 'status').trim().toLowerCase().split(/[^a-z]/)[0];
  const map = { set: 'set', next: 'set', done: 'set', start: 'set', pause: 'pause', resume: 'pause', end: 'end', stop: 'end', status: 'status' };
  const act = map[c];
  if (!act) return 'Unknown button "' + cmd + '". Use Set, Pause, End or Status.';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const L = liveGet(userId);
    if (!L) return 'No activity running. Start one on your phone.';
    const now = Date.now();
    let st = liveReplay(L, now);
    if (st.ended) return L.name + ' has ended. Save it on your phone.';
    if (act === 'set' && !L.split) return L.name + ' has no sets. Use Pause or End.';
    if (act === 'set' && st.paused) return 'Paused. Tap Pause / Resume first.';
    if (act !== 'status') {
      L.events.push({ id: 'w' + Utilities.getUuid().slice(0, 8), t: now, c: act, src: 'watch' });
      livePut(userId, L);
      st = liveReplay(L, now);
    }
    // Answer = short lines, NEXT step first so it can be read at a glance:
    //   NEXT ▶ Start set 2  /  ✓ Set 1 done · resting  /  Shoulder Press · 3:05  /  Sent 1:47 PM
    const active = clockText(st.work + st.rest);
    const tail = L.name + ' · ' + active + '\nSent ' + Utilities.formatDate(new Date(now), Session.getScriptTimeZone(), 'h:mm a');
    const say = (next, did) => 'NEXT ' + next + '\n' + did + '\n' + tail;
    const setNo = st.setsDone + (st.phase === 'work' ? 1 : 0);
    if (st.ended) return 'NEXT 📱 Save on phone\n■ Ended' + (L.split ? ' · ' + st.setsDone + ' sets' : '') + '\n' + tail;
    if (st.paused) return say('▶ Pause = resume', (act === 'pause' ? '❚❚ Paused' : 'Paused') + (L.split ? ' · set ' + setNo : ''));
    if (!L.split) return say('■ End when done', act === 'pause' ? '▶ Resumed' : 'Recording');
    if (st.phase === 'rest') return say('▶ Start set ' + (st.setsDone + 1), act === 'set' ? '✓ Set ' + st.setsDone + ' done · resting' : 'Resting after set ' + st.setsDone);
    return say('✓ Set ' + setNo + ' done', act === 'set' ? '▶ Set ' + setNo + ' started' : act === 'pause' ? '▶ Resumed · set ' + setNo : 'Set ' + setNo + ' · lifting');
  } finally { lock.releaseLock(); }
}

/* ---------------- One-time test (run from the editor) ---------------- */
// Writes one TEST workout + set for user U001, logs the result, then you delete those rows.
// Expected: Seated Leg Press, ~6.17 min, MET ~5.17, kcal ~43.6 (if U001's latest BodyLog weight is 181 lb).
// Run this once from the editor (pick authorize, then Run) whenever Google says a permission is missing.
// Google then asks for every permission RepLog uses (the Sheet, mail, reaching Claude for 📷). It changes no data.
function authorize() {
  Logger.log('Sheet: ' + SpreadsheetApp.getActive().getName());
  const code = UrlFetchApp.fetch('https://api.anthropic.com/v1/models', { muteHttpExceptions: true }).getResponseCode();
  Logger.log('Claude reachable (answer ' + code + '). RepLog ' + VERSION + ' has all its permissions.');
}

function testAll() {
  Logger.log('Machines loaded: ' + rows('Machines').length);
  Logger.log('Latest kg for U001: ' + latestKg('U001'));
  const w = startWorkout({ user_id: 'U001', start: '2026-11-06T18:30:00', notes: 'TEST – delete me' });
  Logger.log(JSON.stringify(w));
  const s = logSet({ workout_id: w.workout_id, user_id: 'U001', machine_id: 'M001', load_lb: 140, reps: 12, sets: 3,
                     start: '2026-11-06T18:42:05', end: '2026-11-06T18:48:15', rpe: 7, notes: 'TEST – delete me' });
  Logger.log(JSON.stringify(s));
  const e = endWorkout({ workout_id: w.workout_id, end: '2026-11-06T19:00:00' });
  Logger.log(JSON.stringify(e));
}

/* ---------------- Food log ---------------- */
// FoodLog tab: one row per thing eaten or drunk. Made automatically the first time it is used.
// time is kept as text ("10:00 AM") so Sheets never turns it into a clock value.
const FOOD_HEADERS = ['food_id', 'user_id', 'date', 'time', 'meal', 'food', 'amount', 'kcal', 'protein_g', 'how', 'notes', 'created', 'fiber_g', 'sugar_g', 'added_sugar_g'];
const MEALS = ['Breakfast', 'Lunch', 'Dinner', 'Snack', 'Drink'];

function foodSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('FoodLog');
  if (!sh) {
    sh = ss.insertSheet('FoodLog');
    sh.getRange(1, 1, 1, FOOD_HEADERS.length).setValues([FOOD_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('C:C').setNumberFormat('yyyy-mm-dd');
    sh.getRange('D:D').setNumberFormat('@');
    sh.getRange('H:H').setNumberFormat('0');
    sh.getRange('I:I').setNumberFormat('0.0');
    sh.getRange('L:L').setNumberFormat('yyyy-mm-dd h:mm am/pm');
    sh.getRange('M:O').setNumberFormat('0.0');
  } else if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, FOOD_HEADERS.length).setValues([FOOD_HEADERS]).setFontWeight('bold');   // an empty FoodLog tab made by hand
  } else if (sh.getLastColumn() < FOOD_HEADERS.length) {
    // Fiber (M, 2026-12-21b) and sugar (N, O, 2026-12-29a) columns added to a FoodLog tab made by an older version.
    // Only the missing headers are written; existing rows keep their values.
    const from = Math.max(sh.getLastColumn(), 12) + 1, more = FOOD_HEADERS.slice(from - 1);
    if (sh.getMaxColumns() < FOOD_HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), FOOD_HEADERS.length - sh.getMaxColumns());
    sh.getRange(1, from, 1, more.length).setValues([more]).setFontWeight('bold');
    sh.getRange(2, from, sh.getMaxRows() - 1, more.length).setNumberFormat('0.0');
  }
  return sh;
}

// "10:00 AM", "10am", "22:15", or a clock value Sheets made -> "10:00 AM" ('' if none)
function foodTime(t) {
  if (t instanceof Date) return Utilities.formatDate(t, Session.getScriptTimeZone(), 'h:mm a');
  const m = String(t || '').trim().toLowerCase().match(/^(\d{1,2})(?:[:.](\d{2}))?\s*(am|pm|a\.m\.|p\.m\.)?$/);
  if (!m) return String(t || '').trim().slice(0, 12);
  let h = Number(m[1]), mi = Number(m[2] || 0), ap = m[3] ? m[3][0] : null;
  if (h > 23 || mi > 59) return '';
  if (!ap) { ap = h >= 12 ? 'p' : 'a'; if (h > 12) h -= 12; if (h === 0) h = 12; }
  else if (h === 0) h = 12; else if (h > 12) return '';
  return h + ':' + String(mi).padStart(2, '0') + ' ' + (ap === 'p' ? 'PM' : 'AM');
}
// minutes after midnight, for sorting a day's rows
function foodMinutes(t) {
  const m = String(t || '').match(/^(\d{1,2}):(\d{2}) (AM|PM)$/);
  if (!m) return 24 * 60;
  return (Number(m[1]) % 12 + (m[3] === 'PM' ? 12 : 0)) * 60 + Number(m[2]);
}
// yyyy-mm-dd, m/d/yyyy, or a Date -> a Date at noon (so time zones never move the day); null if not a date
function foodDate(d) {
  if (d instanceof Date) return isNaN(d) ? null : new Date(d.getFullYear(), d.getMonth(), d.getDate(), 12);
  const s = String(d || '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (m) return new Date(Number(m[3]) < 100 ? 2000 + Number(m[3]) : Number(m[3]), Number(m[1]) - 1, Number(m[2]), 12);
  const t = new Date(s);
  return isNaN(t) ? null : new Date(t.getFullYear(), t.getMonth(), t.getDate(), 12);
}
function foodMeal(m) {
  const s = String(m || '').trim().toLowerCase();
  return MEALS.find(x => x.toLowerCase() === s) || (s ? s.charAt(0).toUpperCase() + s.slice(1, 20) : 'Snack');
}

// This user's food rows, newest day first. days = 0: all of them.
function foodFor(userId, days) {
  foodSheet();
  const tz = Session.getScriptTimeZone();
  const from = days ? Utilities.formatDate(new Date(Date.now() - (days - 1) * 86400000), tz, 'yyyy-MM-dd') : '';
  return rows('FoodLog').filter(r => r.user_id === userId && r.date instanceof Date).map(r => ({
    id: r.food_id, d: Utilities.formatDate(r.date, tz, 'yyyy-MM-dd'), time: foodTime(r.time), meal: String(r.meal || ''),
    food: String(r.food || ''), amount: String(r.amount || ''), kcal: typeof r.kcal === 'number' ? r.kcal : null,
    p: typeof r.protein_g === 'number' ? r.protein_g : null, fb: typeof r.fiber_g === 'number' ? r.fiber_g : null,
    su: typeof r.sugar_g === 'number' ? r.sugar_g : null, as: typeof r.added_sugar_g === 'number' ? r.added_sugar_g : null,
    how: String(r.how || ''), notes: String(r.notes || '')
  })).filter(r => r.d >= from).sort((a, b) => a.d !== b.d ? (a.d < b.d ? 1 : -1) : foodMinutes(a.time) - foodMinutes(b.time));
}
// Workout calories per day from the Sets tab: { 'yyyy-mm-dd': kcal }. days = 0: all.
function burnFor(userId, days) {
  const tz = Session.getScriptTimeZone();
  const from = days ? Utilities.formatDate(new Date(Date.now() - (days - 1) * 86400000), tz, 'yyyy-MM-dd') : '';
  const out = {};
  rows('Sets').forEach(s => {
    if (s.user_id !== userId || !(s.date instanceof Date) || typeof s.kcal !== 'number') return;
    const d = Utilities.formatDate(s.date, tz, 'yyyy-MM-dd');
    if (d >= from) out[d] = Math.round(((out[d] || 0) + s.kcal) * 10) / 10;
  });
  return out;
}
function sum1(list, k) { return Math.round(list.reduce((t, r) => t + (r[k] || 0), 0) * 10) / 10; }
function foodToday(userId) {
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const list = foodFor(userId, 1).filter(r => r.d === today);
  return { kcal: Math.round(list.reduce((t, r) => t + (r.kcal || 0), 0)), protein: Math.round(list.reduce((t, r) => t + (r.p || 0), 0)),
           fiber: sum1(list, 'fb'), sugar: sum1(list, 'su'), added: sum1(list, 'as') };
}

// Fiber, total sugar and added sugar (FoodLog columns M, N, O), all optional grams.
const FOOD_EXTRAS = [
  { keys: ['fb', 'fiber_g', 'fiber'], name: 'Fiber', max: 150 },
  { keys: ['su', 'sugar_g', 'sugar'], name: 'Total sugar', max: 500 },
  { keys: ['as', 'added_sugar_g', 'added_sugar'], name: 'Added sugar', max: 500 }
];
// [fiber, total sugar, added sugar] from b: each a number (one decimal), '' (blank) or undefined (not sent); or an error message
function foodExtras(b) {
  const res = [];
  for (const x of FOOD_EXTRAS) {
    const k = x.keys.find(q => b[q] !== undefined && b[q] !== null);
    if (k === undefined) { res.push(undefined); continue; }
    if (b[k] === '') { res.push(''); continue; }
    const v = Number(String(b[k]).replace(/^~\s*|\s*g$/gi, '').trim() || NaN);
    if (isNaN(v) || v < 0 || v > x.max) return x.name + ' should be 0 to ' + x.max + ' g.';
    res.push(Math.round(v * 10) / 10);
  }
  return sugarError(res[1], res[2]) || res;
}
// Added sugar is part of the total, so it can never be more.
function sugarError(total, added) {
  return typeof total === 'number' && typeof added === 'number' && added > total ? 'Added sugar (' + added + ' g) can\'t be more than total sugar (' + total + ' g).' : '';
}
// what is saved in M:O now, with the values that were sent put over it; or an error message
function mergeExtras(saved, sent) {
  const m = sent.map((v, i) => v === undefined ? saved[i] : v);
  return sugarError(m[1], m[2]) || m;
}
// Columns C to K in the Sheet's order, then [fiber, total sugar, added sugar] as the 10th item; or an error message
function foodRow(b) {
  const d = foodDate(b.d);
  if (!d) return 'Enter a date.';
  const food = String(b.food || '').trim().slice(0, 120);
  if (!food) return 'Enter what you ate or drank.';
  const kcal = num(b.kcal), p = num(b.p);
  if (kcal === '' || isNaN(kcal) || kcal < 0 || kcal > 5000) return 'Enter the calories (0 to 5,000).';
  if (p !== '' && (isNaN(p) || p < 0 || p > 400)) return 'Protein should be 0 to 400 g.';
  const extras = foodExtras(b);
  if (typeof extras === 'string') return extras;
  // a leading = + - @ would make Sheets read the text as a formula
  const txt = (x, n) => String(x || '').trim().slice(0, n).replace(/^[=+\-@]/, "'$&");
  return [d, foodTime(b.time), foodMeal(b.meal), txt(food, 120), txt(b.amount, 80), Math.round(kcal), p === '' ? '' : Math.round(p * 10) / 10,
          txt(b.how, 40), txt(b.notes, 200), extras];
}
function newFoodId() { return 'F' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMddHHmmss') + '-' + Math.floor(Math.random() * 100000); }

// b: id (empty = new), d, time, meal, food, amount, kcal, p, fb, su, as, how, notes. fb, su or as not sent: an edit keeps the saved value.
function saveFood(b) {
  const v = foodRow(b);
  if (typeof v === 'string') return { ok: false, error: v };
  const sh = foodSheet();
  if (b.id) {
    const ids = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
    const i = ids.findIndex(r => r[0] === b.id && r[1] === b.user_id);
    if (i < 1) return { ok: false, error: 'That entry is no longer in the Sheet.' };
    const ex = mergeExtras(sh.getRange(i + 1, 13, 1, 3).getValues()[0], v[9]);
    if (typeof ex === 'string') return { ok: false, error: ex };
    sh.getRange(i + 1, 3, 1, 9).setValues([v.slice(0, 9)]);
    sh.getRange(i + 1, 13, 1, 3).setValues([ex]);
  } else {
    addRow('FoodLog', [newFoodId(), b.user_id].concat(v.slice(0, 9)).concat([new Date()], v[9].map(x => x === undefined ? '' : x)), {}, { C: 'yyyy-mm-dd', L: 'yyyy-mm-dd h:mm am/pm' });
  }
  SpreadsheetApp.flush();
  return { ok: true, food: foodFor(b.user_id, 14) };
}

function deleteFood(b) {
  const sh = foodSheet(), last = sh.getLastRow();
  if (last < 2) return { ok: false, error: 'That entry is no longer in the Sheet.' };
  const ids = sh.getRange(2, 1, last - 1, 2).getValues();
  const i = ids.findIndex(r => r[0] === b.id && r[1] === b.user_id);
  if (i < 0) return { ok: false, error: 'That entry is no longer in the Sheet.' };
  sh.deleteRow(i + 2);
  return { ok: true, food: foodFor(b.user_id, 14) };
}

// b.rows: [{d, time, meal, food, amount, kcal, p, fb, su, as, how, notes}], up to 500 at a time (paste from Claude, or the one-time import).
// A row with the same date, time, food and kcal as one already saved is skipped, so pasting twice adds nothing.
function importFood(b) {
  const list = Array.isArray(b.rows) ? b.rows.slice(0, 500) : [];
  if (!list.length) return { ok: false, error: 'Nothing to add.' };
  foodSheet();
  const key = (d, t, f, k) => [d, t, String(f).trim().toLowerCase(), Math.round(Number(k))].join('|');
  const seen = {};
  foodFor(b.user_id, 0).forEach(r => { seen[key(r.d, r.time, r.food, r.kcal)] = true; });
  const tz = Session.getScriptTimeZone(), add = [], bad = [];
  let skipped = 0;
  list.forEach((r, i) => {
    const v = foodRow(r);
    if (typeof v === 'string') { bad.push('Row ' + (i + 1) + ': ' + v); return; }
    const k = key(Utilities.formatDate(v[0], tz, 'yyyy-MM-dd'), v[1], String(v[3]).replace(/^'/, ''), v[5]);
    if (seen[k]) { skipped++; return; }
    seen[k] = true;
    add.push([newFoodId() + i, b.user_id].concat(v.slice(0, 9)).concat([new Date()], v[9].map(x => x === undefined ? '' : x)));
  });
  if (add.length) {
    const sh = sheet('FoodLog'), r0 = sh.getLastRow() + 1;
    sh.getRange(r0, 4, add.length, 1).setNumberFormat('@');
    sh.getRange(r0, 1, add.length, add[0].length).setValues(add);
    sh.getRange(r0, 3, add.length, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(r0, 12, add.length, 1).setNumberFormat('yyyy-mm-dd h:mm am/pm');
    SpreadsheetApp.flush();
  }
  return { ok: true, added: add.length, skipped: skipped, errors: bad.slice(0, 10), food: foodFor(b.user_id, 14) };
}

/* ---------------- Claude food key ---------------- */
// A key made in Settings lets Claude add, fix or delete THIS user's food entries, and nothing else.
// Only a hash of the key is stored (Script Properties). Making a new key stops the old one.
function claudeKey(userId) {
  const p = PropertiesService.getScriptProperties();
  const old = p.getProperty('cku_' + userId);
  if (old) p.deleteProperty('ck_' + old);
  const key = 'rlc' + Utilities.getUuid().replace(/-/g, '');
  const h = sha(key).replace(/[^A-Za-z0-9]/g, '');
  p.setProperty('ck_' + h, userId);
  p.setProperty('cku_' + userId, h);
  return { ok: true, key: key };
}

// b: key, op = 'add' (rows) | 'list' (days, default 7) | 'update' (row with id) | 'delete' (id) | 'fiber' (items: [{id, fb}])
//    | 'sugar' (items: [{id, su, as}]: total and added sugar)
function claudeFood(b) {
  const h = sha(String(b.key || '')).replace(/[^A-Za-z0-9]/g, '');
  const userId = b.key ? PropertiesService.getScriptProperties().getProperty('ck_' + h) : null;
  if (!userId) return { ok: false, error: 'Claude food key not recognised. Make a new one in RepLog: Settings > Claude food key.' };
  const op = String(b.op || 'add');
  if (op === 'list') return { ok: true, food: foodFor(userId, Math.min(Number(b.days) || 7, 60)), today: foodToday(userId) };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let r;
    if (op === 'add') r = importFood({ user_id: userId, rows: b.rows });
    else if (op === 'update') r = saveFood(Object.assign({}, b.row || {}, { user_id: userId, id: String((b.row || {}).id || '') || 'none' }));
    else if (op === 'delete') r = deleteFood({ user_id: userId, id: b.id });
    else if (op === 'fiber' || op === 'sugar') r = setExtras(userId, b.items);
    else if (op === 'myfoods') r = myFoods(userId, b);
    else return { ok: false, error: 'Unknown op. Use add, list, update, delete, fiber, sugar or myfoods.' };
    if (r.ok) { delete r.food; r.today = foodToday(userId); }
    return r;
  } finally { lock.releaseLock(); }
}

// Sets only fiber / sugar (columns M to O) of saved rows: items [{id, fb, su, as}], up to 500; a value not sent stays as it is.
// Used to fill in older entries.
function setExtras(userId, items) {
  const list = Array.isArray(items) ? items.slice(0, 500) : [];
  if (!list.length) return { ok: false, error: 'Nothing to change.' };
  const sh = foodSheet(), last = sh.getLastRow();
  if (last < 2) return { ok: false, error: 'No food entries yet.' };
  const ids = sh.getRange(2, 1, last - 1, 2).getValues(), cols = sh.getRange(2, 13, last - 1, 3).getValues();
  const at = {}; ids.forEach((r, i) => { if (r[1] === userId) at[r[0]] = i; });
  let changed = 0; const missing = [];
  list.forEach(x => {
    const i = at[String(x && x.id)];
    if (i === undefined) { missing.push(String(x && x.id)); return; }
    const sent = foodExtras(x);
    const m = typeof sent === 'string' ? sent : sent.every(v => v === undefined) ? 'nothing to set' : mergeExtras(cols[i], sent);
    if (typeof m === 'string') { missing.push(x.id + ' (' + m + ')'); return; }
    cols[i] = m; changed++;
  });
  if (changed) { sh.getRange(2, 13, last - 1, 3).setValues(cols); SpreadsheetApp.flush(); }
  return { ok: true, changed: changed, missing: missing.slice(0, 20) };
}

/* ---------------- Edit a saved activity ---------------- */
// Sets columns (1-based): G 7 load, H 8 reps, I 9 sets, J 10 start, K 11 end, L 12 rpe, M 13 met_override, O 15 duration,
// Q 17 kcal, R 18 volume, T 20 notes, U 21 work_min, V 22 rest_min, W 23 pause_min, Z 26 total_reps, AA 27 set_details, AB 28 kcal_manual
function setRowOf(userId, setId) {
  const sh = sheet('Sets'), last = sh.getLastRow();
  if (!setId || last < 2) return { error: 'That activity is no longer in the Sheet.' };
  const v = sh.getRange(2, 1, last - 1, 4).getValues();
  for (let i = v.length - 1; i >= 0; i--) {
    if (v[i][0] !== setId) continue;
    if (v[i][3] !== userId) return { error: 'That activity belongs to another user.' };
    return { row: i + 2, sh: sh };
  }
  return { error: 'That activity is no longer in the Sheet.' };
}

// b: set_id. Everything the edit screen needs for one activity.
function getActivity(userId, b) {
  const f = setRowOf(userId, b.set_id);
  if (f.error) return { ok: false, error: f.error };
  const cols = Math.min(28, f.sh.getMaxColumns());
  const v = f.sh.getRange(f.row, 1, 1, cols).getValues()[0];
  const tz = Session.getScriptTimeZone(), nn = x => (typeof x === 'number' ? Math.round(x * 100) / 100 : null);
  return { ok: true, activity: {
    set_id: v[0], workout_id: v[1], d: v[2] instanceof Date ? Utilities.formatDate(v[2], tz, 'yyyy-MM-dd') : '', machine_id: v[4],
    load: nn(v[6]), reps: nn(v[7]), sets: nn(v[8]), start: v[9] instanceof Date ? v[9].toISOString() : '', end: v[10] instanceof Date ? v[10].toISOString() : '',
    rpe: nn(v[11]), met_override: nn(v[12]), min: nn(v[14]), kcal: nn(v[16]), vol: nn(v[17]), notes: String(v[19] || ''),
    work: nn(v[20]), rest: nn(v[21]), pause: nn(v[22]), det: cleanDetails(v[26]), kcal_manual: cols >= 28 ? nn(v[27]) : null
  } };
}

// b: set_id + any of load_lb, reps, sets, set_details, min (active minutes), rpe, met_override, notes, kcal_manual.
// kcal and volume are Sheet formulas, so they follow the new values.
function editActivity(userId, b) {
  ensureDetailHeaders();
  ensureManualHeader();
  const f = setRowOf(userId, b.set_id);
  if (f.error) return { ok: false, error: f.error };
  const sh = f.sh, r = f.row, has = k => b[k] !== undefined && b[k] !== null;
  if (has('load_lb')) sh.getRange(r, 7).setValue(num(b.load_lb));
  if (has('reps')) sh.getRange(r, 8).setValue(num(b.reps));
  if (has('sets')) sh.getRange(r, 9).setValue(num(b.sets));
  if (has('set_details')) {
    const det = cleanDetails(b.set_details);
    const tot = det ? det.reduce((t, x) => t + (x.r || 0), 0) : 0;
    sh.getRange(r, 27).setValue(det ? JSON.stringify(det) : '');
    sh.getRange(r, 26).setValue(tot || '');
  }
  if (has('min')) {
    const min = Number(b.min);
    if (!(min > 0 && min < 600)) return { ok: false, error: 'Active minutes should be more than 0.' };
    const v = sh.getRange(r, 10, 1, 14).getValues()[0];          // J..W
    const start = v[0], oldMin = Number(v[5]) || 0, pause = Number(v[13]) || 0, work = v[11], rest = v[12];
    if (!(start instanceof Date)) return { ok: false, error: 'This activity has no start time, so its minutes cannot be changed.' };
    sh.getRange(r, 11).setValue(new Date(start.getTime() + (min + pause) * 60000));
    if (typeof work === 'number' && oldMin > 0) {                  // keep the lifting / resting split in the same proportion
      const k = min / oldMin;
      sh.getRange(r, 21).setValue(Math.round(work * k * 100) / 100);
      if (typeof rest === 'number') sh.getRange(r, 22).setValue(Math.round(rest * k * 100) / 100);
    }
  }
  if (has('rpe')) { const e = Number(b.rpe); sh.getRange(r, 12).setValue(b.rpe !== '' && e >= 1 && e <= 10 ? Math.round(e) : ''); }
  if (has('met_override')) { const m = Number(b.met_override); sh.getRange(r, 13).setValue(b.met_override !== '' && m > 0 && m < 25 ? Math.round(m * 100) / 100 : ''); }
  if (has('notes')) sh.getRange(r, 20).setValue(String(b.notes).slice(0, 300).replace(/^[=+\-@]/, "'$&"));
  if (has('kcal_manual')) sh.getRange(r, 28).setValue(manualKcal(b.kcal_manual));
  sh.getRange(r, 17).setFormula(kcalFormula().replace(/\{r\}/g, r));   // older rows get the formula that knows column AB
  SpreadsheetApp.flush();
  return setResult(r, '');
}

/* ---------------- 📷 Food photo (Claude API, the user's own key) ---------------- */
// The phone sends a small JPEG; this script sends it to Claude with the user's API key and returns the estimate.
// Nothing is saved until the user taps Add on the phone. The key and the balance count stay in Script Properties.
// Anthropic has no endpoint for the prepaid balance, so RepLog counts: balance entered by the user minus the cost of each photo.
const PHOTO_MODEL = 'claude-opus-5-5';
const PHOTO_PRICE = { input: 4 / 1e6, output: 20 / 1e6 };   // $ per token for Claude Opus 5.5 ($4 / $20 per million)

function photoState(userId) {
  const v = PropertiesService.getScriptProperties().getProperty('pb_' + userId);
  return v ? JSON.parse(v) : { credit: null, spent: 0, n: 0, since: '', nocredit: false };
}
function photoSave(userId, st) { PropertiesService.getScriptProperties().setProperty('pb_' + userId, JSON.stringify(st)); }
// Who may use the 📷 photo, and whose key pays: the admin always (own key); others only when the admin turns them on.
const PHOTO_ADMIN = 'U001';
function photoAccessOf(userId) {
  if (userId === PHOTO_ADMIN) return 'own';
  const a = PropertiesService.getScriptProperties().getProperty('pa_' + userId);
  return a === 'own' || a === 'admin' ? a : 'off';
}
function photoBiller(userId) { return photoAccessOf(userId) === 'admin' ? PHOTO_ADMIN : userId; }
function noPhoto() { return { ok: false, code: 'no_photo', error: 'Food photo is not turned on for you. Ask the RepLog admin.' }; }
// access: off | own (own key) | admin (uses the admin's key: shared, no key or balance settings for this user)
function photoStatus(userId) {
  const access = photoAccessOf(userId), base = { access: access, admin: userId === PHOTO_ADMIN };
  if (access === 'off') return Object.assign(base, { key: false });
  const bill = photoBiller(userId);
  const key = PropertiesService.getScriptProperties().getProperty('pk_' + bill) || '';
  const st = photoState(bill);
  return { access: access, admin: userId === PHOTO_ADMIN, shared: bill !== userId, key: !!key, last4: key && bill === userId ? key.slice(-4) : '', myFoods: myFoodsText(userId), credit: st.credit, spent: Math.round(st.spent * 10000) / 10000, n: st.n, since: st.since, nocredit: !!st.nocredit };
}

// b: key (save), removeKey, credit (balance now in $: restarts the count). No fields: just the status.
function photoSetup(userId, b) {
  const access = photoAccessOf(userId);
  if (access === 'off') return noPhoto();
  if (access === 'admin' && (b.key || b.removeKey || (b.credit !== undefined && b.credit !== null && b.credit !== '')))
    return { ok: false, error: 'You use the admin\'s key, so the key and balance are set by the admin.' };
  const p = PropertiesService.getScriptProperties();
  if (b.removeKey) p.deleteProperty('pk_' + userId);
  if (b.key) {
    const k = String(b.key).trim();
    if (!/^sk-ant-[A-Za-z0-9_\-]{20,}$/.test(k)) return { ok: false, error: 'That does not look like a Claude API key (it starts with sk-ant-).' };
    p.setProperty('pk_' + userId, k);
    const st = photoState(userId); st.nocredit = false; photoSave(userId, st);
  }
  if (b.credit !== undefined && b.credit !== null && b.credit !== '') {
    const c = Number(b.credit);
    if (!(c >= 0 && c <= 1000)) return { ok: false, error: 'Enter the balance in dollars, e.g. 5.00' };
    photoSave(userId, { credit: Math.round(c * 100) / 100, spent: 0, n: 0, since: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), nocredit: c <= 0 });
  }
  return { ok: true, photo: photoStatus(userId) };
}

// Admin only. b.user_id_set + b.access ('off' | 'own' | 'admin'): change one user. Always answers with the list.
function photoAccessAdmin(userId, b) {
  if (userId !== PHOTO_ADMIN) return { ok: false, error: 'Only the RepLog admin can change Food photo access.' };
  const p = PropertiesService.getScriptProperties();
  const users = rows('Users').filter(u => u.user_id && u.user_id !== PHOTO_ADMIN);
  if (b.user_id_set) {
    if (!users.some(u => u.user_id === b.user_id_set)) return { ok: false, error: 'User not found.' };
    if (['off', 'own', 'admin'].indexOf(b.access) < 0) return { ok: false, error: 'Pick off, their own key, or your key.' };
    if (b.access === 'off') p.deleteProperty('pa_' + b.user_id_set); else p.setProperty('pa_' + b.user_id_set, b.access);
  }
  return { ok: true, users: users.map(u => ({ user_id: u.user_id, name: String(u.full_name || u.username || u.user_id), access: photoAccessOf(u.user_id) })) };
}

// My foods: the user's own foods with label values, one per line, sent with every photo. b.text: save (empty clears); no text: read.
function myFoodsText(userId) { return PropertiesService.getScriptProperties().getProperty('mf_' + userId) || ''; }
function myFoods(userId, b) {
  if (b.text !== undefined && b.text !== null) {
    const t = String(b.text).split(/\r?\n/).map(x => x.trim().slice(0, 200)).filter(Boolean).slice(0, 60).join('\n');
    if (t.length > 6000) return { ok: false, error: 'My foods is too long. Keep it under about 60 short lines.' };
    const p = PropertiesService.getScriptProperties();
    if (t) p.setProperty('mf_' + userId, t); else p.deleteProperty('mf_' + userId);
  }
  return { ok: true, text: myFoodsText(userId) };
}

const PHOTO_SYSTEM = [
  'You estimate calories, protein, fiber and sugar from a photo of food or drink for a food log.',
  'List each clearly different food or drink as its own item (for example rice, curry, beans and yogurt on one plate are four items). A mixed salad can be one item, with its dressing as a separate item.',
  'meal: one of Breakfast, Lunch, Dinner, Snack, Drink. Use the time given: Breakfast before about 10:30 AM, Lunch until about 3 PM, Snack from 3 to 5 PM, Dinner after that; Drink for a drink on its own.',
  'food: a short name. amount: a household measure, for example "1/2 cup", "2 slices", "1 tbsp", "~150 g".',
  'kcal: a whole number for the amount shown. protein_g, fiber_g (dietary fiber), sugar_g (total sugar) and added_sugar_g: grams, at most one decimal.',
  'added_sugar_g is the part of sugar_g that was added (table sugar, honey, syrup, sweetened sauces, jelly, desserts, soft drinks). Sugar that is naturally in whole fruit, vegetables, plain milk and plain yogurt is not added. It is never more than sugar_g.',
  'Estimate portions from plate size, utensils and hands. Assume level teaspoons and tablespoons unless told heaped. Assume typical home cooking oil unless the food looks fried.',
  'Meat, fish and poultry are the easiest to overestimate. Count the pieces, judge the size of each, leave out bone, skin that was not eaten and gravy, and estimate low rather than high. A 2-inch bone-in piece of chicken in a Kerala curry has only about 0.75 oz (21 g) of cooked meat, about 40 kcal. In notes give the piece count and the cooked meat weight you used.',
  'If the user gives sizes, they are exact: use them instead of what the photo suggests.',
  'If a nutrition label is visible, use it and say so in notes.',
  'The user may add a note (portion, what it is, what was not eaten). The note overrides what the photo suggests.',
  'biggest_guess: the one item whose size or recipe you are least sure of and that could change the calories most (usually the meat), with what you assumed, for example "Chicken curry: 2 small bone-in pieces, about 1.5 oz of meat, 80 kcal". Empty if there are no items.',
  'question: when a size is unclear and could change the total by more than about 50 kcal, one short question the user can answer in inches, pieces, tablespoons, cups or ladles. Otherwise empty. Still give your best estimate, and do not ask again about something the user already answered.',
  'assumptions: one or two short sentences on what you assumed that most changes the calories. If there is no food or drink in the photo, return no items and say so in assumptions.',
  'source: "my food" when you used one of the user\'s own foods listed below, "label" when you used a visible nutrition label, otherwise "photo".',
  'The user may then correct you (what the food is, how much, what was not eaten, or numbers they changed). Each correction overrides the photo and your earlier answer: give the whole revised list again, every item, not only the changed ones.'
].join('\n');
// The user's own foods go after the fixed instructions (so those stay the same from photo to photo).
function photoSystem(userId) {
  const mf = myFoodsText(userId);
  return PHOTO_SYSTEM + (mf ? '\n\nThe user\'s own foods, with label values. When the photo or a correction matches one, use its numbers scaled to the amount eaten (estimate any value a line does not give, such as sugar):\n' + mf : '');
}

const PHOTO_SCHEMA = {
  type: 'object',
  properties: {
    items: { type: 'array', items: { type: 'object', properties: {
      meal: { type: 'string', enum: MEALS }, food: { type: 'string' }, amount: { type: 'string' },
      kcal: { type: 'integer' }, protein_g: { type: 'number' }, fiber_g: { type: 'number' },
      sugar_g: { type: 'number' }, added_sugar_g: { type: 'number' }, notes: { type: 'string' },
      source: { type: 'string', enum: ['photo', 'my food', 'label'] }
    }, required: ['meal', 'food', 'amount', 'kcal', 'protein_g', 'fiber_g', 'sugar_g', 'added_sugar_g', 'notes', 'source'], additionalProperties: false } },
    biggest_guess: { type: 'string' }, question: { type: 'string' }, assumptions: { type: 'string' }
  },
  required: ['items', 'biggest_guess', 'question', 'assumptions'],
  additionalProperties: false
};

// b: image (base64 JPEG), media_type, sizes (portion sizes from the user), note, d (yyyy-mm-dd), time ("h:mm AM"),
//    history: earlier turns of this photo [{a: Claude's answer as JSON text, fix: the user's correction}], oldest first
function foodPhoto(userId, b) {
  if (photoAccessOf(userId) === 'off') return noPhoto();
  const bill = photoBiller(userId);
  const key = PropertiesService.getScriptProperties().getProperty('pk_' + bill);
  if (!key) return { ok: false, error: bill === userId ? 'Add your Claude API key first: Settings › Food photo.' : 'The admin\'s Claude key is not set up yet.' };
  const img = String(b.image || '');
  if (!img || img.length > 5000000) return { ok: false, error: 'Send a photo (under about 3 MB).' };
  const mt = ['image/jpeg', 'image/png', 'image/webp'].indexOf(b.media_type) >= 0 ? b.media_type : 'image/jpeg';
  const text = 'Date ' + String(b.d || '').slice(0, 10) + ', time ' + String(b.time || 'not given').slice(0, 10) + '.' +
    (b.sizes ? '\nSizes from me (exact): ' + String(b.sizes).slice(0, 300) : '') +
    (b.note ? '\nNote from me: ' + String(b.note).slice(0, 300) : '') + '\nEstimate what is in this photo.';
  // A correction: the photo and first question again, then each earlier answer and the user's correction to it.
  // The photo turn is marked for caching, so a follow-up costs less than a new photo.
  const hist = Array.isArray(b.history) ? b.history.slice(-8) : [];
  const msgs = [{ role: 'user', content: [
    { type: 'image', source: { type: 'base64', media_type: mt, data: img } },
    { type: 'text', text: text, cache_control: { type: 'ephemeral' } }
  ] }];
  hist.forEach(h => {
    msgs.push({ role: 'assistant', content: [{ type: 'text', text: String(h.a || '').slice(0, 8000) }] });
    msgs.push({ role: 'user', content: [{ type: 'text', text: 'Correction: ' + String(h.fix || '').slice(0, 600) }] });
  });
  const body = {
    model: PHOTO_MODEL,
    max_tokens: 8000,
    fallbacks: 'default',                         // if a safety check declines, Anthropic retries on another model in the same call
    system: photoSystem(userId),
    output_config: { effort: 'medium', format: { type: 'json_schema', schema: PHOTO_SCHEMA } },
    messages: msgs
  };
  let res;
  try {
    res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify(body),
      headers: { 'x-api-key': key, 'anthropic-version': '2026-10-21', 'anthropic-beta': 'server-side-fallback-2026-07-01' }
    });
  } catch (e) {
    if (/permission|authoriz|external_request/i.test(String(e))) return { ok: false, error: 'RepLog needs Google\'s OK to reach Claude (once). In the Sheet: Extensions › Apps Script › pick authorize › Run › Allow. Then try again.' };
    throw e;
  }
  const code = res.getResponseCode();
  let o = null;
  try { o = JSON.parse(res.getContentText()); } catch (e) { o = null; }
  if (code !== 200 || !o) return photoError(userId, code, o);
  const u = o.usage || {};
  const cost = ((u.input_tokens || 0) + 1.25 * (u.cache_creation_input_tokens || 0) + 0.1 * (u.cache_read_input_tokens || 0)) * PHOTO_PRICE.input +
               (u.output_tokens || 0) * PHOTO_PRICE.output;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let st;
  try { st = photoState(bill); st.spent = (st.spent || 0) + cost; st.n = (st.n || 0) + 1; st.nocredit = false; photoSave(bill, st); }
  finally { lock.releaseLock(); }
  if (o.stop_reason === 'refusal') return { ok: false, error: 'Claude could not estimate this photo. Try another photo, or add the food by hand.', photo: photoStatus(userId) };
  if (o.stop_reason === 'max_tokens') return { ok: false, error: 'Claude ran out of room on this photo. Try again, or crop the photo.', photo: photoStatus(userId) };
  const t = (o.content || []).filter(c => c.type === 'text').map(c => c.text).join('');
  let out;
  try { out = JSON.parse(t); } catch (e) { return { ok: false, error: 'Claude\'s answer could not be read. Try again.', photo: photoStatus(userId) }; }
  const gr = (v, max) => Math.max(0, Math.min(max, Math.round((Number(v) || 0) * 10) / 10));
  const items = (out.items || []).slice(0, 20).map(x => ({
    meal: MEALS.indexOf(x.meal) >= 0 ? x.meal : foodMeal(x.meal), food: String(x.food || '').slice(0, 120), amount: String(x.amount || '').slice(0, 80),
    kcal: Math.max(0, Math.min(5000, Math.round(Number(x.kcal) || 0))), protein_g: Math.max(0, Math.min(400, Math.round((Number(x.protein_g) || 0) * 10) / 10)),
    fiber_g: gr(x.fiber_g, 150), sugar_g: gr(x.sugar_g, 500), added_sugar_g: Math.min(gr(x.added_sugar_g, 500), gr(x.sugar_g, 500)),
    notes: String(x.notes || '').slice(0, 200), source: ['photo', 'my food', 'label'].indexOf(x.source) >= 0 ? x.source : 'photo'
  })).filter(x => x.food);
  return { ok: true, items: items, raw: t.slice(0, 8000), biggest_guess: String(out.biggest_guess || '').slice(0, 300), question: String(out.question || '').slice(0, 300), assumptions: String(out.assumptions || '').slice(0, 400), cost: Math.round(cost * 10000) / 10000, model: o.model || PHOTO_MODEL, photo: photoStatus(userId) };
}

function photoError(userId, code, o) {
  const err = (o && o.error) || {}, msg = String(err.message || ''), type = String(err.type || '');
  if (code === 402 || type === 'billing_error' || /credit balance/i.test(msg)) {
    const bill = photoBiller(userId), st = photoState(bill); st.nocredit = true; photoSave(bill, st);
    return { ok: false, code: 'no_credit', error: 'No credits left. Top up at console.anthropic.com, then set the balance in Settings › Food photo.', photo: photoStatus(userId) };
  }
  if (code === 401 || code === 403) return { ok: false, error: 'Claude did not accept the API key. Check it in Settings › Food photo.' };
  if (code === 429) return { ok: false, error: 'Claude is busy right now (rate limit). Try again in a minute.' };
  if (code >= 500) return { ok: false, error: 'Claude is overloaded right now. Try again shortly.' };
  return { ok: false, error: 'Claude could not take this photo (' + code + (msg ? ': ' + msg.slice(0, 160) : '') + ').' };
}
