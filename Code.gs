/**
 * Home rounds: Google Sheet backend.
 * Paste into Extensions > Apps Script of a blank Google Sheet, run setup once,
 * then Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
 * The access key is made by setup and kept in the sheet's Setup tab, not in this file.
 */
const TABS = {
  rooms: ['Rooms', ['id', 'name', 'order', 'level']],
  tasks: ['Chores', ['id', 'name', 'room', 'every', 'due', 'last', 'run', 'level', 'mins', 'steps', 'must', 'part', 'at', 'undo']],
  items: ['Shopping', ['id', 'name', 'room', 'need', 'got', 'every']],
  days: ['Days', ['id', 'done']]
};

const PLAIN = ['id', 'due', 'last', 'got', 'done', 'at', 'undo'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET', ss.getId());
  if (!props.getProperty('KEY')) props.setProperty('KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  Object.keys(TABS).forEach(k => tab(ss, k));
  const s = ss.getSheetByName('Setup') || ss.insertSheet('Setup');
  s.getRange(1, 1, 3, 2).setValues([
    ['Access key', props.getProperty('KEY')],
    ['What it is for', 'Paste it in Home rounds > Rooms > Google Sheet. Anyone with this key can change your lists.'],
    ['Days between', 'In Chores, "every" is the number of days between rounds. New rows can leave id blank. "level" runs from 1 (tidy up) to 4 (spotless); "part" can be am or pm.']]);
}

// Applies changes, then returns every record as {path: record}.
function book(ops) {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET')), docs = {};
  Object.keys(TABS).forEach(k => {
    const sh = tab(ss, k);
    write(sh, k, ops.filter(o => String(o.path).split('/')[0] === k));
    read(ss, sh, k, docs);
  });
  // A room typed by hand may be its name rather than its id.
  const ids = {};
  Object.keys(docs).filter(p => p.indexOf('rooms/') === 0).forEach(p => ids[docs[p].name.toLowerCase()] = p.slice(6));
  Object.keys(docs).forEach(p => {
    const d = docs[p];
    if (d.room && !docs['rooms/' + d.room]) d.room = ids[d.room.toLowerCase()] || d.room;
  });
  return docs;
}

// What a wall display, Hubitat or an email needs to know right now.
function status() {
  const docs = book([]), tz = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET')).getSpreadsheetTimeZone();
  const fmt = f => Utilities.formatDate(new Date(), tz, f), now = fmt('yyyy-MM-dd'), pm = Number(fmt('HH')) >= 14;
  const all = k => Object.keys(docs).filter(p => p.indexOf(k + '/') === 0).map(p => docs[p]);
  const roomOf = t => docs['rooms/' + t.room] || { name: 'Anywhere', level: 4 };
  const tasks = all('tasks').filter(t => t.level <= roomOf(t).level);
  const due = tasks.filter(t => t.due <= now && (t.part !== 'pm' || t.due < now || pm));
  const counted = d => ((docs['days/' + d] || {}).ids || []).filter(i => i !== 'away' && !(docs['tasks/' + i] || {}).must).length;
  const next = d => { const p = d.split('-').map(Number); return new Date(Date.UTC(p[0], p[1] - 1, p[2] + 1)).toISOString().slice(0, 10); };
  const days = Object.keys(docs).filter(p => p.indexOf('days/') === 0).map(p => p.slice(5)).sort();
  let n = 0, act = 0, saves = 0;
  if (days.length) for (let d = days[0]; d <= now; d = next(d)) {
    if (counted(d)) { n++; act++; if (act % 7 === 0) saves = Math.min(2, saves + 1); }
    else if (d === now || ((docs['days/' + d] || {}).ids || []).indexOf('away') >= 0) continue;
    else if (n && saves) saves--;
    else { n = 0; act = 0; }
  }
  return {
    ok: true, streak: n, countedToday: counted(now) > 0, due: due.length, minutes: due.reduce((a, t) => a + t.mins, 0), toBuy: all('items').filter(i => i.need).length,
    rooms: all('rooms').sort((a, b) => a.order - b.order).map(r => ({ name: r.name, due: due.filter(t => roomOf(t) === r).length })),
    mustDo: tasks.filter(t => t.must).map(t => ({ name: t.name, done: t.last === now, at: t.last === now ? t.at : '' })),
    next: due.sort((a, b) => (b.must ? 1 : 0) - (a.must ? 1 : 0) || (a.due < b.due ? -1 : a.due > b.due ? 1 : 0)).slice(0, 8).map(t => ({ name: t.name, room: roomOf(t).name, minutes: t.mins }))
  };
}

function doGet(e) {
  const p = (e && e.parameter) || {}, key = PropertiesService.getScriptProperties().getProperty('KEY');
  if (!p.key) return reply({ ok: true, app: 'Home rounds' });
  if (!key || p.key !== key) return reply({ error: 'key' });
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); return reply(status()); } catch (x) { return reply({ error: String(x && x.message || x) }); } finally { lock.releaseLock(); }
}

// ---- email reminders, off until you turn them on from the sheet's Home rounds menu
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Home rounds').addItem('Turn on email reminders', 'remindersOn').addItem('Turn off email reminders', 'remindersOff').addToUi();
}
function remindersOff() { ScriptApp.getProjectTriggers().filter(t => /^(morning|evening)$/.test(t.getHandlerFunction())).forEach(t => ScriptApp.deleteTrigger(t)); }
function remindersOn() {
  remindersOff();
  ScriptApp.newTrigger('morning').timeBased().everyDays(1).atHour(8).create();
  ScriptApp.newTrigger('evening').timeBased().everyDays(1).atHour(19).create();
  SpreadsheetApp.getActiveSpreadsheet().toast('A morning list around 8, and an evening nudge around 7 only if something still needs you.', 'Reminders on');
}
function mail(subject, lines) { MailApp.sendEmail(Session.getEffectiveUser().getEmail(), subject, lines.join('\n')); }
function morning() {
  const s = status();
  if (s.due) mail('Home rounds: ' + s.due + (s.due === 1 ? ' chore, ' : ' chores, ') + s.minutes + ' min', s.next.map(t => '- ' + t.name + ' (' + t.room + ', ' + t.minutes + ' min)').concat(s.due > s.next.length ? ['...and ' + (s.due - s.next.length) + ' more'] : [], ['', 'Streak: ' + s.streak + (s.streak === 1 ? ' day' : ' days'), 'To buy: ' + s.toBuy]));
}
function evening() {
  const s = status(), miss = s.mustDo.filter(t => !t.done).map(t => '- ' + t.name);
  if (s.countedToday && !miss.length) return;
  mail(miss.length ? 'Home rounds: still to do tonight' : 'Home rounds: one chore keeps your streak', miss.concat(s.countedToday ? [] : [(s.streak ? 'Your ' + s.streak + '-day streak needs' : 'A new streak needs') + ' one chore today. Quick one: ' + (s.next.filter(t => !miss.some(m => m === '- ' + t.name)).sort((a, b) => a.minutes - b.minutes)[0] || { name: 'your pick' }).name + '.']));
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return reply({ error: 'bad request' }); }
  const props = PropertiesService.getScriptProperties(), key = props.getProperty('KEY');
  if (!key || b.key !== key) return reply({ error: 'key' });
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (x) { return reply({ error: 'busy' }); }
  try {
    const docs = book(Array.isArray(b.ops) ? b.ops.slice(0, 2000) : []);
    SpreadsheetApp.flush();
    return reply({ ok: true, rev: Date.now(), docs: docs });
  } catch (x) {
    return reply({ error: String(x && x.message || x) });
  } finally { lock.releaseLock(); }
}

function reply(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function tab(ss, k) {
  const name = TABS[k][0], cols = TABS[k][1];
  let s = ss.getSheetByName(name);
  if (s) return s;
  s = ss.insertSheet(name);
  s.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
  s.setFrozenRows(1);
  cols.forEach((c, i) => { if (PLAIN.indexOf(c) >= 0) s.getRange(1, i + 1, s.getMaxRows(), 1).setNumberFormat('@'); });
  return s;
}

function grid(sh, k) {
  const v = sh.getDataRange().getValues(), at = {};
  v[0].forEach((h, i) => at[String(h).trim().toLowerCase()] = i);
  if (!('id' in at) || (k !== 'days' && !('name' in at))) throw new Error('The ' + TABS[k][0] + ' tab is missing its id or name heading');
  TABS[k][1].forEach(c => { if (!(c in at)) { at[c] = v[0].length; if (PLAIN.indexOf(c) >= 0) sh.getRange(1, at[c] + 1, sh.getMaxRows(), 1).setNumberFormat('@'); sh.getRange(1, at[c] + 1).setValue(c); v.forEach((r, i) => r.push(i ? '' : c)); } });
  return { v: v, at: at };
}

const text = x => String(x == null ? '' : x).slice(0, 4000).replace(/^[=\s]+/, '');

function row(k, id, d) {
  if (k === 'rooms') return { id: id, name: text(d.name), order: Number(d.order) || 0, level: Number(d.level) || 4 };
  if (k === 'tasks') return { id: id, name: text(d.name), room: text(d.room), every: Number(d.every) || 7, due: text(d.due), last: text(d.last), run: Number(d.run) || 0, level: Number(d.level) || 1, mins: Number(d.mins) || 10, steps: text(d.steps), must: d.must === true, part: text(d.part), at: text(d.at), undo: d.prev ? JSON.stringify(d.prev) : '' };
  if (k === 'items') return { id: id, name: text(d.name), room: text(d.room), need: d.need === true, got: text(d.got), every: Number(d.every) || '' };
  return { id: id, done: (d.ids || []).map(text).join(', ') };
}

function write(sh, k, ops) {
  if (!ops.length) return;
  const g = grid(sh, k), cols = TABS[k][1], where = {}, gone = [], fresh = [];
  g.v.forEach((r, i) => { if (i) where[ident(sh, k, r[g.at.id])] = i + 1; });
  ops.forEach(o => {
    const id = text(String(o.path).split('/')[1]), n = where[id];
    if (!id) return;
    if (!o.data) { if (n) gone.push(n); return; }
    const d = row(k, id, o.data);
    if (n) cols.forEach(c => { if (c !== 'id' && g.v[n - 1][g.at[c]] !== d[c]) sh.getRange(n, g.at[c] + 1).setValue(d[c]); });
    else { const r = g.v[0].map(() => ''); cols.forEach(c => r[g.at[c]] = d[c]); fresh.push(r); }
  });
  if (fresh.length) {
    const at = sh.getLastRow() + 1;
    if (at + fresh.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), fresh.length);
    sh.getRange(at, 1, fresh.length, fresh[0].length).setValues(fresh);
    if (k === 'items') sh.getRange(at, g.at.need + 1, fresh.length, 1).insertCheckboxes();
  }
  gone.sort((a, b) => b - a).forEach(n => sh.deleteRow(n));
}

function day(sh, x) {
  if (x instanceof Date) return Utilities.formatDate(x, sh.getParent().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  const s = String(x == null ? '' : x).trim(), m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}
function ident(sh, k, x) { return k === 'days' ? day(sh, x) : String(x == null ? '' : x).trim(); }

function read(ss, sh, k, docs) {
  const g = grid(sh, k), now = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  g.v.forEach((r, i) => {
    if (!i) return;
    const c = n => r[g.at[n]], s = n => String(c(n) == null ? '' : c(n)).trim();
    let id = ident(sh, k, c('id'));
    if (k === 'days') { if (id && s('done')) docs['days/' + id] = { ids: s('done').split(/\s*,\s*/) }; return; }
    if (!s('name')) return;
    if (!/^[\w.-]+$/.test(id) || docs[k + '/' + id]) {
      const base = k === 'rooms' && s('name').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
      id = base && !docs['rooms/' + base] ? base : 'r' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
      sh.getRange(i + 1, g.at.id + 1).setValue(id);
    }
    const d = { name: s('name') };
    const level = n => Math.min(4, Math.max(1, Math.round(Number(c('level')) || n)));
    if (k === 'rooms') { d.order = Number(c('order')) || 99; d.level = level(4); }
    else d.room = s('room');
    if (k === 'tasks') {
      d.every = Math.max(1, Math.round(Number(c('every')) || 7)); d.due = day(sh, c('due')) || now; d.last = day(sh, c('last')); d.run = Number(c('run')) || 0;
      d.level = level(1); d.mins = Math.max(1, Math.round(Number(c('mins')) || 10)); d.steps = s('steps'); d.must = c('must') === true || /^(true|yes|x|1)$/i.test(s('must'));
      d.part = /^(am|morning)$/i.test(s('part')) ? 'am' : /^(pm|evening)$/i.test(s('part')) ? 'pm' : '';
      d.at = c('at') instanceof Date ? Utilities.formatDate(c('at'), ss.getSpreadsheetTimeZone(), 'HH:mm') : s('at');
      try { if (s('undo')) d.prev = JSON.parse(s('undo')); } catch (x) {}
    }
    if (k === 'items') { d.need = c('need') === true || /^(true|yes|x|1)$/i.test(s('need')); d.got = day(sh, c('got')); if (Number(c('every')) > 0) d.every = Math.round(Number(c('every'))); }
    docs[k + '/' + id] = d;
  });
}
