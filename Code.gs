/**
 * ThaiPlan Cloud Sync — Google Apps Script backend
 * -------------------------------------------------
 * วิธีติดตั้ง: ดูคู่มือ "คู่มือติดตั้ง ThaiPlan Cloud Sync.docx" ที่แนบมาด้วย
 *
 * สคริปต์นี้ทำหน้าที่เป็น "ฐานข้อมูลกลาง" อย่างง่าย โดยเก็บข้อมูลโครงการ
 * (งาน, ทรัพยากร, ข้อมูลโครงการ) ไว้ในชีตของไฟล์ Google Sheets ที่ผูกสคริปต์นี้อยู่
 * แล้วเปิดให้แอป ThaiPlan (ไฟล์ HTML) ของทุกคนที่มีลิงก์ Web App นี้ อ่าน/เขียนข้อมูล
 * ชุดเดียวกันได้ ทำให้ทุกคนเห็นข้อมูลที่เกือบจะเป็นปัจจุบันเสมอ (sync ทุกไม่กี่วินาที)
 *
 * หมายเหตุ: นี่ไม่ใช่การแก้ไขพร้อมกันแบบ "conflict-free" เหมือน Google Docs
 * ถ้าสองคนแก้ไขพร้อมกันในเสี้ยววินาทีเดียวกัน ฉบับที่บันทึกล่าสุดจะทับฉบับก่อนหน้า
 * (last-write-wins) — เหมาะกับทีมเล็กที่ผลัดกันแก้ไขเป็นหลัก
 */

const SHEET_TASKS = 'Tasks';
const SHEET_RESOURCES = 'Resources';
const SHEET_META = 'Meta';

/* ------------------------------- Entry points ------------------------------- */

function doGet(e) {
  try {
    ensureSheets_();
    const project = loadProject_();
    return jsonOut_({ ok: true, project: project });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    ensureSheets_();
    const lock = LockService.getScriptLock();
    lock.waitLock(10000); // avoid two simultaneous writers corrupting the sheet
    try {
      const body = JSON.parse(e.postData.contents);
      const project = body.project;
      const updatedBy = body.updatedBy || 'ไม่ระบุชื่อ';
      const clientRev = Number(body.clientRev || 0);

      const meta = readMeta_();
      const currentRev = Number(meta.rev || 0);

      // Last-write-wins: we always accept the incoming save and bump the
      // revision. We still tell the caller if someone else had saved more
      // recently than the version this client last loaded, so the client UI
      // can warn the user that they may have overwritten a newer edit.
      const overwroteNewer = clientRev > 0 && clientRev < currentRev;

      saveProject_(project, updatedBy);
      const newMeta = readMeta_();

      return jsonOut_({ ok: true, rev: newMeta.rev, updatedAt: newMeta.updatedAt, updatedBy: newMeta.updatedBy, overwroteNewer: overwroteNewer });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* -------------------------------- Sheet setup -------------------------------- */

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let tasks = ss.getSheetByName(SHEET_TASKS);
  if (!tasks) {
    tasks = ss.insertSheet(SHEET_TASKS);
    tasks.appendRow(['ID', 'Level', 'Name', 'Duration', 'Milestone', 'ManualStart', 'Predecessors', 'ResourceIds', 'Percent']);
  }

  let resources = ss.getSheetByName(SHEET_RESOURCES);
  if (!resources) {
    resources = ss.insertSheet(SHEET_RESOURCES);
    resources.appendRow(['ID', 'Name', 'ColorIdx']);
  }

  let meta = ss.getSheetByName(SHEET_META);
  if (!meta) {
    meta = ss.insertSheet(SHEET_META);
    meta.appendRow(['Key', 'Value']);
    const defaults = {
      projectName: 'โครงการใหม่',
      projectStart: Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyy-MM-dd'),
      skipWeekends: 'true',
      nextTaskId: '1',
      nextResId: '1',
      rev: '0',
      updatedAt: '',
      updatedBy: '',
    };
    Object.keys(defaults).forEach(function (k) { meta.appendRow([k, defaults[k]]); });
  }

  // remove the default "Sheet1" if it's still there and empty, to keep the
  // spreadsheet tidy (not required for the app to function)
  const sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && sheet1.getLastRow() === 0) {
    ss.deleteSheet(sheet1);
  }
}

/* --------------------------------- Meta I/O ---------------------------------- */

function readMeta_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_META);
  const rows = sheet.getDataRange().getValues();
  const meta = {};
  for (let i = 1; i < rows.length; i++) {
    const key = rows[i][0];
    if (key) meta[key] = rows[i][1];
  }
  return meta;
}

function writeMetaValue_(key, value) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_META);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

/* ------------------------------- Load / Save ---------------------------------- */

function loadProject_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meta = readMeta_();

  const taskSheet = ss.getSheetByName(SHEET_TASKS);
  const taskRows = taskSheet.getDataRange().getValues();
  const tasks = [];
  for (let i = 1; i < taskRows.length; i++) {
    const r = taskRows[i];
    if (r[0] === '' || r[0] === null) continue;
    tasks.push({
      id: Number(r[0]),
      level: Number(r[1]) || 0,
      name: String(r[2] || ''),
      duration: Number(r[3]) || 0,
      milestone: String(r[4]) === 'true' || r[4] === true,
      manualStart: r[5] ? String(r[5]) : null,
      predecessors: String(r[6] || ''),
      resourceIds: String(r[7] || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean).map(Number),
      percent: Number(r[8]) || 0,
    });
  }

  const resSheet = ss.getSheetByName(SHEET_RESOURCES);
  const resRows = resSheet.getDataRange().getValues();
  const resources = [];
  for (let i = 1; i < resRows.length; i++) {
    const r = resRows[i];
    if (r[0] === '' || r[0] === null) continue;
    resources.push({ id: Number(r[0]), name: String(r[1] || ''), colorIdx: Number(r[2]) || 0 });
  }

  return {
    version: 1,
    projectName: meta.projectName || 'โครงการใหม่',
    projectStart: meta.projectStart || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyy-MM-dd'),
    skipWeekends: String(meta.skipWeekends) !== 'false',
    nextTaskId: Number(meta.nextTaskId) || 1,
    nextResId: Number(meta.nextResId) || 1,
    tasks: tasks,
    resources: resources,
    rev: Number(meta.rev) || 0,
    updatedAt: meta.updatedAt || '',
    updatedBy: meta.updatedBy || '',
  };
}

function saveProject_(project, updatedBy) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const taskSheet = ss.getSheetByName(SHEET_TASKS);
  taskSheet.getRange(2, 1, Math.max(taskSheet.getMaxRows() - 1, 1), 9).clearContent();
  const taskRows = (project.tasks || []).map(function (t) {
    return [
      t.id, t.level, t.name, t.duration, !!t.milestone,
      t.manualStart || '', t.predecessors || '',
      (t.resourceIds || []).join(','), t.percent || 0,
    ];
  });
  if (taskRows.length) {
    taskSheet.getRange(2, 1, taskRows.length, 9).setValues(taskRows);
  }

  const resSheet = ss.getSheetByName(SHEET_RESOURCES);
  resSheet.getRange(2, 1, Math.max(resSheet.getMaxRows() - 1, 1), 3).clearContent();
  const resRows = (project.resources || []).map(function (r) { return [r.id, r.name, r.colorIdx || 0]; });
  if (resRows.length) {
    resSheet.getRange(2, 1, resRows.length, 3).setValues(resRows);
  }

  const now = new Date();
  const currentRev = Number(readMeta_().rev) || 0;
  writeMetaValue_('projectName', project.projectName || 'โครงการใหม่');
  writeMetaValue_('projectStart', project.projectStart || '');
  writeMetaValue_('skipWeekends', project.skipWeekends === false ? 'false' : 'true');
  writeMetaValue_('nextTaskId', project.nextTaskId || 1);
  writeMetaValue_('nextResId', project.nextResId || 1);
  writeMetaValue_('rev', currentRev + 1);
  writeMetaValue_('updatedAt', now.toISOString());
  writeMetaValue_('updatedBy', updatedBy || '');
}
