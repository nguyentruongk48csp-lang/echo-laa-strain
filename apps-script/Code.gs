/**
 * Echo Checklist · Nghiên cứu sức căng tiểu nhĩ trái
 * Máy chủ lưu phiếu vào Google Sheet trên Google Drive của bạn.
 * Triển khai: Deploy → New deployment → Web app → Execute as: Me → Who has access: Anyone.
 * APP_KEY là mã bí mật; chỉ ai có mã này mới đọc/ghi được dữ liệu. Không đưa mã này lên GitHub.
 */
const APP_KEY = '__APP_KEY__';
const SHEET_TITLE = 'Echo Checklist LAA strain - Du lieu';
const TAB = 'Phieu';
const KEYS = ['patient_code','treatment_code','patient_name','collection_date','age','sex','height_cm','weight_kg','bmi','hr','sbp','dbp',
  'af_type','af_duration','oac_duration','oac_class','hf','htn','dm','stroke','vascular','cha2ds2va',
  'tni','creatinine','ntprobnp',
  'hr_tte','mr_grade','lad','lavi','e','e_septal','e_lateral','e_mean','ee_septal','ee_lateral','ee','dt','ivrt','trv','spap','dd','ds','lvmi','lvef','pv_s','pv_d','pv_sd',
  'lasr_4ac','lascd_4ac','lasct_4ac','lasr_2ac','lascd_2ac','lasct_2ac','lasr_mean','lascd_mean','lasct_mean',
  'hr_tee','laa_shape','laa_lobes','laa_orifice_area','laa_orifice','laa_vp','laa_fac','laa_ef','laa_gls','views','optimal_angle','sec','thrombus','notes',
  'sec_group','dense_sec','laa_tm','updated_at','revision'];
const MULTI = ['views'];

function doGet() {
  return out({ ok: true, app: 'echo-laa-strain' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'Yêu cầu không hợp lệ.' }); }
  if (!req || req.key !== APP_KEY) return out({ ok: false, code: 'auth', error: 'Sai mã kết nối.' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out({ ok: false, code: 'busy', error: 'Máy chủ đang bận, thử lại sau ít giây.' });
  try {
    const sh = sheet_();
    if (req.action === 'ping') return out({ ok: true, sheetUrl: sh.getParent().getUrl() });
    if (req.action === 'list') return out({ ok: true, records: readAll_(sh).map(x => x.rec) });
    if (req.action === 'get') {
      const hit = find_(sh, req.code);
      return out(hit ? { ok: true, record: hit.rec } : { ok: false, code: 'notfound', error: 'Không tìm thấy phiếu.' });
    }
    if (req.action === 'save') return out(save_(sh, req.record));
    if (req.action === 'import') return out(save_(sh, req.record, true));
    if (req.action === 'delete') {
      const hit = find_(sh, req.code);
      if (hit) sh.deleteRow(hit.row);
      return out({ ok: true });
    }
    return out({ ok: false, error: 'Thao tác không hỗ trợ.' });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function save_(sh, rec, importOnly) {
  if (!rec || !/^[A-Za-z0-9][A-Za-z0-9_.-]{0,63}$/.test(String(rec.patient_code || ''))) return { ok: false, error: 'Mã bệnh nhân không hợp lệ.' };
  const hit = find_(sh, rec.patient_code);
  if (importOnly && hit) return { ok: true, skipped: true };
  const current = hit ? Number(hit.rec.revision || 0) : 0;
  if (!importOnly && Number(rec.revision || 0) !== current) return { ok: false, code: 'conflict', error: 'conflict' };
  const saved = Object.assign({}, rec, { updated_at: new Date().toISOString(), revision: importOnly ? Number(rec.revision || 1) : current + 1 });
  const head = header_(sh);
  // Columns the app no longer sends (older fields) keep the values already in the sheet.
  const row = head.map(k => k in saved ? cell_(saved[k]) : (hit ? cell_(hit.rec[k]) : ''));
  const r = hit ? hit.row : sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, head.length).setNumberFormat('@').setValues([row]);
  return { ok: true, record: saved };
}

function cell_(v) {
  let s = Array.isArray(v) ? v.join(' | ') : String(v == null ? '' : v);
  if (/^[=+@]/.test(s)) s = "'" + s;
  return s;
}

function header_(sh) {
  const w = sh.getLastColumn();
  return w ? sh.getRange(1, 1, 1, w).getDisplayValues()[0].filter(String) : [];
}

function readAll_(sh) {
  const head = header_(sh), n = sh.getLastRow() - 1;
  if (n < 1 || !head.length) return [];
  const vals = sh.getRange(2, 1, n, head.length).getDisplayValues();
  return vals.map((v, i) => {
    const rec = {};
    head.forEach((k, j) => { rec[k] = MULTI.indexOf(k) >= 0 ? (v[j] ? v[j].split(' | ') : []) : v[j]; });
    rec.revision = Number(rec.revision || 0);
    return { row: i + 2, rec: rec };
  }).filter(x => x.rec.patient_code);
}

function find_(sh, code) {
  return readAll_(sh).filter(x => x.rec.patient_code === String(code))[0] || null;
}

function sheet_() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(SHEET_TITLE);
    props.setProperty('SHEET_ID', ss.getId());
  }
  let sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.getSheets()[0];
    sh.setName(TAB);
  }
  const head = header_(sh);
  if (head.join(',') !== KEYS.concat(head.filter(k => KEYS.indexOf(k) < 0)).join(',')) {
    // New layout: current fields first in form order, older columns kept at the end so no data is lost.
    const all = readAll_(sh).map(x => x.rec);
    if (all.length) sh.copyTo(ss).setName(TAB + ' - ban cu ' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HHmm'));
    const newHead = KEYS.concat(head.filter(k => KEYS.indexOf(k) < 0));
    if (sh.getMaxColumns() < newHead.length) sh.insertColumnsAfter(sh.getMaxColumns(), newHead.length - sh.getMaxColumns());
    sh.getRange(1, 1, Math.max(sh.getMaxRows(), all.length + 1), newHead.length).clearContent().setNumberFormat('@');
    sh.getRange(1, 1, 1, newHead.length).setValues([newHead]).setFontWeight('bold');
    if (all.length) sh.getRange(2, 1, all.length, newHead.length).setValues(all.map(r => newHead.map(k => cell_(r[k]))));
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Chạy một lần trong trình soạn thảo để tạo Sheet và cấp quyền. Nhật ký sẽ in đường dẫn Sheet. */
function setup() {
  const sh = sheet_();
  Logger.log('Sheet: ' + sh.getParent().getUrl());
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
