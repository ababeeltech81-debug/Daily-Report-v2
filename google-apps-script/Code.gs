/** Ababeel Daily Report - Google Sheets backend
 * Public endpoint is write-only. It does not expose report data.
 * Keep the spreadsheet and this Apps Script project private to administration.
 */
const SHEETS = {
  reports: "DailyReports",
  tasks: "Tasks",
  employees: "Employees",
  projects: "Projects",
  settings: "Settings"
};
const REPORT_HEADERS = ["Report ID","Submitted At","Technician","Date","Area","Clock In","Clock Out","Notes","Done Count","Stuck Count","Source"];
const TASK_HEADERS = ["Report ID","Date","Technician","Status","Order","Client / Project","Work","Start","End","Materials","Reason","Required","Priority"];

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("افتح Apps Script من داخل ملف Google Sheets أولاً.");
  PropertiesService.getScriptProperties().setProperty("DATABASE_ID", ss.getId());
  ensureSheet_(ss, SHEETS.reports, REPORT_HEADERS);
  ensureSheet_(ss, SHEETS.tasks, TASK_HEADERS);
  ensureSheet_(ss, SHEETS.employees, ["Employee ID","Name","Role","Active"]);
  ensureSheet_(ss, SHEETS.projects, ["Project ID","Project Name","Client","Location","Status"]);
  ensureSheet_(ss, SHEETS.settings, ["Setting","Value"]);
  ss.getSheetByName(SHEETS.settings).getRange(2,1,1,2).setValues([["System","Ababeel Daily Technical Reports"]]);
  SpreadsheetApp.getUi().alert("تم تجهيز قاعدة بيانات أبابيل. لا تشارك ملف Google Sheets مع الفنيين.");
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,headers.length).setFontWeight("bold");
    sh.autoResizeColumns(1, headers.length);
  }
  return sh;
}

function doGet() {
  return json_({ok:true,service:"Ababeel Daily Reports",mode:"write-only"});
}

function doPost(e) {
  try {
    if (!e || !e.parameter || e.parameter.website) throw new Error("Invalid submission");
    const raw = String(e.parameter.payload || "");
    if (!raw || raw.length > 50000) throw new Error("Invalid payload size");
    const p = JSON.parse(raw);
    if (!p.reportId || !p.technician || !/^\d{4}-\d{2}-\d{2}$/.test(String(p.date || ""))) {
      throw new Error("بيانات التقرير الأساسية غير مكتملة");
    }
    const done = Array.isArray(p.done) ? p.done.slice(0,100) : [];
    const stuck = Array.isArray(p.stuck) ? p.stuck.slice(0,100) : [];
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const ss = database_();
      const reports = ensureSheet_(ss,SHEETS.reports,REPORT_HEADERS);
      const existing = reports.getLastRow() > 1
        ? reports.getRange(2,1,reports.getLastRow()-1,1).createTextFinder(String(p.reportId)).matchEntireCell(true).findNext()
        : null;
      if (existing) return json_({ok:true,duplicate:true});
      reports.appendRow([
        clean_(p.reportId,100), clean_(p.submittedAt,60), clean_(p.technician,150),
        clean_(p.date,20), clean_(p.area,250), clean_(p.clockIn,10), clean_(p.clockOut,10),
        clean_(p.notes,3000), done.length, stuck.length, "Ababeel Daily Report"
      ]);
      const tasks = ensureSheet_(ss,SHEETS.tasks,TASK_HEADERS);
      const rows = [];
      done.forEach(x => rows.push(taskRow_(p,x,"منجز")));
      stuck.forEach(x => rows.push(taskRow_(p,x,"متعثر")));
      if (rows.length) tasks.getRange(tasks.getLastRow()+1,1,rows.length,TASK_HEADERS.length).setValues(rows);
      return json_({ok:true,reportId:p.reportId});
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    console.error(err);
    return json_({ok:false,error:String(err.message || err)});
  }
}

function taskRow_(p,x,status) {
  x = x || {};
  return [
    clean_(p.reportId,100), clean_(p.date,20), clean_(p.technician,150), status,
    clean_(x.order,100), clean_(x.client,250), clean_(x.work,3000),
    clean_(x.from,10), clean_(x.to,10), clean_(x.mat,1000),
    clean_(x.reason,250), clean_(x.need,2000), clean_(x.pri,30)
  ];
}
function clean_(v,max) {
  let s = String(v == null ? "" : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,"").slice(0,max);
  if (/^[=+@]/.test(s) || /^-[^0-9]/.test(s)) s = "'" + s;
  return s;
}
function database_() {
  const id = PropertiesService.getScriptProperties().getProperty("DATABASE_ID");
  if (!id) throw new Error("شغّل setupDatabase() أولاً.");
  return SpreadsheetApp.openById(id);
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Creates one monthly workbook containing summary, daily reports, and task-level detail. */
function createMonthlyReport() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.prompt("التقرير الشهري", "أدخل الشهر بصيغة YYYY-MM (مثال: 2026-12)", ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  const month = answer.getResponseText().trim();
  if (!/^\d{4}-\d{2}$/.test(month)) { ui.alert("صيغة الشهر غير صحيحة."); return; }
  const ss = database_();
  const reportSheet = ss.getSheetByName(SHEETS.reports);
  const taskSheet = ss.getSheetByName(SHEETS.tasks);
  const reports = reportSheet.getLastRow() > 1 ? reportSheet.getDataRange().getValues().slice(1).filter(r => String(r[3]).indexOf(month) === 0) : [];
  const tasks = taskSheet.getLastRow() > 1 ? taskSheet.getDataRange().getValues().slice(1).filter(r => String(r[1]).indexOf(month) === 0) : [];
  const out = SpreadsheetApp.create("أبابيل - التقرير الشهري - " + month);
  const summary = out.getSheets()[0]; summary.setName("الملخص");
  const byTech = {};
  reports.forEach(r => {
    const name = String(r[2] || "غير محدد");
    if (!byTech[name]) byTech[name] = {reports:0,done:0,stuck:0};
    byTech[name].reports++; byTech[name].done += Number(r[8]||0); byTech[name].stuck += Number(r[9]||0);
  });
  summary.getRange(1,1,1,2).setValues([["تقرير أبابيل الشهري",month]]);
  summary.getRange(3,1,1,2).setValues([["إجمالي التقارير",reports.length]]);
  summary.getRange(4,1,1,2).setValues([["إجمالي الأعمال المنجزة",tasks.filter(r=>r[3]==="منجز").length]]);
  summary.getRange(5,1,1,2).setValues([["إجمالي الأعمال المتعثرة",tasks.filter(r=>r[3]==="متعثر").length]]);
  summary.getRange(7,1,1,4).setValues([["الفني","عدد التقارير","أعمال منجزة","أعمال متعثرة"]]);
  const techRows = Object.keys(byTech).sort().map(n=>[n,byTech[n].reports,byTech[n].done,byTech[n].stuck]);
  if (techRows.length) summary.getRange(8,1,techRows.length,4).setValues(techRows);
  const daily = out.insertSheet("التقارير اليومية");
  daily.getRange(1,1,1,REPORT_HEADERS.length).setValues([REPORT_HEADERS]);
  if (reports.length) daily.getRange(2,1,reports.length,REPORT_HEADERS.length).setValues(reports);
  const detail = out.insertSheet("تفاصيل الأعمال");
  detail.getRange(1,1,1,TASK_HEADERS.length).setValues([TASK_HEADERS]);
  if (tasks.length) detail.getRange(2,1,tasks.length,TASK_HEADERS.length).setValues(tasks);
  [summary,daily,detail].forEach(sh=>{sh.setFrozenRows(1);sh.getDataRange().setWrap(true);sh.autoResizeColumns(1,Math.max(1,sh.getLastColumn()));});
  ui.alert("تم إنشاء التقرير الشهري: " + out.getUrl());
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu("أبابيل")
    .addItem("تهيئة قاعدة البيانات", "setupDatabase")
    .addItem("إنشاء التقرير الشهري", "createMonthlyReport")
    .addToUi();
}
