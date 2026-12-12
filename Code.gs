/**
 * ALLO INNOWARE - Recurring Task Tracker prototype
 * Google Sheets + Apps Script. Project timezone: Asia/Kolkata.
 *
 * Employee workflow:
 * 1) Open Employee_Dashboard.
 * 2) Find your pending cycle.
 * 3) Enter Ticket ID or proof in column H.
 * 4) Set column F (Status) to "Completed".
 * The script timestamps the completion, writes one history row and creates
 * the next cycle. Do not type directly into Completion_Log.
 *
 * Manager workflow:
 * Set Manager_Acknowledged to TRUE in Employee_Dashboard after review.
 * This records acknowledgement time. Manager_Dashboard is a monitoring view.
 */

const SH = {
  MASTER: 'Task_Master',
  EMP: 'Employee_Dashboard',
  LOG: 'Completion_Log',
  MGR: 'Manager_Dashboard',
  ESC: 'Escalation_Log',
  SETTINGS: 'Settings'
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Allo Operations')
    .addItem('Run automation now', 'runAutomation')
    .addItem('Set up triggers', 'setupTriggers')
    .addToUi();
}

function setupTriggers() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['runAutomation','handleEdit'].includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runAutomation').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();
  SpreadsheetApp.getUi().alert('Triggers installed. Automation will check every 15 minutes.');
}

function runAutomation() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    ensureInitialCycles_();
    refreshManagerDashboard_();
    sendDueAlerts_();
    refreshManagerDashboard_();
  } finally {
    lock.releaseLock();
  }
}

/** Installable edit trigger. Employees edit only Employee_Dashboard. */
function handleEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  if (sh.getName() !== SH.EMP || e.range.getRow() < 2) return;
  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (col === 6 && String(e.value).toLowerCase() === 'completed') {
    completeCycle_(row);
  }
  if (col === 11 && String(e.value).toLowerCase() === 'true') {
    acknowledgeCycle_(row);
  }
  refreshManagerDashboard_();
}

function ensureInitialCycles_() {
  const ss = SpreadsheetApp.getActive();
  const master = ss.getSheetByName(SH.MASTER);
  const emp = ss.getSheetByName(SH.EMP);
  const data = master.getDataRange().getValues();
  const headers = data[0];
  const ix = headerMap_(headers);
  const activeCycles = new Set();
  const empData = emp.getDataRange().getValues();
  for (let i=1;i<empData.length;i++) if (empData[i][0]) activeCycles.add(String(empData[i][0]));
  for (let r=1;r<data.length;r++) {
    const taskId = String(data[r][ix.Task_ID] || '').trim();
    if (!taskId || data[r][ix.Active] !== true) continue;
    const exists = empData.slice(1).some(x => String(x[1]) === taskId && String(x[5]) !== 'Completed');
    if (exists) continue;
    let due = data[r][ix.Next_Due_At] || data[r][ix.Initial_Due_Date];
    if (!due) continue;
    due = parseDate_(due);
    const cycleId = makeCycleId_(taskId, due);
    if (activeCycles.has(cycleId)) continue;
    emp.appendRow([cycleId, taskId, data[r][ix.Task_Name], data[r][ix.Assigned_To],
      due, 'Pending', data[r][ix.Proof_Type], '', '', '', false, '']);
    activeCycles.add(cycleId);
  }
}

function completeCycle_(row) {
  const ss = SpreadsheetApp.getActive();
  const emp = ss.getSheetByName(SH.EMP);
  const vals = emp.getRange(row,1,1,12).getValues()[0];
  const cycleId = String(vals[0] || '');
  if (!cycleId || vals[5] === 'Completed' && vals[9]) return;
  const proof = String(vals[7] || '').trim();
  if (!proof) {
    emp.getRange(row,6).setValue('Pending');
    SpreadsheetApp.getActive().toast('Enter Ticket ID or completion proof in column H first.');
    return;
  }
  const now = new Date();
  const taskId = vals[1];
  const taskName = vals[2];
  const assignee = vals[3];
  const dueAt = vals[4];
  const user = Session.getActiveUser().getEmail() || assignee;
  // Prevent duplicate completion history by checking unique Cycle_ID.
  const log = ss.getSheetByName(SH.LOG);
  if (!findInColumn_(log, 1, cycleId)) {
    log.appendRow([cycleId, taskId, taskName, assignee, user, now, proof, dueAt]);
  }
  emp.getRange(row,6).setValue('Completed');
  emp.getRange(row,9).setValue(user);
  emp.getRange(row,10).setValue(now);

  // Update master schedule from actual completion time.
  const master = ss.getSheetByName(SH.MASTER);
  const m = master.getDataRange().getValues();
  const mh = headerMap_(m[0]);
  for (let i=1;i<m.length;i++) {
    if (String(m[i][mh.Task_ID]) === String(taskId)) {
      master.getRange(i+1, mh.Last_Completed_At+1).setValue(now);
      const days = Number(m[i][mh.Frequency_Days]) || 1;
      let next = new Date(now.getTime());
      next.setDate(next.getDate() + days);
      if (days === 1 && getSetting_('WORKING_DAYS_ONLY_FOR_DAILY', true) === true) {
        while ([0,6].includes(next.getDay())) next.setDate(next.getDate()+1);
      }
      const dueTime = String(m[i][mh.Due_Time] || '17:00');
      const parts = dueTime.split(':');
      next.setHours(Number(parts[0]||17), Number(parts[1]||0), 0, 0);
      master.getRange(i+1, mh.Next_Due_At+1).setValue(next);
      break;
    }
  }
  // A completed cycle is retained for audit. The next cycle is created by runAutomation.
  runAutomation();
}

function acknowledgeCycle_(row) {
  const emp = SpreadsheetApp.getActive().getSheetByName(SH.EMP);
  const ackAt = emp.getRange(row,12);
  if (!ackAt.getValue()) ackAt.setValue(new Date());
}

function sendDueAlerts_() {
  const ss = SpreadsheetApp.getActive();
  const emp = ss.getSheetByName(SH.EMP);
  const data = emp.getDataRange().getValues();
  const now = new Date();
  const managerEmail = String(getSetting_('MANAGER_EMAIL','')).trim();
  const leadershipEmail = String(getSetting_('LEADERSHIP_EMAIL','')).trim();
  const alertMins = Number(getSetting_('ALERT_AFTER_MINUTES',30));
  const ackHours = Number(getSetting_('MANAGER_ACK_SLA_HOURS',2));
  const leadHours = Number(getSetting_('LEADERSHIP_AFTER_HOURS',4));
  if (!managerEmail || managerEmail.includes('replace-with')) return;

  for (let r=1;r<data.length;r++) {
    const v = data[r];
    const cycleId = String(v[0] || '');
    if (!cycleId || String(v[5]) === 'Completed') continue;
    const due = parseDate_(v[4]);
    if (!due || now <= due) continue;
    const overdueHours = (now-due)/3600000;
    const acked = v[10] === true;
    const managerSent = eventExists_(cycleId,'MANAGER_ALERT');
    const leadSent = eventExists_(cycleId,'LEADERSHIP_ESCALATION');

    if (overdueHours >= alertMins/60 && !managerSent) {
      const subject = '[Action required] Overdue task: ' + v[2];
      const body = 'Task: '+v[2]+'\nEmployee: '+v[3]+'\nDue: '+due+
        '\nCycle: '+cycleId+'\nProof required: '+v[6]+
        '\nPlease review the pending task and acknowledge it in Employee_Dashboard column K.';
      MailApp.sendEmail(managerEmail, subject, body);
      logEvent_(cycleId,v,'MANAGER_ALERT',managerEmail,'First alert after due-time grace period.');
    }

    const managerAlertAt = eventTime_(cycleId,'MANAGER_ALERT');
    const managerAckExpired = managerAlertAt && !acked && (now-managerAlertAt)/3600000 >= ackHours;
    const taskExpired = overdueHours >= leadHours;
    if (!leadSent && leadershipEmail && (managerAckExpired || taskExpired)) {
      const reason = managerAckExpired ? 'Manager acknowledgement SLA missed' : 'Task unresolved beyond leadership SLA';
      const subject = '[Escalation] Unresolved task: ' + v[2];
      const body = 'Escalation reason: '+reason+'\nTask: '+v[2]+'\nEmployee: '+v[3]+
        '\nDue: '+due+'\nOverdue hours: '+overdueHours.toFixed(1)+
        '\nManager acknowledged: '+(acked?'Yes':'No')+'\nCycle: '+cycleId+
        '\nPlease review and assign action.';
      MailApp.sendEmail(leadershipEmail, subject, body);
      logEvent_(cycleId,v,'LEADERSHIP_ESCALATION',leadershipEmail,reason);
    }
  }
}

function refreshManagerDashboard_() {
  const ss = SpreadsheetApp.getActive();
  const emp = ss.getSheetByName(SH.EMP);
  const mgr = ss.getSheetByName(SH.MGR);
  const rows = emp.getDataRange().getValues();
  const out = [];
  const now = new Date();
  for (let i=1;i<rows.length;i++) {
    const v=rows[i];
    if (!v[0] || String(v[5]) === 'Completed') continue;
    const due=parseDate_(v[4]);
    const hrs=due && now>due ? (now-due)/3600000 : 0;
    out.push([v[0],v[1],v[2],v[3],v[4],v[5],Number(hrs.toFixed(1)),v[6],v[7],v[10],v[11]]);
  }
  if (mgr.getLastRow()>1) mgr.getRange(2,1,mgr.getLastRow()-1,11).clearContent();
  if (out.length) mgr.getRange(2,1,out.length,11).setValues(out);
}

function logEvent_(cycleId,v,type,recipient,details) {
  const sh=SpreadsheetApp.getActive().getSheetByName(SH.ESC);
  const eventId=cycleId+'|'+type;
  if (findInColumn_(sh,1,eventId)) return;
  sh.appendRow([eventId,cycleId,v[1],v[2],v[3],type,new Date(),recipient,details]);
}
function eventExists_(cycleId,type) {
  return !!findInColumn_(SpreadsheetApp.getActive().getSheetByName(SH.ESC),1,cycleId+'|'+type);
}
function eventTime_(cycleId,type) {
  const sh=SpreadsheetApp.getActive().getSheetByName(SH.ESC);
  const d=sh.getDataRange().getValues();
  for(let i=1;i<d.length;i++) if(String(d[i][0])===cycleId+'|'+type) return parseDate_(d[i][6]);
  return null;
}
function findInColumn_(sh,col,value) {
  if(sh.getLastRow()<2) return false;
  const found=sh.getRange(2,col,sh.getLastRow()-1,1).createTextFinder(String(value)).matchEntireCell(true).findNext();
  return !!found;
}
function getSetting_(key, fallback) {
  const sh=SpreadsheetApp.getActive().getSheetByName(SH.SETTINGS);
  const d=sh.getDataRange().getValues();
  for(let i=1;i<d.length;i++) if(String(d[i][0])===key) {
    const val=d[i][1];
    if(typeof fallback==='boolean') return String(val).toLowerCase()==='true';
    return val === '' ? fallback : val;
  }
  return fallback;
}
function headerMap_(headers) {
  const o={}; headers.forEach((h,i)=>o[String(h).trim()]=i); return o;
}
function parseDate_(v) {
  if(v instanceof Date && !isNaN(v)) return v;
  if(!v) return null;
  const d=new Date(v);
  return isNaN(d) ? null : d;
}
function makeCycleId_(taskId,due) {
  return taskId+'|'+Utilities.formatDate(due,Session.getScriptTimeZone(),'yyyyMMdd-HHmm');
}
