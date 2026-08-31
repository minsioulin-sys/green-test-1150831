const SHEET_RECORDS = '作答紀錄';
const SHEET_STUDENTS = '學生總覽';
const SHEET_CLASSES = '班級分析';

const RECORD_HEADERS = [
  '時間','班級','學號','姓名','測驗次數','題數','成績','答對','答錯',
  '第一科正確率','第二科正確率','第三科正確率','第四科正確率',
  '較弱章節','錯題ID',
  '第一科答對','第一科題數','第二科答對','第二科題數',
  '第三科答對','第三科題數','第四科答對','第四科題數',
  '科目統計JSON','章節統計JSON','題目統計JSON'
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('測驗後台')
    .addItem('初始化／整理三頁後台', 'setupBackend')
    .addItem('重建學生總覽與班級分析', 'rebuildDashboard')
    .addToUi();
}

function doGet() {
  return ContentService.createTextOutput('CYUT_GREEN_QUIZ_BACKEND_OK');
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (!p.className || !p.studentId || !p.studentName) {
    return ContentService.createTextOutput('MISSING_REQUIRED_FIELDS');
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const ss = getSpreadsheet_();
    if (!ss) throw new Error('SPREADSHEET_NOT_CONFIGURED');
    ensureBackendSheets_(ss);
    const sh = ss.getSheetByName(SHEET_RECORDS);

    const subjectStats = safeJson_(p.subjectStats, {});
    const chapterStats = safeJson_(p.chapterStats, {});
    const questionStats = safeJson_(p.questionStats, []);

    const s1 = subjectStats['1'] || {correct:0,total:0};
    const s2 = subjectStats['2'] || {correct:0,total:0};
    const s3 = subjectStats['3'] || {correct:0,total:0};
    const s4 = subjectStats['4'] || {correct:0,total:0};

    sh.appendRow([
      new Date(), clean_(p.className), clean_(p.studentId), clean_(p.studentName),
      num_(p.sessionNo), num_(p.total), num_(p.score), num_(p.correct), num_(p.wrong),
      rateText_(s1.correct,s1.total), rateText_(s2.correct,s2.total), rateText_(s3.correct,s3.total), rateText_(s4.correct,s4.total),
      clean_(p.weakChapters), clean_(p.wrongIds),
      num_(s1.correct), num_(s1.total), num_(s2.correct), num_(s2.total),
      num_(s3.correct), num_(s3.total), num_(s4.correct), num_(s4.total),
      JSON.stringify(subjectStats), JSON.stringify(chapterStats), JSON.stringify(questionStats)
    ]);

    rebuildDashboard_(ss);
    return ContentService.createTextOutput('OK');
  } catch (err) {
    console.error(err);
    return ContentService.createTextOutput('ERROR');
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function setupBackend() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('請從綁定的 Google 試算表執行初始化。');
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  ensureBackendSheets_(ss);
  rebuildDashboard_(ss);
  SpreadsheetApp.getActive().toast('三頁式測驗後台已完成初始化', '綠領人才衝刺測驗', 5);
}

function rebuildDashboard() {
  const ss = getSpreadsheet_();
  if (!ss) throw new Error('尚未初始化後台。請先執行 setupBackend。');
  ensureBackendSheets_(ss);
  rebuildDashboard_(ss);
  SpreadsheetApp.getActive().toast('學生總覽與班級分析已更新', '綠領人才衝刺測驗', 5);
}


function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  return active || null;
}

function ensureBackendSheets_(ss) {
  let records = ss.getSheetByName(SHEET_RECORDS);
  if (!records) records = ss.insertSheet(SHEET_RECORDS);
  let students = ss.getSheetByName(SHEET_STUDENTS);
  if (!students) students = ss.insertSheet(SHEET_STUDENTS);
  let classes = ss.getSheetByName(SHEET_CLASSES);
  if (!classes) classes = ss.insertSheet(SHEET_CLASSES);

  if (records.getLastRow() === 0) {
    records.getRange(1,1,1,RECORD_HEADERS.length).setValues([RECORD_HEADERS]);
  } else {
    const current = records.getRange(1,1,1,Math.max(records.getLastColumn(), RECORD_HEADERS.length)).getValues()[0];
    RECORD_HEADERS.forEach((h,i)=>{ if (current[i] !== h) records.getRange(1,i+1).setValue(h); });
  }
  styleRecordSheet_(records);
}

function rebuildDashboard_(ss) {
  const records = ss.getSheetByName(SHEET_RECORDS);
  const studentsSheet = ss.getSheetByName(SHEET_STUDENTS);
  const classesSheet = ss.getSheetByName(SHEET_CLASSES);
  const values = records.getDataRange().getValues();

  const studentMap = {};
  const classMap = {};

  for (let r=1; r<values.length; r++) {
    const row = values[r];
    if (!row[1] || !row[2]) continue;
    const rec = rowToRecord_(row);
    aggregateStudent_(studentMap, rec);
    aggregateClass_(classMap, rec);
  }

  writeStudentSummary_(studentsSheet, studentMap);
  writeClassAnalysis_(classesSheet, classMap);
}

function rowToRecord_(row) {
  return {
    time: row[0] instanceof Date ? row[0] : new Date(row[0]),
    className: String(row[1] || ''), studentId: String(row[2] || ''), studentName: String(row[3] || ''),
    sessionNo: num_(row[4]), total: num_(row[5]), score: num_(row[6]), correct: num_(row[7]), wrong: num_(row[8]),
    weakChapters: String(row[13] || ''), wrongIds: String(row[14] || ''),
    subjectStats: safeJson_(row[23], {}), chapterStats: safeJson_(row[24], {}), questionStats: safeJson_(row[25], [])
  };
}

function aggregateStudent_(map, rec) {
  const key = rec.className + '||' + rec.studentId;
  if (!map[key]) map[key] = {
    className:rec.className, studentId:rec.studentId, studentName:rec.studentName,
    attempts:0, scoreSum:0, maxScore:-1, latestScore:0, latestTime:new Date(0),
    subjects:{}, chapters:{}
  };
  const x = map[key];
  x.attempts++; x.scoreSum += rec.score; x.maxScore = Math.max(x.maxScore, rec.score);
  if (rec.time >= x.latestTime) { x.latestTime = rec.time; x.latestScore = rec.score; x.studentName = rec.studentName; }
  mergeCounts_(x.subjects, rec.subjectStats);
  mergeCounts_(x.chapters, rec.chapterStats);
}

function aggregateClass_(map, rec) {
  const key = rec.className;
  if (!map[key]) map[key] = {
    className:rec.className, students:{}, attempts:0, scoreSum:0, maxScore:-1, minScore:101, latestTime:new Date(0),
    subjects:{}, chapters:{}, questions:{}
  };
  const x = map[key];
  x.students[rec.studentId] = true; x.attempts++; x.scoreSum += rec.score;
  x.maxScore = Math.max(x.maxScore, rec.score); x.minScore = Math.min(x.minScore, rec.score);
  if (rec.time > x.latestTime) x.latestTime = rec.time;
  mergeCounts_(x.subjects, rec.subjectStats);
  mergeCounts_(x.chapters, rec.chapterStats);
  (Array.isArray(rec.questionStats) ? rec.questionStats : []).forEach(q=>{
    if (!q || !q.id) return;
    if (!x.questions[q.id]) x.questions[q.id] = {id:q.id,subject:q.subject||'',chapter:q.chapter||'',chapterName:q.chapterName||'',topic:q.topic||'',attempts:0,correct:0,wrong:0};
    const z=x.questions[q.id]; z.attempts++; if (q.correct) z.correct++; else z.wrong++;
  });
}

function mergeCounts_(target, incoming) {
  Object.keys(incoming || {}).forEach(k=>{
    const v = incoming[k] || {};
    if (!target[k]) target[k] = {correct:0,total:0,name:v.name||''};
    target[k].correct += num_(v.correct);
    target[k].total += num_(v.total);
    if (v.name) target[k].name = v.name;
  });
}

function writeStudentSummary_(sh, map) {
  sh.clear();
  const headers = ['班級','學號','姓名','測驗次數','最新成績','最高成績','平均成績','最近測驗','第一科累計正確率','第二科累計正確率','第三科累計正確率','第四科累計正確率','目前較弱章節'];
  const rows = Object.values(map).sort((a,b)=>a.className.localeCompare(b.className,'zh-Hant') || a.studentId.localeCompare(b.studentId,'zh-Hant')).map(x=>{
    const weak = weakestChapters_(x.chapters,3);
    return [
      x.className,x.studentId,x.studentName,x.attempts,x.latestScore,x.maxScore,round1_(x.scoreSum/x.attempts),x.latestTime,
      statRate_(x.subjects['1']),statRate_(x.subjects['2']),statRate_(x.subjects['3']),statRate_(x.subjects['4']),weak
    ];
  });
  sh.getRange(1,1,1,headers.length).setValues([headers]);
  if (rows.length) sh.getRange(2,1,rows.length,headers.length).setValues(rows);
  styleSummarySheet_(sh, headers.length, rows.length+1);
  if (rows.length) {
    sh.getRange(2,9,rows.length,4).setNumberFormat('0.0%');
    sh.getRange(2,8,rows.length,1).setNumberFormat('yyyy/mm/dd hh:mm');
  }
}

function writeClassAnalysis_(sh, map) {
  sh.clear();
  const classes = Object.values(map).sort((a,b)=>a.className.localeCompare(b.className,'zh-Hant'));

  sh.getRange('A1').setValue('班級摘要').setFontWeight('bold').setFontSize(14);
  const h1 = ['班級','已測驗學生數','總測驗次數','平均成績','最高成績','最低成績','最近測驗','第一科正確率','第二科正確率','第三科正確率','第四科正確率','最弱科目'];
  sh.getRange(2,1,1,h1.length).setValues([h1]);
  const summaryRows = classes.map(x=>{
    const rates = ['1','2','3','4'].map(s=>({s,rate:statRate_(x.subjects[s])}));
    const valid = rates.filter(v=>v.rate!=='');
    valid.sort((a,b)=>a.rate-b.rate);
    const weak = valid.length ? '第'+valid[0].s+'科' : '';
    return [x.className,Object.keys(x.students).length,x.attempts,round1_(x.scoreSum/x.attempts),x.maxScore,x.minScore===101?'':x.minScore,x.latestTime,
      statRate_(x.subjects['1']),statRate_(x.subjects['2']),statRate_(x.subjects['3']),statRate_(x.subjects['4']),weak];
  });
  if (summaryRows.length) sh.getRange(3,1,summaryRows.length,h1.length).setValues(summaryRows);

  let row = 4 + summaryRows.length;
  sh.getRange(row,1).setValue('各章正確率').setFontWeight('bold').setFontSize(14); row++;
  const h2 = ['班級','章節','章名','作答題次','答對題次','正確率','狀況'];
  sh.getRange(row,1,1,h2.length).setValues([h2]); row++;
  const chapterRows=[];
  classes.forEach(x=>{
    Object.keys(x.chapters).sort((a,b)=>Number(a)-Number(b)).forEach(ch=>{
      const v=x.chapters[ch]; const rate=v.total ? v.correct/v.total : '';
      chapterRows.push([x.className,'第'+ch+'章',v.name||'',v.total,v.correct,rate,level_(rate)]);
    });
  });
  if (chapterRows.length) sh.getRange(row,1,chapterRows.length,h2.length).setValues(chapterRows);
  const chapterStart=row; row += chapterRows.length + 1;

  sh.getRange(row,1).setValue('全班常錯題').setFontWeight('bold').setFontSize(14); row++;
  const h3 = ['班級','排名','題號','科目','章節','考點','作答次數','答錯次數','正確率'];
  sh.getRange(row,1,1,h3.length).setValues([h3]); row++;
  const questionRows=[];
  classes.forEach(x=>{
    const top = Object.values(x.questions).filter(q=>q.attempts>0 && q.wrong>0)
      .sort((a,b)=>b.wrong-a.wrong || (a.correct/a.attempts)-(b.correct/b.attempts) || a.id.localeCompare(b.id))
      .slice(0,20);
    top.forEach((q,i)=>questionRows.push([x.className,i+1,q.id,q.subject?'第'+q.subject+'科':'','第'+q.chapter+'章',q.topic||'',q.attempts,q.wrong,q.attempts?q.correct/q.attempts:'']));
  });
  if (questionRows.length) sh.getRange(row,1,questionRows.length,h3.length).setValues(questionRows);

  styleClassSheet_(sh);
  if (summaryRows.length) {
    sh.getRange(3,8,summaryRows.length,4).setNumberFormat('0.0%');
    sh.getRange(3,7,summaryRows.length,1).setNumberFormat('yyyy/mm/dd hh:mm');
  }
  if (chapterRows.length) sh.getRange(chapterStart,6,chapterRows.length,1).setNumberFormat('0.0%');
  if (questionRows.length) sh.getRange(row,9,questionRows.length,1).setNumberFormat('0.0%');
}

function weakestChapters_(chapters, limit) {
  return Object.keys(chapters || {}).map(ch=>{
    const v=chapters[ch]; return {ch,name:v.name||'',rate:v.total?v.correct/v.total:1};
  }).sort((a,b)=>a.rate-b.rate || Number(a.ch)-Number(b.ch)).slice(0,limit)
    .map(x=>'第'+x.ch+'章 '+x.name+'（'+Math.round(x.rate*100)+'%）').join('；');
}

function statRate_(v) { return v && v.total ? v.correct/v.total : ''; }
function rateText_(c,t) { return t ? Math.round(c/t*100)+'%' : ''; }
function level_(rate) {
  if (rate==='') return '';
  if (rate < 0.6) return '重點加強';
  if (rate < 0.7) return '加強';
  if (rate < 0.8) return '尚可';
  return '良好';
}
function round1_(n) { return Math.round(Number(n || 0)*10)/10; }
function num_(v) { const n=Number(v); return isFinite(n)?n:0; }
function clean_(v) { return String(v == null ? '' : v).trim(); }
function safeJson_(v, fallback) { try { return (typeof v==='string' ? JSON.parse(v||'') : v) || fallback; } catch (_) { return fallback; } }

function styleRecordSheet_(sh) {
  sh.setFrozenRows(1);
  sh.getRange(1,1,1,RECORD_HEADERS.length).setFontWeight('bold').setBackground('#d9ead3');
  sh.getRange('A:A').setNumberFormat('yyyy/mm/dd hh:mm');
  sh.autoResizeColumns(1, Math.min(RECORD_HEADERS.length,15));
  sh.setColumnWidth(15,300);
  sh.hideColumns(16,11);
  if (!sh.getFilter() && sh.getLastRow() >= 1) sh.getRange(1,1,Math.max(sh.getLastRow(),1),15).createFilter();
}

function styleSummarySheet_(sh, cols, rows) {
  sh.setFrozenRows(1);
  sh.getRange(1,1,1,cols).setFontWeight('bold').setBackground('#d9ead3');
  if (rows>1) sh.getRange(1,1,rows,cols).setVerticalAlignment('middle');
  sh.autoResizeColumns(1, cols);
  sh.setColumnWidth(13,360);
  const rules=[];
  if (rows>1) {
    const scoreRange=sh.getRange(2,5,rows-1,3);
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(60).setBackground('#f4cccc').setRanges([scoreRange]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(60,69.999).setBackground('#fce5cd').setRanges([scoreRange]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(70,79.999).setBackground('#fff2cc').setRanges([scoreRange]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(90).setBackground('#d9ead3').setRanges([scoreRange]).build());
  }
  sh.setConditionalFormatRules(rules);
}

function styleClassSheet_(sh) {
  sh.setFrozenRows(2);
  sh.getDataRange().setVerticalAlignment('middle');
  const lastRow=sh.getLastRow();
  const lastCol=sh.getLastColumn();
  for (let r=1;r<=lastRow;r++) {
    const v=String(sh.getRange(r,1).getValue()||'');
    if (v==='班級摘要' || v==='各章正確率' || v==='全班常錯題') {
      sh.getRange(r,1,1,Math.max(lastCol,1)).setBackground('#b6d7a8').setFontWeight('bold');
    }
  }
  [2].forEach(r=>sh.getRange(r,1,1,12).setBackground('#d9ead3').setFontWeight('bold'));
  // 找另外兩組表頭
  for (let r=1;r<=lastRow;r++) {
    const v=String(sh.getRange(r,1).getValue()||'');
    if (v==='班級' && r!==2) sh.getRange(r,1,1,Math.max(7,sh.getLastColumn())).setBackground('#d9ead3').setFontWeight('bold');
  }
  sh.autoResizeColumns(1, Math.min(lastCol,12));
  if (lastCol>=6) sh.setColumnWidth(6,180);
}
