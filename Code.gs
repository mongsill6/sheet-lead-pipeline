/**
 * sheet-lead-pipeline - Code.gs
 * Google Sheets 기반 리드 관리 파이프라인
 * 캡처 → 연락 → 미팅 → 제안 → 전환
 */

// ============================================================
// 메뉴 & 초기화
// ============================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🎯 리드 파이프라인')
    .addItem('리드 추가', 'showAddLeadSidebar')
    .addItem('상태 변경', 'showChangeStatusSidebar')
    .addSeparator()
    .addItem('대시보드 새로고침', 'refreshDashboard')
    .addItem('팔로업 리마인더 발송', 'sendFollowupReminders')
    .addSeparator()
    .addItem('초기 설정', 'initializeSheet')
    .addToUi();
}

function initializeSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 리드 시트
  let leadSheet = ss.getSheetByName(CONFIG.SHEET_LEADS);
  if (!leadSheet) {
    leadSheet = ss.insertSheet(CONFIG.SHEET_LEADS);
  }
  leadSheet.getRange(1, 1, 1, CONFIG.HEADERS.length).setValues([CONFIG.HEADERS]);
  leadSheet.getRange(1, 1, 1, CONFIG.HEADERS.length)
    .setBackground('#4285f4').setFontColor('#ffffff').setFontWeight('bold');
  leadSheet.setFrozenRows(1);

  // 대시보드 시트
  let dashSheet = ss.getSheetByName(CONFIG.SHEET_DASHBOARD);
  if (!dashSheet) {
    dashSheet = ss.insertSheet(CONFIG.SHEET_DASHBOARD);
  }

  refreshDashboard();
  SpreadsheetApp.getUi().alert('✅ 초기 설정이 완료되었습니다!');
}

// ============================================================
// 리드 CRUD
// ============================================================

function addLead(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_LEADS);
  if (!sheet) throw new Error('리드 시트가 없습니다. 초기 설정을 먼저 실행하세요.');

  const lastRow = sheet.getLastRow();
  const id = 'L-' + String(lastRow).padStart(4, '0');
  const now = new Date();
  const score = calculateScore(data);
  const nextFollowup = getNextFollowupDate(data.stage || '캡처');

  const row = [
    id,
    data.name || '',
    data.email || '',
    data.phone || '',
    data.company || '',
    data.source || '기타',
    data.stage || '캡처',
    score,
    data.budget || 3,
    data.engagement || 3,
    data.timeline || 3,
    data.fit || 3,
    data.notes || '',
    now,
    now,
    nextFollowup,
    data.owner || Session.getActiveUser().getEmail()
  ];

  sheet.appendRow(row);
  return { success: true, id: id, score: score };
}

function updateLeadStage(leadId, newStage) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_LEADS);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][CONFIG.COLUMNS.ID - 1] === leadId) {
      const row = i + 1;
      sheet.getRange(row, CONFIG.COLUMNS.STAGE).setValue(newStage);
      sheet.getRange(row, CONFIG.COLUMNS.UPDATED).setValue(new Date());
      const nextFollowup = getNextFollowupDate(newStage);
      sheet.getRange(row, CONFIG.COLUMNS.NEXT_FOLLOWUP).setValue(nextFollowup);
      return { success: true, stage: newStage };
    }
  }
  return { success: false, error: '리드를 찾을 수 없습니다: ' + leadId };
}

function getLeads() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_LEADS);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

// ============================================================
// 리드 스코어링
// ============================================================

function calculateScore(data) {
  const w = CONFIG.SCORE_WEIGHTS;
  const sourceScore = CONFIG.SOURCE_SCORES[data.source] || 40;
  const budget = ((data.budget || 3) / 5) * 100;
  const engagement = ((data.engagement || 3) / 5) * 100;
  const timeline = ((data.timeline || 3) / 5) * 100;
  const fit = ((data.fit || 3) / 5) * 100;

  const total = Math.round(
    (sourceScore * w.source +
     engagement * w.engagement +
     budget * w.budget +
     timeline * w.timeline +
     fit * w.fit) / 100
  );

  return Math.min(100, Math.max(0, total));
}

function recalculateAllScores() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_LEADS);
  if (!sheet || sheet.getLastRow() < 2) return;

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const score = calculateScore({
      source: row[CONFIG.COLUMNS.SOURCE - 1],
      budget: row[CONFIG.COLUMNS.BUDGET - 1],
      engagement: row[CONFIG.COLUMNS.ENGAGEMENT - 1],
      timeline: row[CONFIG.COLUMNS.TIMELINE - 1],
      fit: row[CONFIG.COLUMNS.FIT - 1]
    });
    sheet.getRange(i + 1, CONFIG.COLUMNS.SCORE).setValue(score);
  }
}

// ============================================================
// 팔로업 리마인더
// ============================================================

function getNextFollowupDate(stage) {
  const days = CONFIG.FOLLOWUP_DAYS[stage];
  if (!days) return '';
  const date = new Date();
  date.setDate(date.getDate() + days);
  return date;
}

function sendFollowupReminders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_LEADS);
  if (!sheet || sheet.getLastRow() < 2) return;

  const data = sheet.getDataRange().getValues();
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  let sent = 0;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const stage = row[CONFIG.COLUMNS.STAGE - 1];
    if (stage === '전환' || stage === '실패') continue;

    const followup = row[CONFIG.COLUMNS.NEXT_FOLLOWUP - 1];
    if (!followup) continue;

    const followupDate = new Date(followup);
    followupDate.setHours(0, 0, 0, 0);

    if (followupDate <= today) {
      const owner = row[CONFIG.COLUMNS.OWNER - 1];
      const leadName = row[CONFIG.COLUMNS.NAME - 1];
      const leadId = row[CONFIG.COLUMNS.ID - 1];

      if (owner) {
        const subject = `🔔 팔로업 리마인더: ${leadName} (${leadId})`;
        const body = [
          `리드: ${leadName} (${leadId})`,
          `회사: ${row[CONFIG.COLUMNS.COMPANY - 1]}`,
          `현재 단계: ${stage}`,
          `점수: ${row[CONFIG.COLUMNS.SCORE - 1]}`,
          `메모: ${row[CONFIG.COLUMNS.NOTES - 1]}`,
          '',
          `스프레드시트: ${ss.getUrl()}`
        ].join('\n');

        try {
          MailApp.sendEmail(owner, subject, body);
          sent++;

          // 다음 팔로업 날짜 갱신
          const nextDate = getNextFollowupDate(stage);
          if (nextDate) {
            sheet.getRange(i + 1, CONFIG.COLUMNS.NEXT_FOLLOWUP).setValue(nextDate);
          }
        } catch (e) {
          Logger.log('이메일 발송 실패: ' + owner + ' - ' + e.message);
        }
      }
    }
  }

  if (sent > 0) {
    SpreadsheetApp.getUi().alert(`📧 ${sent}건의 팔로업 리마인더를 발송했습니다.`);
  } else {
    SpreadsheetApp.getUi().alert('오늘 팔로업할 리드가 없습니다.');
  }
}

// ============================================================
// 대시보드
// ============================================================

function refreshDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const leadSheet = ss.getSheetByName(CONFIG.SHEET_LEADS);
  let dashSheet = ss.getSheetByName(CONFIG.SHEET_DASHBOARD);
  if (!dashSheet) dashSheet = ss.insertSheet(CONFIG.SHEET_DASHBOARD);
  dashSheet.clear();

  if (!leadSheet || leadSheet.getLastRow() < 2) {
    dashSheet.getRange('A1').setValue('리드 데이터가 없습니다.');
    return;
  }

  const data = leadSheet.getDataRange().getValues().slice(1);
  const stages = CONFIG.STAGES;
  const sources = CONFIG.SOURCES;

  // --- 퍼널 요약 ---
  dashSheet.getRange('A1').setValue('📊 파이프라인 퍼널').setFontSize(14).setFontWeight('bold');

  dashSheet.getRange('A3:D3').setValues([['단계', '리드 수', '비율(%)', '전환율(%)']]);
  dashSheet.getRange('A3:D3').setBackground('#34a853').setFontColor('#fff').setFontWeight('bold');

  const stageCounts = {};
  stages.forEach(s => stageCounts[s] = 0);
  data.forEach(row => {
    const stage = row[CONFIG.COLUMNS.STAGE - 1];
    if (stageCounts.hasOwnProperty(stage)) stageCounts[stage]++;
  });

  const total = data.length;
  let prevCount = total;

  stages.forEach((stage, idx) => {
    const count = stageCounts[stage];
    const pct = total > 0 ? Math.round(count / total * 100) : 0;
    const convRate = prevCount > 0 ? Math.round(count / prevCount * 100) : 0;
    dashSheet.getRange(4 + idx, 1, 1, 4).setValues([[stage, count, pct, idx === 0 ? '-' : convRate]]);
    if (stage !== '실패') prevCount = count > 0 ? count : prevCount;
  });

  // --- 소스별 분석 ---
  const sourceRow = 4 + stages.length + 2;
  dashSheet.getRange(sourceRow, 1).setValue('📈 소스별 리드 분석').setFontSize(14).setFontWeight('bold');
  dashSheet.getRange(sourceRow + 1, 1, 1, 4).setValues([['소스', '리드 수', '평균 점수', '전환 수']]);
  dashSheet.getRange(sourceRow + 1, 1, 1, 4).setBackground('#4285f4').setFontColor('#fff').setFontWeight('bold');

  sources.forEach((source, idx) => {
    const sourceLeads = data.filter(r => r[CONFIG.COLUMNS.SOURCE - 1] === source);
    const count = sourceLeads.length;
    const avgScore = count > 0
      ? Math.round(sourceLeads.reduce((sum, r) => sum + (r[CONFIG.COLUMNS.SCORE - 1] || 0), 0) / count)
      : 0;
    const converted = sourceLeads.filter(r => r[CONFIG.COLUMNS.STAGE - 1] === '전환').length;
    dashSheet.getRange(sourceRow + 2 + idx, 1, 1, 4).setValues([[source, count, avgScore, converted]]);
  });

  // --- 요약 통계 ---
  const summaryRow = sourceRow + 2 + sources.length + 2;
  dashSheet.getRange(summaryRow, 1).setValue('🏆 요약').setFontSize(14).setFontWeight('bold');

  const totalLeads = data.length;
  const convertedLeads = stageCounts['전환'] || 0;
  const failedLeads = stageCounts['실패'] || 0;
  const activeLeads = totalLeads - convertedLeads - failedLeads;
  const avgScore = totalLeads > 0
    ? Math.round(data.reduce((sum, r) => sum + (r[CONFIG.COLUMNS.SCORE - 1] || 0), 0) / totalLeads)
    : 0;
  const conversionRate = totalLeads > 0 ? Math.round(convertedLeads / totalLeads * 100) : 0;

  const summary = [
    ['전체 리드', totalLeads],
    ['활성 리드', activeLeads],
    ['전환 완료', convertedLeads],
    ['실패/이탈', failedLeads],
    ['전체 전환율', conversionRate + '%'],
    ['평균 점수', avgScore]
  ];
  dashSheet.getRange(summaryRow + 1, 1, summary.length, 2).setValues(summary);

  // 열 너비 조정
  dashSheet.setColumnWidth(1, 150);
  dashSheet.setColumnWidth(2, 100);
  dashSheet.setColumnWidth(3, 100);
  dashSheet.setColumnWidth(4, 100);

  SpreadsheetApp.flush();
}

// ============================================================
// HTML 사이드바
// ============================================================

function showAddLeadSidebar() {
  const html = HtmlService.createHtmlOutput(getAddLeadHtml())
    .setTitle('리드 추가')
    .setWidth(350);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showChangeStatusSidebar() {
  const html = HtmlService.createHtmlOutput(getChangeStatusHtml())
    .setTitle('상태 변경')
    .setWidth(350);
  SpreadsheetApp.getUi().showSidebar(html);
}

function getAddLeadHtml() {
  const sourceOptions = CONFIG.SOURCES.map(s => `<option value="${s}">${s}</option>`).join('');

  return `<!DOCTYPE html>
<html>
<head>
<style>
  body { font-family: 'Google Sans', Arial, sans-serif; padding: 16px; background: #fafafa; }
  h2 { color: #1a73e8; margin-bottom: 16px; }
  label { display: block; margin-top: 12px; font-weight: 500; color: #333; font-size: 13px; }
  input, select, textarea { width: 100%; padding: 8px; margin-top: 4px; border: 1px solid #ddd;
    border-radius: 6px; font-size: 14px; box-sizing: border-box; }
  input:focus, select:focus, textarea:focus { border-color: #1a73e8; outline: none; }
  .score-group { display: flex; gap: 8px; }
  .score-group div { flex: 1; }
  .score-group label { font-size: 11px; }
  button { margin-top: 20px; width: 100%; padding: 12px; background: #1a73e8; color: white;
    border: none; border-radius: 6px; font-size: 15px; cursor: pointer; font-weight: 500; }
  button:hover { background: #1557b0; }
  .msg { margin-top: 12px; padding: 10px; border-radius: 6px; font-size: 13px; }
  .success { background: #e6f4ea; color: #137333; }
  .error { background: #fce8e6; color: #c5221f; }
</style>
</head>
<body>
  <h2>🎯 새 리드 추가</h2>
  <label>이름 *</label><input id="name" required>
  <label>이메일</label><input id="email" type="email">
  <label>전화번호</label><input id="phone">
  <label>회사</label><input id="company">
  <label>소스</label><select id="source">${sourceOptions}</select>
  <div class="score-group">
    <div><label>예산(1-5)</label><input id="budget" type="number" min="1" max="5" value="3"></div>
    <div><label>참여도(1-5)</label><input id="engagement" type="number" min="1" max="5" value="3"></div>
  </div>
  <div class="score-group">
    <div><label>시급성(1-5)</label><input id="timeline" type="number" min="1" max="5" value="3"></div>
    <div><label>적합도(1-5)</label><input id="fit" type="number" min="1" max="5" value="3"></div>
  </div>
  <label>메모</label><textarea id="notes" rows="3"></textarea>
  <button onclick="submitLead()">추가</button>
  <div id="msg"></div>
  <script>
    function submitLead() {
      const data = {
        name: document.getElementById('name').value,
        email: document.getElementById('email').value,
        phone: document.getElementById('phone').value,
        company: document.getElementById('company').value,
        source: document.getElementById('source').value,
        budget: parseInt(document.getElementById('budget').value),
        engagement: parseInt(document.getElementById('engagement').value),
        timeline: parseInt(document.getElementById('timeline').value),
        fit: parseInt(document.getElementById('fit').value),
        notes: document.getElementById('notes').value
      };
      if (!data.name) { showMsg('이름을 입력하세요.', 'error'); return; }
      google.script.run.withSuccessHandler(function(r) {
        showMsg('✅ 리드 추가 완료! ID: ' + r.id + ' (점수: ' + r.score + ')', 'success');
        document.getElementById('name').value = '';
        document.getElementById('email').value = '';
        document.getElementById('phone').value = '';
        document.getElementById('company').value = '';
        document.getElementById('notes').value = '';
      }).withFailureHandler(function(e) {
        showMsg('❌ ' + e.message, 'error');
      }).addLead(data);
    }
    function showMsg(text, type) {
      const el = document.getElementById('msg');
      el.className = 'msg ' + type;
      el.textContent = text;
    }
  </script>
</body>
</html>`;
}

function getChangeStatusHtml() {
  const stageOptions = CONFIG.STAGES.map(s => `<option value="${s}">${s}</option>`).join('');

  return `<!DOCTYPE html>
<html>
<head>
<style>
  body { font-family: 'Google Sans', Arial, sans-serif; padding: 16px; background: #fafafa; }
  h2 { color: #1a73e8; margin-bottom: 16px; }
  label { display: block; margin-top: 12px; font-weight: 500; color: #333; font-size: 13px; }
  input, select { width: 100%; padding: 8px; margin-top: 4px; border: 1px solid #ddd;
    border-radius: 6px; font-size: 14px; box-sizing: border-box; }
  button { margin-top: 20px; width: 100%; padding: 12px; background: #34a853; color: white;
    border: none; border-radius: 6px; font-size: 15px; cursor: pointer; font-weight: 500; }
  button:hover { background: #2d8f47; }
  .msg { margin-top: 12px; padding: 10px; border-radius: 6px; font-size: 13px; }
  .success { background: #e6f4ea; color: #137333; }
  .error { background: #fce8e6; color: #c5221f; }
  .lead-list { margin-top: 16px; max-height: 300px; overflow-y: auto; }
  .lead-item { padding: 8px; border: 1px solid #eee; border-radius: 6px; margin-bottom: 6px;
    cursor: pointer; background: white; }
  .lead-item:hover { background: #e8f0fe; }
  .lead-item .id { font-weight: bold; color: #1a73e8; }
  .lead-item .stage { font-size: 12px; color: #666; }
</style>
</head>
<body>
  <h2>🔄 상태 변경</h2>
  <label>리드 ID</label><input id="leadId" placeholder="예: L-0001">
  <label>새 단계</label><select id="newStage">${stageOptions}</select>
  <button onclick="changeStatus()">변경</button>
  <div id="msg"></div>
  <hr style="margin-top:20px">
  <h3 style="color:#333">활성 리드 목록</h3>
  <div id="leadList" class="lead-list">로딩 중...</div>
  <script>
    function changeStatus() {
      const leadId = document.getElementById('leadId').value.trim();
      const newStage = document.getElementById('newStage').value;
      if (!leadId) { showMsg('리드 ID를 입력하세요.', 'error'); return; }
      google.script.run.withSuccessHandler(function(r) {
        if (r.success) {
          showMsg('✅ ' + leadId + ' → ' + r.stage, 'success');
          loadLeads();
        } else {
          showMsg('❌ ' + r.error, 'error');
        }
      }).withFailureHandler(function(e) {
        showMsg('❌ ' + e.message, 'error');
      }).updateLeadStage(leadId, newStage);
    }
    function showMsg(text, type) {
      const el = document.getElementById('msg');
      el.className = 'msg ' + type;
      el.textContent = text;
    }
    function loadLeads() {
      google.script.run.withSuccessHandler(function(leads) {
        const el = document.getElementById('leadList');
        if (!leads || leads.length === 0) { el.innerHTML = '리드가 없습니다.'; return; }
        el.innerHTML = leads.filter(l => l['단계'] !== '전환' && l['단계'] !== '실패')
          .map(l => '<div class="lead-item" onclick="document.getElementById(\\'leadId\\').value=\\'' + l['ID'] + '\\'">' +
            '<span class="id">' + l['ID'] + '</span> ' + l['이름'] +
            (l['회사'] ? ' (' + l['회사'] + ')' : '') +
            '<br><span class="stage">' + l['단계'] + ' | 점수: ' + l['점수'] + '</span></div>'
          ).join('');
      }).getLeads();
    }
    loadLeads();
  </script>
</body>
</html>`;
}

// ============================================================
// 트리거 설정 (일일 팔로업 체크)
// ============================================================

function createDailyTrigger() {
  // 기존 트리거 삭제
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'sendFollowupReminders') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('sendFollowupReminders')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();

  SpreadsheetApp.getUi().alert('✅ 매일 오전 9시에 팔로업 리마인더가 발송됩니다.');
}
