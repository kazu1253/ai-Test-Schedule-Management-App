const SHEET_DEFS = {
  ExamInfo: ['examId', 'examName', 'examDate', 'subject', 'dailyMinutes', 'createdAt'],
  UnderstandingLevel: ['examId', 'subject', 'unit', 'level', 'updatedAt'],
  Schedule: ['examId', 'date', 'subject', 'task', 'minutes', 'done'],
  Progress: ['examId', 'subject', 'done', 'total', 'updatedAt']
};

function doGet(e) {
  initSheets();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Exam Reverse Planner')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function initSheets() {
  const ss = getSpreadsheet();
  Object.keys(SHEET_DEFS).forEach(function(sheetName) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(SHEET_DEFS[sheetName]);
      sheet.getRange(1, 1, 1, SHEET_DEFS[sheetName].length)
        .setBackground('#1a1a2e')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  });
}

function getSheetData(sheetName) {
  initSheets();
  const sheet = getSpreadsheet().getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0].map(String);
  return values.slice(1).filter(function(row) {
    return row.some(function(v) { return v !== '' && v !== null; });
  }).map(function(row) {
    const obj = {};
    headers.forEach(function(header, index) {
      const value = row[index];
      obj[header] = value instanceof Date ? formatDate(value) : String(value === undefined || value === null ? '' : value);
    });
    return obj;
  });
}

function appendRow(sheetName, rowData) {
  initSheets();
  const sheet = getSpreadsheet().getSheetByName(sheetName);
  const headers = SHEET_DEFS[sheetName];
  sheet.appendRow(headers.map(function(header) {
    return rowData[header] === undefined || rowData[header] === null ? '' : rowData[header];
  }));
}

function clearSheetRowsForExam(sheetName, examId) {
  initSheets();
  const sheet = getSpreadsheet().getSheetByName(sheetName);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (String(values[i][0]) === String(examId)) {
      sheet.deleteRow(i + 2);
    }
  }
}

function recalcProgress(examId) {
  clearSheetRowsForExam('Progress', examId);
  const schedule = getSheetData('Schedule').filter(function(row) { return row.examId === String(examId); });
  const grouped = {};
  schedule.forEach(function(row) {
    if (!grouped[row.subject]) grouped[row.subject] = { done: 0, total: 0 };
    grouped[row.subject].total++;
    if (row.done === 'true') grouped[row.subject].done++;
  });
  const now = new Date().toISOString();
  Object.keys(grouped).forEach(function(subject) {
    appendRow('Progress', {
      examId: examId,
      subject: subject,
      done: grouped[subject].done,
      total: grouped[subject].total,
      updatedAt: now
    });
  });
}

function formatDate(date) {
  const d = new Date(date);
  const year = d.getFullYear();
  const month = ('0' + (d.getMonth() + 1)).slice(-2);
  const day = ('0' + d.getDate()).slice(-2);
  return year + '-' + month + '-' + day;
}

function saveExam(payload) {
  try {
    initSheets();
    if (!payload || !payload.examName || !payload.examDate || !payload.subjects || !payload.subjects.length) {
      throw new Error('試験名・試験日・科目を入力してください。');
    }
    const examId = 'exam_' + Date.now();
    const createdAt = new Date().toISOString();
    payload.subjects.forEach(function(subject) {
      appendRow('ExamInfo', {
        examId: examId,
        examName: payload.examName,
        examDate: payload.examDate,
        subject: subject.name,
        dailyMinutes: Number(subject.dailyMinutes || 30),
        createdAt: createdAt
      });
    });
    return { success: true, examId: examId };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function saveUnderstanding(payload) {
  try {
    initSheets();
    if (!payload || !payload.examId || !payload.subject) throw new Error('理解度の保存に必要な情報が不足しています。');
    const sheet = getSpreadsheet().getSheetByName('UnderstandingLevel');
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (let i = values.length - 1; i >= 0; i--) {
        if (String(values[i][0]) === String(payload.examId) && String(values[i][1]) === String(payload.subject)) {
          sheet.deleteRow(i + 2);
        }
      }
    }
    const now = new Date().toISOString();
    (payload.units || []).forEach(function(unit) {
      const unitName = unit.unitName || unit.unit || '';
      if (!unitName) return;
      appendRow('UnderstandingLevel', {
        examId: payload.examId,
        subject: payload.subject,
        unit: unitName,
        level: Number(unit.level || 3),
        updatedAt: now
      });
    });
    return { success: true };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function generateSchedule(examId) {
  try {
    initSheets();
    const examRows = getSheetData('ExamInfo').filter(function(row) { return row.examId === String(examId); });
    if (!examRows.length) throw new Error('試験情報が見つかりません。');
    const examDate = examRows[0].examDate;
    const subjects = examRows.map(function(row) {
      return { name: row.subject, dailyMinutes: Number(row.dailyMinutes || 30) };
    });
    const understanding = getSheetData('UnderstandingLevel').filter(function(row) { return row.examId === String(examId); });
    const unitsBySubject = {};
    subjects.forEach(function(subject) {
      unitsBySubject[subject.name] = understanding
        .filter(function(row) { return row.subject === subject.name; })
        .map(function(row) { return { unit: row.unit, level: Number(row.level || 3) }; })
        .sort(function(a, b) { return a.level - b.level; });
    });

    const weakness = {};
    let totalWeakness = 0;
    subjects.forEach(function(subject) {
      const units = unitsBySubject[subject.name];
      const score = Math.max(1, units.reduce(function(sum, unit) { return sum + Math.max(0, 5 - unit.level); }, 0));
      weakness[subject.name] = score;
      totalWeakness += score;
    });

    clearSheetRowsForExam('Schedule', examId);
    clearSheetRowsForExam('Progress', examId);

    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const end = new Date(examDate + 'T00:00:00');
    end.setDate(end.getDate() - 1);
    if (end < today) throw new Error('試験日は今日より後の日付を指定してください。');

    let taskCount = 0;
    let totalDays = 0;
    for (let date = new Date(today), d = 0; date <= end; date.setDate(date.getDate() + 1), d++) {
      const remainingDays = Math.ceil((new Date(examDate + 'T00:00:00') - date) / 86400000);
      const ratio = getWeaknessRatio(remainingDays);
      const isReview = ratio === null;
      subjects.forEach(function(subject) {
        let minutes = subject.dailyMinutes;
        if (!isReview && subjects.length > 1) {
          const equalShare = subject.dailyMinutes * (1 - ratio);
          const weakShare = subject.dailyMinutes * ratio * (weakness[subject.name] / totalWeakness) * subjects.length;
          minutes = equalShare + weakShare;
        }
        minutes = Math.max(30, Math.round(minutes / 30) * 30);
        const task = isReview ? '【総復習】全範囲の重要ポイントを最終確認' : buildTaskText(subject.name, unitsBySubject[subject.name], d);
        appendRow('Schedule', {
          examId: examId,
          date: formatDate(date),
          subject: subject.name,
          task: task,
          minutes: minutes,
          done: 'false'
        });
        taskCount++;
      });
      totalDays++;
    }
    recalcProgress(examId);
    return { success: true, totalDays: totalDays, taskCount: taskCount, examDate: examDate };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function getWeaknessRatio(remainingDays) {
  if (remainingDays >= 8) return 0.4;
  if (remainingDays >= 5) return 0.5;
  if (remainingDays >= 3) return 0.6;
  return null;
}

function buildTaskText(subject, units, dayIndex) {
  if (!units || !units.length) return '【学習】' + subject + ' の教科書・ノートを確認';
  const unit = units[dayIndex % units.length];
  if (unit.level <= 2) return '【重点強化】' + unit.unit + ' ─ 基礎から繰り返し練習';
  if (unit.level === 3) return '【理解定着】' + unit.unit + ' ─ 問題演習で確認';
  return '【仕上げ確認】' + unit.unit + ' ─ 応用問題にチャレンジ';
}

function getSchedule(examId) {
  try {
    return { success: true, data: getSheetData('Schedule').filter(function(row) { return row.examId === String(examId); }) };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function updateTaskDone(examId, date, subject, done) {
  try {
    initSheets();
    const sheet = getSpreadsheet().getSheetByName('Schedule');
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) throw new Error('スケジュールが見つかりません。');
    const values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    let updated = false;
    for (let i = 0; i < values.length; i++) {
      if (String(values[i][0]) === String(examId) && String(values[i][1]) === String(date) && String(values[i][2]) === String(subject)) {
        sheet.getRange(i + 2, 6).setValue(done ? 'true' : 'false');
        updated = true;
        break;
      }
    }
    if (!updated) throw new Error('更新対象のタスクが見つかりません。');
    recalcProgress(examId);
    return { success: true };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function getAllExams() {
  try {
    const rows = getSheetData('ExamInfo');
    const grouped = {};
    rows.forEach(function(row) {
      if (!grouped[row.examId]) grouped[row.examId] = { examId: row.examId, examName: row.examName, examDate: row.examDate, subjects: [] };
      if (grouped[row.examId].subjects.indexOf(row.subject) === -1) grouped[row.examId].subjects.push(row.subject);
    });
    const data = Object.keys(grouped).map(function(id) { return grouped[id]; })
      .sort(function(a, b) { return a.examDate.localeCompare(b.examDate); });
    return { success: true, data: data };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function getProgress(examId) {
  try {
    return { success: true, data: getSheetData('Progress').filter(function(row) { return row.examId === String(examId); }) };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function getUnderstanding(examId) {
  try {
    return { success: true, data: getSheetData('UnderstandingLevel').filter(function(row) { return row.examId === String(examId); }) };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function deleteExam(examId) {
  try {
    ['ExamInfo', 'UnderstandingLevel', 'Schedule', 'Progress'].forEach(function(sheetName) {
      clearSheetRowsForExam(sheetName, examId);
    });
    return { success: true };
  } catch (error) {
    return { success: false, error: error.message };
  }
}
