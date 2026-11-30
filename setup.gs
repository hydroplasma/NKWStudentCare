// ═════════════════════════════════════════════════════════════════════
// SETUP.GS — System Setup & Initialization Scripts
// Extracted from Code.gs
// ═════════════════════════════════════════════════════════════════════


function setupCleaningSheets() {

  const ss = getSpreadsheet();

  const names = { ATTENDANCE: 'Cleaning_Attendance', SCORES: 'Cleaning_Scores', CRITERIA: 'Cleaning_Criteria' };



  const attSheet = ss.getSheetByName(names.ATTENDANCE) || ss.insertSheet(names.ATTENDANCE);

  attSheet.getRange(1, 1, 1, 5).setValues([['Date', 'Classroom ID', 'Checker ID', 'Student Data', 'Updated At']])

    .setFontWeight("bold").setBackground("#d9ead3");



  const scoSheet = ss.getSheetByName(names.SCORES) || ss.insertSheet(names.SCORES);

  scoSheet.getRange(1, 1, 1, 6).setValues([['Date', 'Classroom ID', 'Checker ID', 'Scores', 'Total Score', 'Updated At']])

    .setFontWeight("bold").setBackground("#c9daf8");



  let criSheet = ss.getSheetByName(names.CRITERIA);

  if (!criSheet) {

    criSheet = ss.insertSheet(names.CRITERIA);

    criSheet.getRange(1, 1, 4, 3).setValues([

      ['ID', 'Name', 'Max Score'],

      ['C01', 'กวาดพื้น/ถูพื้น', 10],

      ['C02', 'ทิ้งขยะ', 5],

      ['C03', 'ความเป็นระเบียบ', 5]

    ]).setFontWeight("bold");

  }

  Logger.log('✅ Cleaning sheets ready');

}



// ═══════════════════════════════════════════════════════════════

// 12. SUBJECT ATTENDANCE

// ═══════════════════════════════════════════════════════════════




function setupSubjectDatabase() {

  const ss = getSpreadsheet();

  try {

    let ttSheet = ss.getSheetByName('Timetable');

    if (!ttSheet) {

      ttSheet = ss.insertSheet('Timetable');

      ttSheet.appendRow(['TimetableID','DayOfWeek','Period','SubjectCode','SubjectName','TeacherEmail','GradeLevel','Room','ClassroomId']);

      ttSheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#f9cb9c').setHorizontalAlignment('center');

      ttSheet.setFrozenRows(1);

      const exEmail = Session.getActiveUser().getEmail() || 'teacher@school.ac.th';

      ttSheet.appendRow(['T001','จันทร์',1,'ว23101','วิทยาศาสตร์',exEmail,'ม.3','1','m3-1']);

      ttSheet.autoResizeColumns(1, 9);

    }



    let attSheet = ss.getSheetByName('Attendance_Subjects');

    if (!attSheet) {

      attSheet = ss.insertSheet('Attendance_Subjects');

      attSheet.appendRow(['Timestamp','Date','SubjectCode','SubjectName','TeacherEmail','GradeLevel','Room','StudentID','StudentName','Status','Note']);

      attSheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#d9ead3').setHorizontalAlignment('center');

      attSheet.setFrozenRows(1);

      attSheet.autoResizeColumns(1, 11);

    }

    return { status: 'success', message: 'สร้างชีตสำเร็จ' };

  } catch (error) {

    return { status: 'error', message: error.toString() };

  }

}



// ═══════════════════════════════════════════════════════════════

// 13. ATTENDANCE SUMMARY V2 (Phase 3)

// ═══════════════════════════════════════════════════════════════




function installDailyBehaviorTrigger() {

  const existing = ScriptApp.getProjectTriggers()

    .filter(trigger => trigger.getHandlerFunction() === 'dailyBehaviorCheck');

  existing.forEach(trigger => ScriptApp.deleteTrigger(trigger));

  ScriptApp.newTrigger('dailyBehaviorCheck').timeBased().everyDays(1).atHour(16).nearMinute(0).create();

  Logger.log('ติดตั้ง Trigger ตรวจคะแนนประจำวันประมาณ 16:00 น. แล้ว');

  return { status: 'success', message: 'ติดตั้ง Trigger ตรวจคะแนนประจำวันประมาณ 16:00 น. แล้ว' };

}



// ═══════════════════════════════════════════════════════════════

// 15. DISCIPLINE WORKFLOW

// ═══════════════════════════════════════════════════════════════



const DISCIPLINE_SHEETS = { CASES: 'Discipline_Cases', LOGS: 'Discipline_Logs' };



const DISCIPLINE_HEADERS = {

  CASES: [

    'case_id','student_id','student_name','classroom_id','classroom_name',

    'stage','status','trigger',

    'warn_doc_no','warn_date','bond_doc_no','bond_date','bond_start','bond_end',

    'activity_doc_no','activity_date','parent_doc_no','parent_date',

    'parent_name','parent_relation','activity_data','activity_result',

    'meeting_date','meeting_time','meeting_location',

    'signed_director_at','signed_parent_at','signed_student_at',

    'signed_witness1_at','signed_witness2_at',

    'printed_warning_at','printed_bond_at','printed_activity_at','printed_parent_at',

    'notes','created_at','updated_at','trigger_data',

    'approval_status','approved_at','approved_by','approval_note'

  ],

  LOGS: ['log_id','case_id','action','stage_from','stage_to','actor','note','created_at']

}




function migrateSprint1to4() {

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) return { status: 'error', message: 'Server busy' };



  try {

    const ss = getSpreadsheet();

    const log = [];



    // Teachers

    const tSheet = ss.getSheetByName('Teachers');

    if (tSheet) {

      const tData = tSheet.getDataRange().getValues();

      const oldHeaders = tData[0] || [];

      const hasPhoneAtG = String(oldHeaders[6] || '').toLowerCase() === 'phone';

      const hasImageAtH = String(oldHeaders[7] || '').toLowerCase() === 'imageurl';



      if (hasPhoneAtG && !hasImageAtH) {

        const phoneVals = tData.slice(1).map(r => [r[6] || '']);

        if (phoneVals.length > 0) {

          tSheet.getRange(2, 8, phoneVals.length, 1).setValues(phoneVals);

        }

        tSheet.getRange(2, 7, Math.max(phoneVals.length, 1), 1).clearContent();

        log.push('✅ ย้าย phone: G → H');

      }



      const newHeaders = ['id','name','username','password','status','classroom_ids','imageUrl','phone','role'];

      tSheet.getRange(1, 1, 1, newHeaders.length).setValues([newHeaders])

        .setFontWeight('bold').setBackground('#1e40af').setFontColor('#fff');



      const dataAfter = tSheet.getDataRange().getValues();

      for (let i = 1; i < dataAfter.length; i++) {

        if (!String(dataAfter[i][2] || '').trim()) continue;

        if (!String(dataAfter[i][8] || '').trim()) tSheet.getRange(i + 1, 9).setValue('teacher');

      }

      log.push(`✅ Teachers headers + role (${dataAfter.length - 1} แถว)`);

    }



    // Students

    const sSheet = ss.getSheetByName('Students');

    if (sSheet) {

      const newHeaders = ['classroom_id','student_id','no','name','status','password','role','council_classroom_ids'];

      sSheet.getRange(1, 1, 1, newHeaders.length).setValues([newHeaders])

        .setFontWeight('bold').setBackground('#1e40af').setFontColor('#fff');



      const sData = sSheet.getDataRange().getValues();

      for (let i = 1; i < sData.length; i++) {

        if (!String(sData[i][1] || '').trim()) continue;

        if (!String(sData[i][5] || '').trim()) sSheet.getRange(i + 1, 6).setValue(String(sData[i][1]).trim());

        if (!String(sData[i][6] || '').trim()) sSheet.getRange(i + 1, 7).setValue('student');

      }

      log.push(`✅ Students password + role (${sData.length - 1} แถว)`);

    }



    // Discipline_Cases

    const dSheet = getDisciplineSheet('CASES');

    const dMaxCol = Math.max(42, dSheet.getLastColumn());

    const dHeaders = dSheet.getRange(1, 1, 1, dMaxCol).getValues()[0];



    const newCols = [

      { idx: 38, name: 'approval_status' },

      { idx: 39, name: 'approved_at' },

      { idx: 40, name: 'approved_by' },

      { idx: 41, name: 'approval_note' }

    ];

    newCols.forEach(col => {

      if (String(dHeaders[col.idx - 1] || '').trim() !== col.name) {

        dSheet.getRange(1, col.idx).setValue(col.name)

          .setFontWeight('bold').setBackground('#1e40af').setFontColor('#fff');

        log.push(`✅ Discipline: +${col.name}`);

      }

    });



    // Config flag

    const cfgSheet = getOrCreateSheet(SHEET_NAMES.CONFIG);

    const cfgData = cfgSheet.getDataRange().getValues();

    const cfgKeys = new Set();

    cfgData.slice(1).forEach(r => { if (r[0]) cfgKeys.add(String(r[0]).trim()); });

    if (!cfgKeys.has('sprint1to4_migrated')) {

      cfgSheet.appendRow(['sprint1to4_migrated', new Date().toISOString()]);

      log.push('✅ Config flag');

    }



    Logger.log(log.join('\n'));

    return { status: 'success', message: 'Migration สำเร็จ', log };

  } catch (err) {

    Logger.log('Migration error: ' + err.message);

    return { status: 'error', message: err.toString() };

  } finally {

    lock.releaseLock();

  }

}



// ═══════════════════════════════════════════════════════════════

// 19. DISCIPLINE DOCUMENT BUILDERS

// ═══════════════════════════════════════════════════════════════

function setupDisciplineConfig() {

  try {

    const sheet = getOrCreateSheet(SHEET_NAMES.CONFIG);

    const data = sheet.getDataRange().getValues();

    const existingKeys = new Set();

    for (let i = 1; i < data.length; i++) {

      const k = String(data[i][0] || '').trim();

      if (k) existingKeys.add(k);

    }



    const defaults = [

      ['schoolName', 'โรงเรียนน้ำคำวิทยา'],

      ['director_name', 'นาย.....................'],

      ['director_position', 'ผู้อำนวยการโรงเรียน'],

      ['discipline_teacher', 'นาย.....................'],

      ['garuda_url', ''],

      ['garuda_base64', ''],

      ['behaviorStartDate', ''],

      ['behaviorEndDate', ''],

      ['docCounter_' + (new Date().getFullYear() + 543), 0]

    ];



    const toAdd = defaults.filter(([k]) => !existingKeys.has(k));

    toAdd.forEach(([k, v]) => sheet.appendRow([k, v]));



    const casesSheet = getDisciplineSheet('CASES');

    const maxCol = Math.max(42, casesSheet.getLastColumn());

    const headerRow = casesSheet.getRange(1, 1, 1, maxCol).getValues()[0];

    if (String(headerRow[37] || '').trim() !== 'trigger_data') {

      casesSheet.getRange(1, 38).setValue('trigger_data');

    }



    Logger.log(`✅ setupDisciplineConfig: +${toAdd.length} แถว`);

    return { status: 'success', message: `เพิ่ม ${toAdd.length} แถว`, added: toAdd.map(r => r[0]) };

  } catch (err) {

    return { status: 'error', message: err.toString() };

  }

}



