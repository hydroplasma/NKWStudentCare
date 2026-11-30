# 📋 คู่มือการติดตั้งและรายละเอียดการพัฒนา
## ระบบเช็คชื่อนักเรียน (Student Attendance System)
### เวอร์ชัน Sprint 1-4 Complete (2025-11-03)

---

## สารบัญ
1. [ภาพรวมโครงการ](#ภาพรวมโครงการ)
2. [โครงสร้างไฟล์](#โครงสร้างไฟล์)
3. [ข้อกำหนดเบื้องต้น](#ข้อกำหนดเบื้องต้น)
4. [ขั้นตอนการติดตั้ง](#ขั้นตอนการติดตั้ง)
5. [การตั้งค่า Google Sheets](#การตั้งค่า-google-sheets)
6. [การ Deploy ระบบ](#การ-deploy-ระบบ)
7. [สถาปัตยกรรมระบบ](#สถาปัตยกรรมระบบ)
8. [ฟังก์ชันหลักในระบบ](#ฟังก์ชันหลักในระบบ)
9. [สิทธิ์การเข้าถึงและบทบาทผู้ใช้](#สิทธิ์การเข้าถึงและบทบาทผู้ใช้)
10. [การแก้ไขปัญหาเบื้องต้น](#การแก้ไขปัญหาเบื้องต้น)
11. [ประวัติการอัปเดต](#ประวัติการอัปเดต)

---

## 1. ภาพรวมโครงการ

ระบบเช็คชื่อนักเรียน (Student Attendance System) เป็นระบบเว็บแอปพลิเคชันที่พัฒนาด้วย **Google Apps Script** เชื่อมต่อกับ **Google Sheets** เป็นฐานข้อมูล รองรับการเช็คชื่อหลายรูปแบบ เช่น เช็คแถว, เช็คเขตพื้นที่, เช็คชื่อรายวิชา และระบบวินัยนักเรียน

**คุณสมบัติหลัก:**
- เข้าสู่ระบบสำหรับครูและนักเรียน
- เช็คชื่อประจำวันแยกตามช่วงเวลา (เช้า, เที่ยง, เย็น)
- เช็คเขตพื้นที่ (กิจกรรมเข้าค่าย)
- เช็คชื่อเข้าเรียนรายวิชา (ผ่าน iframe modal)
- สถิติและรายงานผลการเข้าเรียน
- ระบบประเมินความเสี่ยงนักเรียน (Risk Assessment)
- ระบบวินัยนักเรียนและการอนุมัติเอกสาร
- รูปโปรไฟล์ครูที่เปลี่ยนไปตามผู้ใช้งาน

---

## 2. โครงสร้างไฟล์

| ไฟล์ | ขนาด | รายละเอียด |
|------|-------|-------------|
| `Code.gs` | ~206 KB | **ไฟล์หลัก** Backend logic, API functions, Spreadsheet access |
| `setup.gs` | ~12 KB | **ไฟล์ติดตั้ง** ฟังก์ชันสร้างชีต, Migration, ตั้งค่าเริ่มต้น |
| `index.html` | ~60 KB | หน้าเว็บหลัก (Login, Dashboard, Tabs) |
| `lib.html` | ~32 KB | Global CSS, CDN libraries, UI components |
| `script_main.html` | ~85 KB | Script หลัก (Login, Nav, Attendance, Cleaning, Core) |
| `script_summary.html` | ~102 KB | Script สถิติ, Risk Assessment, Discipline |
| `script_period_stats.html` | ~24 KB | Script สถิติช่วงเวลา |
| `subject_attendance.html` | ~27 KB | หน้าเช็คชื่อรายวิชา |
| `cleaning.html` | ~19 KB | หน้าเช็คเขตพื้นที่ |
| `stats.html` | ~22 KB | หน้าสรุปสถิติ |
| `script.html` | ~3 KB | Script เสริม (iframe modal สำหรับเช็คชื่อรายวิชา) |
| `appsscript.json` | - | ไฟล์กำหนดค่า Google Apps Script |
| `ไม่มีชื่อ.html` | - | คู่มือเพิ่มรูปโปรไฟล์ครู (คำแนะนำ) |
| `deepseek_Chat_NKWStudent4.md` | ~2.3 MB | บทสนทนาการพัฒนาจาก DeepSeek |

---

## 3. ข้อกำหนดเบื้องต้น

### 3.1 บัญชี Google
- บัญชี Google (Gmail) สำหรับเข้าถึง Google Apps Script และ Google Sheets
- สิทธิ์ในการสร้างและแก้ไข Google Apps Script โปรเจกต์

### 3.2 Google Sheets
- สร้าง Google Spreadsheet ใหม่หรือใช้ไฟล์ existing
- รู้จัก Spreadsheet ID (อยู่ใน URL ของ Google Sheets)

### 3.3 Google Apps Script
- เข้าผ่าน [script.google.com](https://script.google.com)
- สร้าง Apps Script โปรเจกต์ ใหม่หรือเชื่อมต่อกับ Spreadsheet ที่สร้างไว้

---

## 4. ขั้นตอนการติดตั้ง

### ขั้นตอนที่ 1: สร้าง Google Spreadsheet

1. เข้าไปที่ [sheets.google.com](https://sheets.google.com)
2. สร้าง Spreadsheet ใหม่ ตั้งชื่อเช่น "ระบบเช็คชื่อนักเรียน"
3. คัดลอก **Spreadsheet ID** จาก URL (ตัวอักษรระหว่าง `/d/` กับ `/edit`)
   ```
   https://docs.google.com/spreadsheets/d/1BiNWBtHfg7wnZmLwbOSTJS1bfVO5Mnfb6LMGdQcoOLk/edit
   // Spreadsheet ID = 1BiNWBtHfg7wnZmLwbOSTJS1bfVO5Mnfb6LMGdQcoOLk
   ```

### ขั้นตอนที่ 2: ตั้งค่าไฟล์ Code.gs

เปิดไฟล์ `Code.gs` และแก้ไขบรรทัดที่ 61:

```javascript
const SPREADSHEET_ID = 'ใส่ Spreadsheet ID ของคุณที่นี่';
```

### ขั้นตอนที่ 3: อัปโหลดไฟล์ทั้งหมดไปยัง Google Apps Script

1. ไปที่ [script.google.com](https://script.google.com)
2. สร้าง โปรเจกต์ ใหม่ หรือเปิด โปรเจกต์ที่มีอยู่
3. ลบไฟล์ `Code.gs` เดิมทิ้ง
4. อัปโหลดไฟล์ทั้งหมดจากโฟลเดอร์โปรเจกต์:
   - `Code.gs`
   - `setup.gs`
   - `index.html`
   - `lib.html`
   - `script_main.html`
   - `script_summary.html`
   - `script_period_stats.html`
   - `subject_attendance.html`
   - `cleaning.html`
   - `stats.html`
   - `script.html`

---

## 7. สถาปัตยกรรมระบบ (ต่อ)

### แผนผังการทำงาน

```
┌─────────────────────────────────────────────────────────────┐
│                    Client Side (HTML/JS)                    │
│  ├── index.html       - หน้าหลัก (Login, Dashboard)        │
│  ├── lib.html         - CSS, CDN, UI Components             │
│  ├── script_main.html - Script หลัก                        │
│  ├── script_summary.html - Script สถิติและวินัย            │
│  ├── subject_attendance.html - หน้าเช็คชื่อรายวิชา          │
│  └── cleaning.html    - หน้าเช็คเขตพื้นที่                   │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼ (google.script.run)
┌─────────────────────────────────────────────────────────────┐
│                   Server Side (Google Apps Script)          │
│  ├── Code.gs        - Backend หลัก                          │
│  └── setup.gs       - Script ติดตั้งและตั้งค่า             │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼ (SpreadsheetApp)
┌─────────────────────────────────────────────────────────────┐
│                    Google Sheets (Database)                 │
│  ├── Config, Teachers, Students, Classrooms                │
│  ├── Attendance, Attendance_Subjects                       │
│  ├── Cleaning_*, Discipline_*, Periods, StatusList         │
└─────────────────────────────────────────────────────────────┘
```

### เทคโนโลยีที่ใช้
- **Frontend:** HTML5, Tailwind CSS (CDN), jQuery, SweetAlert2, Flatpickr, Chart.js
- **Backend:** Google Apps Script (JavaScript ES8/V8 runtime)
- **Database:** Google Sheets
- **Authentication:** Session-based (localStorage + server-side session token)

---

## 8. ฟังก์ชันหลักในระบบ

### 8.1 Routing และ Utilities (Code.gs)

| ฟังก์ชัน | รายละเอียด |
|----------|-------------|
| `doGet(e)` | จัดการเส้นทาง URL ตาม parameter `page` |
| `getScriptUrl()` | คืนค่า URL ของเว็บแอป |
| `include(filename)` | รวมเนื้อหาไฟล์ HTML เข้าในเทมเพลต |
| `getSpreadsheet(mode)` | เปิดไฟล์ Spreadsheet ตาม ID |
| `getOrCreateSheet(sheetName)` | สร้างชีตถ้ายังไม่มี พร้อมกำหนด Header |
| `createResponse(status, message, data)` | สร้างข้อความตอบกลับมาตรฐาน |

### 8.2 Authentication (Code.gs)

| ฟังก์ชัน | รายละเอียด |
|----------|-------------|
| `getLoginData(username, password, mode)` | จุดเข้าใช้สำหรับล็อกอิน (teacher/student) |
| `loginTeacher(username, password)` | ตรวจสอบรหัสผ่านครูและสร้าง session |
| `loginStudent(studentId, password)` | ตรวจสอบรหัสผ่านนักเรียน |
| `createTeacherSession_(username)` | สร้างโทเค็นเซสชันสำหรับครู |
| `revokeTeacherSession(token)` | ยกเลิกเซสชันเมื่อออกจากระบบ |

### 8.3 Attendance System (Code.gs)

| ฟังก์ชัน | รายละเอียด |
|----------|-------------|
| `getAttendance(date, period, roomId)` | ดึงข้อมูลการเช็คชื่อแถว |
| `saveAttendance(jsonData)` | บันทึกข้อมูลการเช็คชื่อ |
| `getWeeklyAttendanceByWeek(dates, period)` | ดึงข้อมูลรายสัปดาห์ |
| `getStudents(classroomIds)` | ดึงรายชื่อนักเรียนตามห้อง |

### 8.4 Subject Attendance (Code.gs + subject_attendance.html)

| ฟังก์ชัน | รายละเอียด |
|----------|-------------|
| `getTeacherSubjectSchedule(teacherEmail, targetDate)` | ดึงตารางสอนของครูในวันที่กำหนด |
| `getClassroomStudents(classroomId)` | ดึงนักเรียนในห้องเรียน |
| `getSubjectAttendanceForEdit(date, ...)` | ดึงข้อมูลเช็คชื่อเดิมเพื่อแก้ไขย้อนหลัง |
| `saveSubjectAttendance(jsonPayload)` | บันทึก/อัปเดตผลเช็คชื่อรายวิชา |
| `getTeacherSubjectsList(teacherIdentifier)` | ดึงรายชื่อวิชาที่ครูสอน |

### 8.5 Cleaning System (Code.gs + cleaning.html)

| ฟังก์ชัน | รายละเอียด |
|----------|-------------|
| `getCleaningConfig()` | ดึงค่าตั้งต้นระบบเช็คเขตพื้นที่ |
| `saveCleaningData(jsonData)` | บันทึกข้อมูลเช็คเขตพื้นที่ |
| `getCleaningStats(startDate, endDate, classroomId)` | สรุปสถิติความสะอาด |
| `getCleaningStudentDetail(studentId, startDate, endDate)` | ดูรายละเอียดนักเรียนแต่ละคน |

### 8.6 Discipline System (Code.gs + script_summary.html)

| ฟังก์ชัน | รายละเอียด |
|----------|-------------|
| `getDisciplineCases(classroomFilter)` | ดึงรายชื่อเคสวินัย |
| `addDisciplineLog(caseData)` | เพิ่มบันทึกวินัย |
| `advanceDisciplineStage(caseId, newStage)` | เลื่อนขั้นวินัย |
| `recordSignature(caseId, role, signature)` | บันทึกลายเซ็นในเอกสารวินัย |
| `submitForApproval(docData)` | ส่งเอกสารขออนุมัติ |
| `approveDocument(docId, approverId)` | อนุมัติเอกสาร |

### 8.7 Risk Assessment (Code.gs)

| ฟังก์ชัน | รายละเอียด |
|----------|-------------|
| `getRiskWeights()` | ดึงน้ำหนักการคำนวณความเสี่ยง |
| `saveRiskWeights(weights)` | บันทึกน้ำหนักใหม่ |
| `getStudentRiskAssessment(studentId, ...)` | ประเมินความเสี่ยงนักเรียน |
| `getAssessmentHistoryForStudents()` | ประวัติการประเมิน |

### 8.8 Setup Functions (setup.gs)

| ฟังก์ชัน | รายละเอียด |
|----------|-------------|
| `setupCleaningSheets()` | สร้างชีตสำหรับเช็คเขตพื้นที่ |
| `setupSubjectDatabase()` | สร้างชีตสำหรับเช็คชื่อรายวิชา |
| `setupDisciplineConfig()` | ตั้งค่าเริ่มต้นระบบวินัย |
| `migrateSprint1to4()` | ย้ายข้อมูลจากเวอร์ชันเก่า |
| `installDailyBehaviorTrigger()` | ติดตั้ง Trigger ตรวจคะแนนรายวัน |

---

## 9. สิทธิ์การเข้าถึงและบทบาทผู้ใช้

| บทบาท | สิทธิ์ | รายละเอียด |
|--------|--------|-------------|
| `director` (ผู้บริหาร) | ทั้งหมด | เข้าถึงทุกฟีชเจอร์ รวมถึงการอนุมัติเอกสาร |
| `discipline` (งานกิจการนักเรียน) | เกือบทั้งหมด | จัดการวินัย, เช็คชื่อ, สถิติ |
| `council` (สภานักเรียน) | เช็คชื่อ, ทำความสะอาด, สถิติ, ตนเอง | ช่วยเหลือครูในบางงาน |
| `teacher` (ครู) | เช็คชื่อ, ทำความสะอาด, วิชา, สถิติ, วินัย | ครูประจำชั้นและครูสอน |
| `student` (นักเรียน) | ตนเองเท่านั้น | ดูข้อมูลตัวเองเท่านั้น |
   - `appsscript.json`

### ขั้นตอนที่ 4: รันฟังก์ชันติดตั้ง setup

ในหน้า Apps Script Editor ให้รันฟังก์ชันต่อไปนี้ตามลำดับ:

| ฟังก์ชัน | รายละเอียด |
|----------|-------------|
| `setupCleaningSheets()` | สร้างชีตสำหรับระบบเช็คเขตพื้นที่ |
| `setupSubjectDatabase()` | สร้างชีต Timetable และ Attendance_Subjects |
| `setupDisciplineConfig()` | ตั้งค่าเริ่มต้นระบบวินัย |
| `migrateSprint1to4()` | ย้ายข้อมูลจากเวอร์ชันเก่า (ถ้ามี) |
| `installDailyBehaviorTrigger()` | ติดตั้ง Trigger ตรวจคะแนนประจำวัน |

**วิธีรัน:** คลิกเลือกฟังก์ชันจากแถบเครื่องมือ แล้วคลิกปุ่ม "Run" (▶)

### ขั้นตอนที่ 5: Deploy เป็น Web App

1. คลิกปุ่ม **"Deploy"** > **"New deployment"**
2. เลือกประเภท: **Web app**
3. ตั้งค่าดังนี้:
   - **Execute as:** Me (USER_DEPLOYING)
   - **Who has access:** Anyone
4. คลิก **"Deploy"**
5. คัดลอก **Web URL** ที่ได้มาใช้งาน

---

## 10. API Endpoints (Google Apps Script)

ระบบใช้ `google.script.run` สำหรับเรียกฟังก์ชันฝั่ง Server จาก Client โดยตรง ไม่มี REST API แยกต่างหาก

### ตัวอย่างการเรียกใช้จาก Client-side JavaScript

```javascript
// เรียกฟังก์ชันเซิร์ฟเวอร์
google.script.run
  .withSuccessHandler(function(response) {
    console.log('สำเร็จ:', response);
  })
  .withFailureHandler(function(error) {
    console.error('ผิดพลาด:', error);
  })
  .getLoginData(username, password, 'teacher');
```

### รูปแบบการตอบกลับมาตรฐาน (createResponse)

ทุกฟังก์ชันBackend คืนค่าในรูปแบบ:

```javascript
{
  status: "success" | "error",
  message: "ข้อความอธิบาย",
  data: { ... },          // ข้อมูลที่ส่งกลับ (ถ้ามี)
  timestamp: "ISO string",
  version: "1.0",
  error: {                // มีเฉพาะเมื่อ status = "error"
    code: "ERROR_CODE",
    details: "รายละเอียดข้อผิดพลาด"
  }
}
```

---

## 11. การแก้ไขปัญหาเบื้องต้น

| ปัญหา | สาเหตุที่เป็นไปได้ | วิธีแก้ไข |
|-------|-------------------|-----------|
| ไม่สามารถล็อกอินได้ | รหัสผ่านไม่ถูกต้อง หรือ status ไม่ใช่ 1 | ตรวจสอบในชีต Teachers ว่า status = '1' |
| ไม่เห็นห้องเรียนใน dropdown | classroom_ids ไม่ตรงกับ Classrooms | ตรวจสอบรหัสห้องในชีต Classrooms และ Teachers |
| รูปโปรไฟล์ไม่แสดง | imageUrl ว่าง หรือลิงก์เสีย | เพิ่มลิงก์รูปในคอลัมน์ imageUrl ของชีต Teachers |
| ไม่สามารถเช็คชื่อรายวิชาได้ | getTeacherSubjectSchedule คืนค่าว่าง | ตรวจสอบชีต Timetable ว่ามีข้อมูลวันที่และอีเมลครูตรงกัน |
| Error "getClassroomStudents is not a function" | ฟังก์ชันยังไม่ถูกเพิ่ม | ตรวจสอบว่ามีฟังก์ชัน getClassroomStudents ใน Code.gs |
| Flatpickr ปฏิทินไม่ขึ้น | ใช้ SweetAlert2 แทน iframe | ใช้วิธี iframe modal แทน (ตามที่แก้ไขในเวอร์ชันนี้) |
| Web App แสดง blank screen | Spreadsheet ID ไม่ถูกต้อง | ตรวจสอบ SPREADSHEET_ID ใน Code.gs บรรทัดที่ 61 |
| Google Sheets แสดง permission denied | Spreadsheet ไม่ได้แชร์กับบัญชีที่ Deploy | แชร์ Spreadsheet ให้กับบัญชี Google ที่ใช้ Deploy |

---

## 12. ประวัติการอัปเดต

| เวอร์ชัน | วันที่ | การเปลี่ยนแปลงหลัก |
|----------|--------|---------------------|
| Sprint 1 | 2025-11-01 | ระบบพื้นฐาน เช็คแถว, เข้าสู่ระบบ |
| Sprint 2 | 2025-11-02 | เช็คเขตพื้นที่, สถิติพื้นฐาน |
| Sprint 3 | 2025-11-03 | เช็คชื่อรายวิชา, สรุปรายวิชา |
| Sprint 4 | 2025-11-03 | ระบบวินัย, การอนุมัติเอกสาร, Risk Assessment |
| ปัจจุบัน | 2025-11-30 | รวมไฟล์ รหัส.gs เข้า Code.gs, แยก setup.gs, เพิ่มรูปโปรไฟล์ครู |

---

## 13. ข้อมูลติดต่อและเครดิต

- พัฒนาโดย: Waiwai IT & KruBlackThawatchai
- อ้างอิง: https://www.facebook.com/Physics.By.KruBlack/
- เอกสารอ้างอิงเพิ่มเติม: `deepseek_Chat_NKWStudent4.md` (บทสนทนาการพัฒนา)

---

## หมายเหตุสำหรับนักพัฒนา

1. **ไฟล์ `.gs` ทั้งหมดจะถูกรวมทำงานร่วมกัน** ใน Google Apps Script ไม่จำเป็นต้อง import หรือ require
2. **ไฟล์ `.html` ใช้ร่วมกันได้** ผ่านฟังก์ชัน `include()` ใน Code.gs
3. **การแก้ไขโค้ด** ต้อง Deploy ใหม่ทุกครั้งเพื่อให้การเปลี่ยนแปลงมีผล
4. **การทดสอบ** สามารถทำได้ในหน้า Apps Script Editor โดยรันฟังก์ชันโดยตรง
5. **Spreadsheet ID** ต้องแก้ไขใน Code.gs บรรทัดที่ 61 ก่อน Deploy

---

*จัดทำขึ้นสำหรับระบบเช็คชื่อนักเรียน โรงเรียนน้ำคำวิทยา*
*วันที่สร้างเอกสาร: 30 พฤศจิกายน 2569*

---

## 5. การตั้งค่า Google Sheets

### ชีตที่จำเป็นใน Spreadsheet

| ชีต | คอลัมน์ (Header) | รายละเอียด |
|-----|------------------|-------------|
| `Config` | key, value | การตั้งค่าระบบ (ชื่อโรงเรียน, ปีการศึกษา, ฯลฯ) |
| `StatusList` | label, color, hexColor, status | รายการสถานะการเข้าเรียน (มา, ขาด, สาย, ลา, ป่วย) |
| `Teachers` | id, name, username, password, status, classroom_ids, imageUrl, phone, role | ข้อมูลครู |
| `Periods` | id, name, status | ช่วงเวลาเช็คชื่อ (เช้า, เที่ยง, เย็น) |
| `Classrooms` | id, name, status | ข้อมูลห้องเรียน |
| `Students` | classroom_id, student_id, no, name, status, password, role, council_classroom_ids | ข้อมูลนักเรียน |
| `Attendance` | date, period, room_id, teacher, students, updated_at | ข้อมูลการเช็คชื่อแถว |
| `Attendance_Subjects` | Timestamp, Date, SubjectCode, SubjectName, TeacherEmail, GradeLevel, Room, StudentID, StudentName, Status, Note | ข้อมูลเช็คชื่อรายวิชา |
| `Cleaning_Attendance` | Date, Classroom ID, Checker ID, Student Data, Updated At | ข้อมูลเช็คเขตพื้นที่ |
| `Cleaning_Scores` | Date, Classroom ID, Checker ID, Scores, Total Score, Updated At | คะแนนความสะอาดเขตพื้นที่ |
| `Cleaning_Criteria` | ID, Name, Max Score | เกณฑ์ให้คะแนนความสะอาด |
| `Discipline_Cases` | case_id, student_id, ..., approval_status, ... | เคสวินัยนักเรียน |
| `Discipline_Logs` | log_id, case_id, action, stage_from, stage_to, actor, note, created_at | ประวัติการเปลี่ยนแปลงวินัย |

### ตัวอย่างข้อมูลครูในชีต Teachers

| id | name | username | password | status | classroom_ids | imageUrl | phone | role |
|----|------|----------|----------|--------|---------------|----------|-------|------|
| T001 | ครูสมชาย ใจดี | somchai | 1234 | 1 | m1-1,m2-1 | https://... | 0812345678 | teacher |

---

## 6. สถาปัตยกรรมระบบ

```
┌─────────────────────────────────────────────────────────────┐
│                    Client Side (HTML/JS)                    │
│  ├── index.html       - หน้าหลัก (Login, Dashboard)        │
│  ├── lib.html         - CSS, CDN, UI Components             │
│  ├── script_main.html - Script หลัก                        │
│  ├── script_summary.html - Script สถิติและวินัย            │
│  ├── subject_attendance.html - หน้าเช็คชื่อรายวิชา          │
│  └── cleaning.html    - หน้าเช็คเขตพื้นที่                   │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼ (google.script.run)
┌─────────────────────────────────────────────────────────────┐
│                   Server Side (Google Apps Script)          │
│  ├── Code.gs        - Backend หลัก                          │
│  └── setup.gs       - Script ติดตั้งและตั้งค่า             │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼ (SpreadsheetApp)
┌─────────────────────────────────────────────────────────────┐
│                    Google Sheets (Database)                 │
│  ├── Config, Teachers, Students, Classrooms                │
│  ├── Attendance, Attendance_Subjects                       │
│  ├── Cleaning_*, Discipline_*, Periods, StatusList         │
└─────────────────────────────────────────────────────────────┘
```

### เทคโนโลยีที่ใช้
- **Frontend:** HTML5, Tailwind CSS (CDN), jQuery, SweetAlert2, Flatpickr, Chart.js
- **Backend:** Google Apps Script (JavaScript ES8/V8 runtime)
- **Database:** Google Sheets
- **Authentication:** Session-based (localStorage + server-side session token)