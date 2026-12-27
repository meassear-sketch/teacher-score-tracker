const cfg = window.APP_CONFIG;
const sb = window.supabase.createClient(cfg.SUPABASE_URL, cfg.SUPABASE_KEY);
const $ = id => document.getElementById(id);

const STR = {
  km: {
    title: 'ប្រពន្ធ័គ្រប់គ្រងកាតសិស្សតាមឆ្នាំសិក្សា',
    titleHr: 'ប្រព័ន្ធតាមដានគ្រូបន្ទុក',
    refresh: 'ធ្វើបច្ចុប្បន្នភាព', export: 'ទាញយក Excel', langBtn: 'English',
    dueLabel: 'ថ្ងៃកំណត់ប្រគល់ពិន្ទុ (រួម)', calcLabel: 'ថ្ងៃគោលគណនា (ថ្ងៃនេះ)',
    applyAll: 'ដាក់គ្រប់គ្នា', importBtn: 'បញ្ចូល File Excel', addBtn: 'បន្ថែមឈ្មោះគ្រូ',
    resetBtn: 'កំណត់ការប្រគល់ឡើងវិញ', clearBtn: 'លុបទិន្នន័យគ្រូទាំងអស់',
    total: 'គ្រូសរុបទាំងអស់', onTime: 'ប្រគល់រួច (ទាន់ពេល)', onTimeHint: 'ប្រគល់មុន ឬចំថ្ងៃកំណត់',
    late: 'ប្រគល់យឺត', notSub: 'មិនទាន់ប្រគល់', notHint: 'ហួសថ្ងៃកំណត់', pct: 'បានប្រគល់សរុប', avgLate: 'មធ្យមភាគថ្ងៃយឺត',
    fAll: 'ទាំងអស់', fOn: 'ប្រគល់រួច', fLate: 'ប្រគល់យឺត', fNot: 'មិនទាន់ប្រគល់',
    vTable: 'តារាងតាមដាន', vBoard: 'ផ្ទាំងគ្រូមិនទាន់', vCharts: 'ក្រាហ្វិក', vCards: 'កាតសិស្ស',
    cdAllSex: '', cdSex: 'ភេទ', cdImport: 'នាំចូល Excel', cdAddBtn: 'បន្ថែមសិស្ស', cdCopyBtn: 'ចម្លងកាតពីឆ្នាំមុន', cdCopyNone: 'មិនមានឆ្នាំមុនសម្រាប់ចម្លង', cdCopyNothing: 'គ្មានសិស្សថ្មីដែលត្រូវចម្លងកាត', cdCopyConfirm: 'ចម្លងស្ថានភាពកាតពីឆ្នាំ {src} ទៅឆ្នាំ {cur} សម្រាប់សិស្ស {n} នាក់?\nសិស្សដែលមានកាតរួចហើយនឹងមិនផ្លាស់ប្តូរ។', cdaTitle: 'បន្ថែមសិស្សថ្មី', cdaSaveBtn: 'រក្សា', cdaNeedId: 'សូមបញ្ចូលលេខសិស្ស', cdaNeedName: 'សូមបញ្ចូលឈ្មោះ (EN ឬ KM)', cdaDone: 'បានបន្ថែមសិស្ស', cdClearConfirm: 'ធីកចេញ និងលុបថ្ងៃទទួល កំណត់សម្គាល់ និងស្ថានភាពកាតសម្រាប់ {n} នាក់? មិនអាចត្រឡប់វិញបានទេ', cdExport: 'នាំចេញ Excel', cdAllTip: 'ធីកទាំងអស់ (តាមថ្នាក់ និងតម្រងដែលជ្រើស)', cdDel: 'លុបឆ្នាំនេះ', cdDelPrompt: 'ដើម្បីលុប សូមវាយឆ្នាំសិក្សា {y} ឲ្យត្រឹមត្រូវ។ ការនេះលុបសិស្ស និងកាតសិស្សទាំងអស់នៃឆ្នាំនោះ ហើយមិនអាចត្រឡប់វិញបានទេ', cdDelWrong: 'ឆ្នាំមិនត្រូវ ការលុបត្រូវបានបោះបង់', cdDelDone: 'បានលុបឆ្នាំ {y}', cdDelNoYear: 'មិនមានឆ្នាំសម្រាប់លុប', cdImpTitle: 'នាំចូលបញ្ជីសិស្សឆ្នាំសិក្សា', cdImpYearLbl: 'ឆ្នាំសិក្សា (ឧ. 2026-2027)', cdImpFileLbl: 'ឯកសារ Excel',
    cdImpCancel: 'បោះបង់', cdImpGo: 'នាំចូល', cdImpCount: 'រកឃើញសិស្ស {n} នាក់', cdImpMissing: 'រកមិនឃើញជួរ: {f}', cdImpBad: 'ឯកសារមិនមានជួរ Student ID',
    cdImpDup: 'លេខសិស្សស្ទួន: {id}', cdImpBusy: 'កំពុងនាំចូល…', cdImpDone: 'បាននាំចូលសិស្ស {n} នាក់', cdImpNeedYear: 'សូមបញ្ចូលឆ្នាំសិក្សា',
    cdImpReplace: 'ឆ្នាំនេះមានបញ្ជីរួចហើយ។ នាំចូលថ្មីនឹងជំនួសបញ្ជីចាស់ (កាតដែលបានកត់ត្រាទុកនៅដដែល)។ បន្តឬទេ?', cdImpNoAdmin: 'សូមចូល admin ម្តងទៀតដើម្បីនាំចូល',
    cdYear: 'ឆ្នាំសិក្សា', cdSearch: 'ស្វែងរកឈ្មោះ ឬលេខសិស្ស', cdAllGrades: 'ថ្នាក់ទាំងអស់', cdAll: 'ទាំងអស់', cdHasOpt: 'មានកាត', cdNoOpt: 'មិនទាន់មានកាត',
    cdTotal: 'សិស្សសរុប', cdHas: 'មានកាត', cdNo: 'មិនទាន់មានកាត', cdViewNote: 'មើលតែ · មិនអាចកែបាន', cdAdminNote: 'admin អាចកែស្ថានភាពកាតនៅទីនេះ',
    cdNoSession: 'សូមចូល admin ម្តងទៀតដើម្បីកែស្ថានភាពកាត', cdNoData: 'មិនទាន់មានបញ្ជីសិស្ស', cdNoMatch: 'រកមិនឃើញ', cdLoadErr: 'មិនអាចទាញទិន្នន័យបាន',
    cdId: 'លេខសិស្ស', cdNameEn: 'ឈ្មោះ (EN)', cdNameKm: 'ឈ្មោះ (KM)', cdGroup: 'ក្រុម', cdGrade: 'ថ្នាក់', cdHasCol: 'មានកាត',
    cdPrinted: 'ថ្ងៃបោះពុម្ព', cdReceived: 'ថ្ងៃទទួល', cdNote: 'កំណត់សម្គាល់', cdStatus: 'ស្ថានភាព', cdSaving: 'កំពុងរក្សា…', cdSaved: 'បានរក្សា ✓', cdFail: 'បរាជ័យ',
    search: 'ស្វែងរកឈ្មោះគ្រូ ឬមុខវិជ្ជា...',
    sortName: 'តម្រៀបតាមឈ្មោះ', sortSub: 'តម្រៀបតាមមុខវិជ្ជា', sortStatus: 'តម្រៀបតាមស្ថានភាព', sortDays: 'តម្រៀបតាមចំនួនថ្ងៃ',
    no: '#', nameEn: 'ឈ្មោះ (EN)', nameKm: 'ឈ្មោះ (ខ្មែរ)', subject: 'មុខវិជ្ជា', classes: 'ថ្នាក់',
    dueCol: 'ថ្ងៃកំណត់', dueOwn: 'ថ្ងៃកំណត់ (ផ្ទាល់ខ្លួន, ទុកទទេ = ប្រើថ្ងៃរួម)', submittedCol: 'ថ្ងៃបានប្រគល់',
    status: 'ស្ថានភាព', days: 'ការគណនាថ្ងៃ', remark: 'កំណត់ចំណាំ', actions: 'សកម្មភាព',
    edit: 'កែ', del: 'លុប', save: 'រក្សាទុក', cancel: 'បោះបង់',
    addTitle: 'បន្ថែមគ្រូ', editTitle: 'កែប្រែព័ត៌មានគ្រូ',
    stOn: 'ប្រគល់រួច', stLate: 'ប្រគល់យឺត', stNot: 'មិនទាន់ប្រគល់',
    dOnTime: 'ចំថ្ងៃកំណត់', dEarly: 'មុនកំណត់', dLate: 'យឺត', dOver: 'ហួស', dLeft: 'នៅសល់', dToday: 'ថ្ងៃនេះជាថ្ងៃកំណត់',
    days_u: 'ថ្ងៃ', empty: 'មិនមានទិន្នន័យ',
    saved: 'បានរក្សាទុករួច', errSave: 'រក្សាទុកមិនបាន', errLoad: 'ទាញទិន្នន័យមិនបាន',
    cloudOk: '☁️ បានភ្ជាប់ Cloud', cloudErr: '⚠️ ភ្ជាប់ Cloud មិនបាន', cloudLoading: 'កំពុងភ្ជាប់...',
    confirmDel: 'លុបគ្រូនេះមែនទេ?', confirmReset: 'កំណត់ថ្ងៃបានប្រគល់ទាំងអស់ឲ្យទៅទទេមែនទេ?', confirmClear: 'លុបគ្រូទាំងអស់មែនទេ? មិនអាចត្រឡប់វិញបានទេ!',
    importDone: 'បញ្ចូលរួច', noRows: 'File គ្មានទិន្នន័យ', viewerNo: 'អ្នកមើលមិនអាចកែប្រែបានទេ',
    signOut: 'ត្រឡប់ទៅចូលប្រើ',
    vHome: 'គ្រូបន្ទុកថ្នាក់', hrImport: 'នាំចូលគ្រូបន្ទុកថ្នាក់ (Excel)', hrSearch: 'ស្វែងរកថ្នាក់ ឬឈ្មោះគ្រូ...',
    hrNone: 'មិនមានទិន្នន័យគ្រូបន្ទុកថ្នាក់', hrError: 'ទាញទិន្នន័យគ្រូបន្ទុកថ្នាក់មិនបាន (ពិនិត្យ database)',
    hrClass: 'ថ្នាក់', hrTeacherEn: 'គ្រូបន្ទុក (EN)', hrTeacherKm: 'គ្រូបន្ទុក (ខ្មែរ)', hrCount: 'ចំនួនថ្នាក់',
    phone: 'លេខទូរស័ព្ទ',
    qRowLbl: 'ត្រីមាស (ថ្ងៃកំណត់)', qLabel1: 'ត្រីមាសទី១', qLabel2: 'ត្រីមាសទី២', qLabel3: 'ត្រីមាសទី៣', qLabel4: 'ត្រីមាសទី៤',
    qNone: 'សូមកំណត់ថ្ងៃសម្រាប់ត្រីមាសនេះជាមុនសិន',
    bkBtn: 'backup', bkConfirm: 'បានទាញយក backup {q} រួចហើយ។ លុបទិន្នន័យការប្រគល់ពិន្ទុ (ថ្ងៃប្រគល់ ថ្ងៃកំណត់ កំណត់ចំណាំ) ឥឡូវ?', bkDone: 'បានលុបទិន្នន័យការប្រគល់ពិន្ទុ',
    ttTotal: 'ម៉ោងសរុប', ttNone: 'មិនមានកាលវិភាគសម្រាប់គ្រូនេះ', ttImported: 'នាំចូលកាលវិភាគ',
    ttSave: 'រក្សាទុកម៉ោង', ttSaved: 'បានរក្សាទុកម៉ោងការងារបន្ទុកថ្នាក់',
    hrEdSave: 'រក្សាទុកព័ត៌មាន', hrEdSaved: 'បានរក្សាទុកព័ត៌មានគ្រូ', hrEdNameReq: 'សូមបញ្ចូលឈ្មោះគ្រូ (EN)', hrEdNoRow: 'មិនអាចរក្សាទុកបាន',
    ttDutyCol: 'ម៉ោងសរុប', ttActCol: 'សកម្មភាព', ttHours: 'ម៉ោង', ttEditHours: 'កែម៉ោង', ttSetHours: 'កំណត់ម៉ោង',
    ttClear: 'លុបម៉ោងការងារ', ttClearConfirm: 'លុបម៉ោងការងារបន្ទុកថ្នាក់របស់គ្រូនេះទាំងអស់?', ttCleared: 'បានលុបម៉ោងការងារ',
    hrSemLbl: 'ឆមាស', hrBadFile: 'ឯកសារនេះមិនមានទម្រង់គ្រូបន្ទុកថ្នាក់',
    hrBk: 'backup ឆមាស {s}', hrMk: 'បង្កើតឆមាស {s}',
    gateTitle: 'ចូលប្រើប្រាស់', gateSub: 'សូមបញ្ចូលលេខសម្ងាត់ដើម្បីបន្ត', gatePh: 'លេខសម្ងាត់', gateShow: 'បង្ហាញ / លាក់',
    gateEnter: 'ចូល', gateOr: 'ឬ', gateViewHint: 'មើលតែ (មិនត្រូវការលេខសម្ងាត់)', gateWrong: 'លេខសម្ងាត់មិនត្រឹមត្រូវ',
    tileTrackT: 'ប្រព័ន្ធតាមដានការប្រគល់ពិន្ទុរបស់គ្រូ', tileTrackS: 'មើលតែ · ពិន្ទុ និងថ្ងៃប្រគល់',
    tileHrT: 'ប្រព័ន្ធតាមដានគ្រូបន្ទុកថ្នាក់', tileHrS: 'មើលតែ · ម៉ោងការងារ និងបញ្ជីថ្នាក់',
    tileCdT: 'កម្មវិធីគ្រប់គ្រងកាតសិស្សតាមឆ្នាំ', tileCdS: 'មើលតែ · បញ្ជីសិស្ស និងកាតសិស្ស',
    hrBkConfirm: 'បានទាញយក backup ឆមាស {s} រួចហើយ។ លុបម៉ោងការងារបន្ទុកថ្នាក់ក្នុងឆមាស {s} ឥឡូវ?', hrBkDone: 'បានលុបម៉ោងការងារឆមាស {s}',
    hrMkConfirm: 'បង្កើតឆមាស {s} ដោយចម្លងបញ្ជីថ្នាក់ពីឆមាស {o}?', hrMkExists: 'ឆមាស {s} មានទិន្នន័យរួចហើយ',
    hrMkDone: 'បានបង្កើតឆមាស {s} ជាមួយថ្នាក់ {n}', hrBkEmpty: 'មិនមានទិន្នន័យឆមាសនេះ',
    hrConfirm: 'ជំនួសទិន្នន័យឆ្នាំ {y} ឆមាស {s} ដោយថ្នាក់ {n} ពីឯកសារនេះ?',
    hrImported: 'បាននាំចូលគ្រូបន្ទុកថ្នាក់',
    chartTitle: 'សមាមាត្រតាមមុខវិជ្ជា', lgOn: 'រួច', lgLate: 'យឺត', lgNot: 'មិនទាន់'
  },
  en: {
    title: 'Student Card Management by Academic Year',
    titleHr: 'Homeroom Teacher Tracker',
    refresh: 'Refresh', export: 'Export Excel', langBtn: 'ភាសាខ្មែរ',
    dueLabel: 'Submission deadline (all)', calcLabel: 'Calculation date (today)',
    applyAll: 'Apply to all', importBtn: 'Import Excel', addBtn: 'Add teacher',
    resetBtn: 'Reset submissions', clearBtn: 'Clear all teachers',
    total: 'Total teachers', onTime: 'Submitted on time', onTimeHint: 'Submitted on or before deadline',
    late: 'Submitted late', notSub: 'Not yet submitted', notHint: 'Overdue', pct: 'submitted', avgLate: 'avg late days',
    fAll: 'All', fOn: 'On time', fLate: 'Late', fNot: 'Not submitted',
    vTable: 'Tracker table', vBoard: 'Missing board', vCharts: 'Charts', vCards: 'Student cards',
    cdAllSex: '', cdSex: 'Sex', cdImport: 'Import Excel', cdAddBtn: 'Add student', cdCopyBtn: 'Copy cards from previous year', cdCopyNone: 'No earlier year to copy from', cdCopyNothing: 'No new students need a card copied', cdCopyConfirm: 'Copy card status from {src} to {cur} for {n} students?\nStudents who already have a card will not change.', cdaTitle: 'Add a new student', cdaSaveBtn: 'Save', cdaNeedId: 'Enter the student ID', cdaNeedName: 'Enter a name (EN or KM)', cdaDone: 'Student added', cdClearConfirm: 'Untick and clear the received date, note and card status for {n} students? This cannot be undone.', cdExport: 'Export Excel', cdAllTip: 'Tick all shown (by the selected grade and filters)', cdDel: 'Delete this year', cdDelPrompt: 'To delete, type the school year {y} exactly. This deletes all students and card records of that year and cannot be undone.', cdDelWrong: 'The year does not match. Deletion cancelled.', cdDelDone: 'Deleted year {y}', cdDelNoYear: 'No year to delete', cdImpTitle: 'Import the student list for a school year', cdImpYearLbl: 'School year (e.g. 2026-2027)', cdImpFileLbl: 'Excel file',
    cdImpCancel: 'Cancel', cdImpGo: 'Import', cdImpCount: 'Found {n} students', cdImpMissing: 'Columns not found: {f}', cdImpBad: 'The file has no Student ID column',
    cdImpDup: 'Duplicate student ID: {id}', cdImpBusy: 'Importing…', cdImpDone: 'Imported {n} students', cdImpNeedYear: 'Please enter the school year',
    cdImpReplace: 'This year already has a list. Importing replaces that list (card records are kept). Continue?', cdImpNoAdmin: 'Please sign in as admin again to import',
    cdYear: 'School year', cdSearch: 'Search name or student ID', cdAllGrades: 'All grades', cdAll: 'All', cdHasOpt: 'Has card', cdNoOpt: 'No card yet',
    cdTotal: 'Total students', cdHas: 'Has card', cdNo: 'No card yet', cdViewNote: 'View only · cannot be edited', cdAdminNote: 'Admin can change card status here',
    cdNoSession: 'Please sign in as admin again to change card status', cdNoData: 'No student list yet', cdNoMatch: 'No match', cdLoadErr: 'Could not load the data',
    cdId: 'Student ID', cdNameEn: 'Name (EN)', cdNameKm: 'Name (KM)', cdGroup: 'Group', cdGrade: 'Grade', cdHasCol: 'Has card',
    cdPrinted: 'Printed on', cdReceived: 'Received on', cdNote: 'Note', cdStatus: 'Status', cdSaving: 'Saving…', cdSaved: 'Saved ✓', cdFail: 'Failed',
    search: 'Search teacher or subject...',
    sortName: 'Sort by name', sortSub: 'Sort by subject', sortStatus: 'Sort by status', sortDays: 'Sort by days',
    no: '#', nameEn: 'Name (EN)', nameKm: 'Name (Khmer)', subject: 'Subject', classes: 'Classes',
    dueCol: 'Deadline', dueOwn: 'Own deadline (empty = use the shared one)', submittedCol: 'Submitted on',
    status: 'Status', days: 'Days', remark: 'Remark', actions: 'Actions',
    edit: 'Edit', del: 'Delete', save: 'Save', cancel: 'Cancel',
    addTitle: 'Add teacher', editTitle: 'Edit teacher',
    stOn: 'On time', stLate: 'Late', stNot: 'Not submitted',
    dOnTime: 'On deadline', dEarly: 'early', dLate: 'late', dOver: 'overdue', dLeft: 'days left', dToday: 'Due today',
    days_u: 'days', empty: 'No data',
    saved: 'Saved', errSave: 'Could not save', errLoad: 'Could not load data',
    cloudOk: '☁️ Cloud connected', cloudErr: '⚠️ Cloud connection failed', cloudLoading: 'Connecting...',
    confirmDel: 'Delete this teacher?', confirmReset: 'Clear all submission dates?', confirmClear: 'Delete ALL teachers? This cannot be undone!',
    importDone: 'Imported', noRows: 'File has no rows', viewerNo: 'View-only access',
    signOut: 'Back to sign-in',
    vHome: 'Homeroom teachers', hrImport: 'Import homeroom (Excel)', hrSearch: 'Search class or teacher...',
    hrNone: 'No homeroom data yet', hrError: 'Could not load homeroom data (check database)',
    hrClass: 'Class', hrTeacherEn: 'Homeroom teacher (EN)', hrTeacherKm: 'Homeroom teacher (Khmer)', hrCount: 'Classes',
    phone: 'Phone',
    qRowLbl: 'Quarters (due date)', qLabel1: 'Quarter 1', qLabel2: 'Quarter 2', qLabel3: 'Quarter 3', qLabel4: 'Quarter 4',
    qNone: 'Set a date for this quarter first',
    bkBtn: 'backup', bkConfirm: 'Backup {q} downloaded. Clear submission data (submitted dates, due dates, remarks) now?', bkDone: 'Submission data cleared',
    ttTotal: 'Total hours', ttNone: 'No timetable for this teacher', ttImported: 'Timetable imported',
    ttSave: 'Save hours', ttSaved: 'Homeroom duty hours saved',
    hrEdSave: 'Save details', hrEdSaved: 'Teacher details saved', hrEdNameReq: 'Please enter the teacher name (EN)', hrEdNoRow: 'Could not save',
    ttDutyCol: 'Duty hours', ttActCol: 'Actions', ttHours: 'hrs', ttEditHours: 'Edit hours', ttSetHours: 'Set hours',
    ttClear: 'Delete duty hours', ttClearConfirm: 'Delete all homeroom duty hours of this teacher?', ttCleared: 'Duty hours deleted',
    hrSemLbl: 'Semester', hrBadFile: 'This file is not in the homeroom teacher format',
    hrBk: 'backup semester {s}', hrMk: 'Create semester {s}',
    gateTitle: 'Sign in', gateSub: 'Enter the password to continue', gatePh: 'Password', gateShow: 'Show / hide',
    gateEnter: 'Sign in', gateOr: 'or', gateViewHint: 'View only (no password needed)', gateWrong: 'Wrong password',
    tileTrackT: 'Teacher Score Submission Tracker', tileTrackS: 'View only · scores and due dates',
    tileHrT: 'Homeroom Teacher Tracker', tileHrS: 'View only · duty hours and class list',
    tileCdT: 'Yearly Student ID Card Manager', tileCdS: 'View only · student list and ID cards',
    hrBkConfirm: 'Backup of semester {s} downloaded. Clear the duty hours of semester {s} now?', hrBkDone: 'Duty hours of semester {s} cleared',
    hrMkConfirm: 'Create semester {s} by copying the class list from semester {o}?', hrMkExists: 'Semester {s} already has data',
    hrMkDone: 'Semester {s} created with {n} classes', hrBkEmpty: 'No data for this semester',
    hrConfirm: 'Replace academic year {y}, semester {s} with {n} classes from this file?',
    hrImported: 'Homeroom teachers imported',
    chartTitle: 'Status by subject', lgOn: 'On time', lgLate: 'Late', lgNot: 'Not submitted'
  }
};

const state = {
  lang: localStorage.getItem('lang') || 'km',
  theme: localStorage.getItem('theme') || 'light',
  filter: 'all', view: 'table', search: '', sort: 'name',
  teachers: [], settings: {}, editId: null, role: 'admin',
  hr: { rows: [], sel: null, error: false, duty: {} },
  cd: { loaded: false, loading: false, error: '', admin: false, year: '', years: [], students: [], cards: new Map(), q: '', grade: '', sex: '', card: 'all' }
};

const t = k => (STR[state.lang][k] ?? k);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const dayNum = s => { if (!s) return null; const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d) / 86400000; };
// Today's date from the device's own clock (YYYY-MM-DD).
const todayStr = () => {
  const d = new Date();
  const p = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
};
const fmt = s => { if (!s) return ''; const [y, m, d] = s.split('-'); return `${d}/${m}/${y}`; };
const calcDue = tc => tc.due_date || state.settings.due_date || null;
const STATUS_KEY = { ontime: 'stOn', late: 'stLate', notsub: 'stNot' };

// Returns { key: 'ontime' | 'late' | 'notsub', n }
// ontime: n = days early (0 = on the deadline day)
// late:   n = days late
// notsub: n > 0 = days overdue, n <= 0 = days left before deadline
function evaluate(tc) {
  const due = dayNum(calcDue(tc));
  if (tc.submitted_date) {
    if (due === null) return { key: 'ontime', n: 0 };
    const diff = dayNum(tc.submitted_date) - due;
    return diff > 0 ? { key: 'late', n: diff } : { key: 'ontime', n: -diff };
  }
  if (due === null) return { key: 'notsub', n: 0 };
  const calc = dayNum(todayStr());
  return { key: 'notsub', n: calc - due };
}

function dayLabel(ev) {
  if (ev.key === 'ontime') return ev.n === 0 ? t('dOnTime') : `${ev.n} ${t('days_u')} ${t('dEarly')}`;
  if (ev.key === 'late') return `${ev.n} ${t('days_u')} ${t('dLate')}`;
  if (ev.n > 0) return `${ev.n} ${t('days_u')} ${t('dOver')}`;
  if (ev.n === 0) return t('dToday');
  return `${-ev.n} ${t('days_u')} ${t('dLeft')}`;
}

function computeRows() {
  return state.teachers.map(tc => ({ ...tc, ev: evaluate(tc) }));
}

function visibleRows(rows) {
  const q = state.search.trim().toLowerCase();
  const list = rows
    .filter(r => state.filter === 'all' || r.ev.key === state.filter)
    .filter(r => !q || [r.name_en, r.name_km, r.subject, r.classes].some(v => (v || '').toLowerCase().includes(q)));
  const cmp = {
    name: (a, b) => a.name_en.localeCompare(b.name_en),
    subject: (a, b) => (a.subject || '').localeCompare(b.subject || ''),
    status: (a, b) => a.ev.key.localeCompare(b.ev.key),
    days: (a, b) => b.ev.n - a.ev.n
  }[state.sort];
  return list.sort(cmp);
}

function applyStatic() {
  document.body.classList.toggle('km', state.lang === 'km');
  document.documentElement.lang = state.lang;
  document.documentElement.setAttribute('data-theme', state.theme);
  document.querySelectorAll('[data-i18n]').forEach(el => { el.textContent = t(el.dataset.i18n); });
  document.querySelectorAll('[data-i18n-ph]').forEach(el => { el.placeholder = t(el.dataset.i18nPh); });
  document.querySelectorAll('[data-i18n-title]').forEach(el => { el.title = t(el.dataset.i18nTitle); el.setAttribute('aria-label', t(el.dataset.i18nTitle)); });
  document.querySelectorAll('[data-gate-lang]').forEach(b => b.classList.toggle('on', b.dataset.gateLang === state.lang));
  // Homeroom view: shorter title.
  const hrView = state.view === 'homeroom';
  document.querySelector('header h1').textContent = hrView ? t('titleHr') : t('title');
  $('langBtn').textContent = t('langBtn');
  $('search').placeholder = t('search');
  document.querySelectorAll('[data-filter]').forEach(b => b.classList.toggle('on', b.dataset.filter === state.filter));
  document.querySelectorAll('[data-view]').forEach(b => b.classList.toggle('on', b.dataset.view === state.view));
}

function render() {
  applyStatic();
  const rows = computeRows();
  const c = { total: rows.length, ontime: 0, late: 0, notsub: 0, lateSum: 0, overdue: 0 };
  rows.forEach(r => {
    c[r.ev.key]++;
    if (r.ev.key === 'late') c.lateSum += r.ev.n;
    if (r.ev.key === 'notsub' && r.ev.n > 0) c.overdue++;
  });
  $('sTotal').textContent = c.total;
  $('sOn').textContent = c.ontime;
  $('sLate').textContent = c.late;
  $('sNot').textContent = c.notsub;
  $('sPct').textContent = c.total ? `${Math.round((c.ontime + c.late) / c.total * 100)}% ${t('pct')}` : '';
  $('sLateAvg').textContent = c.late ? `${t('avgLate')} ${(c.lateSum / c.late).toFixed(1)}` : '';
  $('sNotHint').textContent = `${t('notHint')}: ${c.overdue}`;

  const counts = { all: c.total, ontime: c.ontime, late: c.late, notsub: c.notsub };
  document.querySelectorAll('[data-filter] .cnt').forEach(el => { el.textContent = counts[el.parentElement.dataset.filter]; });

  // The homeroom view has its own list, so hide the teacher-only controls there.
  const isHr = state.view === 'homeroom';
  $('stats').style.display = isHr ? 'none' : '';
  $('filterBar').style.display = isHr ? 'none' : '';
  $('sort').style.display = isHr ? 'none' : '';
  $('hrBar').style.display = isHr ? 'flex' : 'none';
  $('search').placeholder = isHr ? t('hrSearch') : t('search');

  // The student-cards view has its own search and filters, so hide the teacher tracker controls.
  const isCards = state.view === 'cards';
  if (isCards) {
    $('stats').style.display = 'none';
    $('filterBar').style.display = 'none';
    $('sort').style.display = 'none';
    $('search').style.display = 'none';
    $('hrBar').style.display = 'none';
    renderCards();
    return;
  }
  $('search').style.display = '';

  let html;
  if (isHr) html = renderHomeroom();
  else if (state.view === 'table') html = renderTable(visibleRows(rows));
  else if (state.view === 'board') html = renderBoard(rows.filter(r => r.ev.key === 'notsub'));
  else html = renderCharts(rows);
  $('content').innerHTML = html;
}

// ---- Student cards view (reads the yearly student list; admin edits card status) ----
const cdFetchAll = async build => {
  let out = [], from = 0;
  for (;;) {
    const { data, error } = await build().range(from, from + 999);
    if (error) throw error;
    out = out.concat(data);
    if (data.length < 1000) break;
    from += 1000;
  }
  return out;
};

async function loadCards() {
  const cd = state.cd;
  cd.loading = true; cd.error = '';
  try {
    const { data: sess } = await sb.auth.getSession();
    cd.admin = state.role === 'admin' && !!(sess && sess.session);
    if (!cd.year || !cd.years.length) {
      const yrs = await cdFetchAll(() => sb.from('students_yearly').select('academic_year').order('academic_year'));
      cd.years = [...new Set(yrs.map(r => r.academic_year))].sort().reverse();
      if (!cd.years.includes(cd.year)) cd.year = cd.years[0] || '';
    }
    await loadCardYear();
  } catch (err) {
    cd.error = err.message || t('cdLoadErr');
  }
  cd.loading = false; cd.loaded = true;
  // The table layout depends on whether admin is signed in, so rebuild it once the check is done.
  const bar = document.getElementById('cdBar');
  if (bar) bar.remove();
  renderCards();
}

async function loadCardYear() {
  const cd = state.cd;
  cd.students = []; cd.cards = new Map();
  if (!cd.year) return;
  cd.students = (await cdFetchAll(() => sb.from('students_yearly').select('*').eq('academic_year', cd.year).order('student_id')))
    .sort((a, b) => String(a.grade || '').localeCompare(String(b.grade || ''), undefined, { numeric: true }) || String(a.name_en || '').localeCompare(String(b.name_en || '')));
  const cards = await cdFetchAll(() => sb.from('id_cards').select('*').eq('academic_year', cd.year).order('student_id'));
  cards.forEach(c => cd.cards.set(c.student_id, c));
  const grades = [...new Set(cd.students.map(s => s.grade).filter(Boolean))].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  if (cd.grade && !grades.includes(cd.grade)) cd.grade = '';
  if (cd.sex && !cdSexValues().includes(cd.sex)) cd.sex = '';
}

// Distinct sex values in the loaded list (taken from the file, so the wording matches it).
function cdSexValues() {
  return [...new Set(state.cd.students.map(s => s.sex).filter(Boolean))].sort((a, b) => a.localeCompare(b));
}

function fillCdControls(grades) {
  const cd = state.cd;
  const grade = grades || [...new Set(cd.students.map(s => s.grade).filter(Boolean))].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  $('cdYear').innerHTML = cd.years.map(y => `<option value="${esc(y)}">${esc(y)}</option>`).join('');
  $('cdYear').value = cd.year;
  $('cdGrade').innerHTML = `<option value="">${t('cdAllGrades')}</option>` + grade.map(g => `<option value="${esc(g)}">${esc(g)}</option>`).join('');
  $('cdGrade').value = cd.grade;
  if (cd.admin) {
    $('cdCard').innerHTML = `<option value="all">${t('cdAll')}</option><option value="has">${t('cdHasOpt')}</option><option value="no">${t('cdNoOpt')}</option>`;
    $('cdCard').value = cd.card;
  }
}

function cdFiltered() {
  const cd = state.cd, q = cd.q.trim().toLowerCase();
  return cd.students.filter(s => {
    if (cd.grade && s.grade !== cd.grade) return false;
    if (cd.sex && s.sex !== cd.sex) return false;
    if (q && ![s.student_id, s.name_en, s.name_km].some(v => String(v || '').toLowerCase().includes(q))) return false;
    if (cd.admin && cd.card !== 'all') {
      const has = !!(cd.cards.get(s.student_id) || {}).has_card;
      if (cd.card === 'has' && !has) return false;
      if (cd.card === 'no' && has) return false;
    }
    return true;
  });
}

function cardsShell() {
  const cd = state.cd;
  const admin = cd.admin;
  return `<div class="toolbar" id="cdBar" style="margin-top:0">
      <select id="cdYear" aria-label="${t('cdYear')}"></select>
      <input type="search" id="cdQ" placeholder="${t('cdSearch')}" value="${esc(cd.q)}" style="flex:1;min-width:200px">
      <select id="cdGrade" aria-label="${t('cdAllGrades')}"></select>
      ${admin ? '<select id="cdCard" aria-label="' + t('cdStatus') + '"></select>' : ''}
      ${admin ? '<button class="btn ghost sm" type="button" id="cdImp">' + t('cdImport') + '</button>' : ''}
      ${admin ? '<button class="btn ghost sm" type="button" id="cdAdd">' + t('cdAddBtn') + '</button>' : ''}
      ${admin ? '<button class="btn ghost sm" type="button" id="cdCopy">' + t('cdCopyBtn') + '</button>' : ''}
      ${admin ? '<button class="btn ghost sm cd-danger" type="button" id="cdDel">' + t('cdDel') + '</button>' : ''}
      <button class="btn ghost sm" type="button" id="cdExp">${t('cdExport')}</button>
      <span class="cd-stat" id="cdStat"></span>
    </div>
    <p class="cd-note">${admin ? t('cdAdminNote') : t('cdViewNote')}</p>
    <div class="table-wrap tbl-scroll"><table class="cd-tbl"><thead><tr>
      <th>#</th><th>${t('cdId')}</th><th>${t('cdNameEn')}</th><th>${t('cdNameKm')}</th><th>${t('cdSex')}</th><th>${t('cdGroup')}</th><th>${t('cdGrade')}</th>
      <th>${admin ? `<input type="checkbox" id="cdAll" title="${t('cdAllTip')}" aria-label="${t('cdAllTip')}"> ` : ''}${t('cdHasCol')}</th><th>${t('cdStatus')}</th><th>${t('cdNote')}</th>
    </tr></thead><tbody id="cdRows"></tbody></table></div>`;
}

function renderCardStat() {
  const cd = state.cd;
  const total = cd.students.length;
  const has = cd.students.filter(s => (cd.cards.get(s.student_id) || {}).has_card).length;
  const stat = $('cdStat');
  if (stat) stat.textContent = `${t('cdTotal')}: ${total} · ${t('cdHas')}: ${has} · ${t('cdNo')}: ${total - has}`;
}

function renderCardRows() {
  const cd = state.cd;
  renderCardStat();
  const cols = 10;
  const body = $('cdRows');
  if (!body) return;
  if (cd.error) { body.innerHTML = `<tr><td colspan="${cols}" class="empty">${esc(cd.error)}</td></tr>`; return; }
  if (!cd.year) { body.innerHTML = `<tr><td colspan="${cols}" class="empty">${t('cdNoData')}</td></tr>`; return; }
  const list = cdFiltered();
  // Header tick reflects whether every student shown has a card.
  const all = document.getElementById('cdAll');
  if (all) all.checked = list.length > 0 && list.every(s => !!(cd.cards.get(s.student_id) || {}).has_card);
  if (!list.length) { body.innerHTML = `<tr><td colspan="${cols}" class="empty">${t('cdNoMatch')}</td></tr>`; return; }
  body.innerHTML = list.map((s, i) => {
    const c = cd.cards.get(s.student_id) || {};
    // Admin: students without a card get their names highlighted in red.
    const red = !c.has_card ? ' class="cd-red"' : '';
    // Viewers see the same columns, but the inputs are disabled.
    const ro = cd.admin ? '' : ' disabled';
    const cells = `
      <td><input type="checkbox" data-cd="has" ${c.has_card ? 'checked' : ''}${ro}></td>
      <td class="cd-status"><input type="date" data-cd="printed" value="${esc(c.printed_on || '')}"${ro}><div class="cd-save${c.has_card ? ' ok' : ''}" data-cd-save>${c.has_card ? esc(t('cdSaved')) : ''}</div></td>
      <td><input type="text" data-cd="note" value="${esc(c.note || '')}" style="width:160px"${ro}></td>`;
    return `<tr data-sid="${esc(s.student_id)}"><td>${i + 1}</td><td>${esc(s.student_id)}</td><td${red}>${esc(s.name_en)}</td><td${red}>${esc(s.name_km)}</td><td>${esc(s.sex)}</td><td>${esc(s.stu_group)}</td><td>${esc(s.grade)}</td>${cells}</tr>`;
  }).join('');
}

function renderCards() {
  const cd = state.cd;
  if (!cd.loaded && !cd.loading) { loadCards(); }
  if (!document.getElementById('cdBar')) {
    $('content').innerHTML = cardsShell();
    fillCdControls();
  }
  if (!cd.loaded) { $('cdRows').innerHTML = `<tr><td colspan="10" class="empty">…</td></tr>`; return; }
  renderCardRows();
}

// ---- Student list import (admin): replaces one academic year's list, keeps card records ----
let cdImpRows = null;
const cdKey = s => String(s || '').toLowerCase().replace(/[^a-z]/g, '');
const CD_COLS = { n: 'no_in_list', no: 'no_in_list', nameinenglish: 'name_en', nameinkhmer: 'name_km', studentid: 'student_id', sex: 'sex',
  stugroup: 'stu_group', grade: 'grade', dateofbirth: 'dob', oldnew: 'old_new', academics: 'academics' };
function cdIsoDate(v) {
  if (v === '' || v == null) return null;
  if (typeof v === 'number') { const d = XLSX.SSF.parse_date_code(v); return d ? `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}` : null; }
  if (v instanceof Date) return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}-${String(v.getDate()).padStart(2, '0')}`;
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : null;
}
// Loose header matching: finds the header row by its Student ID column, then maps the other columns by keyword.
const CD_FIELDS = [
  ['student_id', k => k.includes('studentid') || k === 'stdid'],
  ['no_in_list', k => k === 'n' || k === 'no' || k === 'number'],
  ['name_en', k => k.includes('name') && k.includes('english')],
  ['name_km', k => k.includes('name') && k.includes('khmer')],
  ['sex', k => k === 'sex' || k.includes('gender')],
  ['stu_group', k => k === 'stugroup' || k === 'group'],
  ['grade', k => k.includes('grade') || k.includes('class')],
  ['dob', k => k.includes('birth') || k === 'dob'],
  ['old_new', k => k === 'oldnew'],
  ['academics', k => k.includes('academ')],
];
const CD_LABEL = { name_en: 'ឈ្មោះ (EN)', name_km: 'ឈ្មោះ (KM)', sex: 'ភេទ', stu_group: 'ក្រុម', grade: 'ថ្នាក់', dob: 'ថ្ងៃកំណើត', old_new: 'ចាស់/ថ្មី', academics: 'ការសិក្សា', no_in_list: 'Nº' };
function cdParseStudents(wb) {
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
  const hi = rows.findIndex(r => r.some(c => cdKey(c).includes('studentid')));
  if (hi < 0) return null;
  const map = {};
  rows[hi].forEach((c, idx) => {
    const k = cdKey(c);
    if (!k) return;
    for (const [field, test] of CD_FIELDS) if (map[field] == null && test(k)) { map[field] = idx; break; }
  });
  // Only these are required; the others are optional and may be missing from the file.
  const missing = ['name_en', 'name_km', 'sex', 'stu_group', 'grade'].filter(f => map[f] == null).map(f => CD_LABEL[f]);
  const out = [], seen = new Set();
  for (const r of rows.slice(hi + 1)) {
    const sid = String(r[map.student_id] ?? '').trim();
    if (!sid) continue;
    if (seen.has(sid)) throw new Error(t('cdImpDup').replace('{id}', sid));
    seen.add(sid);
    const txt = k => (map[k] != null ? String(r[map[k]] ?? '').trim() || null : null);
    out.push({
      student_id: sid,
      no_in_list: map.no_in_list != null && r[map.no_in_list] !== '' ? Number(r[map.no_in_list]) || null : null,
      name_en: txt('name_en'), name_km: txt('name_km'),
      sex: txt('sex'), stu_group: txt('stu_group'), grade: txt('grade'),
      dob: map.dob != null ? cdIsoDate(r[map.dob]) : null,
      old_new: txt('old_new'), academics: txt('academics')
    });
  }
  return { list: out, missing };
}
function openCdImport() {
  cdImpRows = null;
  $('cdImpYear').value = state.cd.year || '';
  $('cdImpFile').value = '';
  $('cdImpMsg').textContent = '';
  $('cdImpGo').disabled = true;
  $('cdImpDlg').showModal();
}
$('cdImpCancel').addEventListener('click', () => $('cdImpDlg').close());
$('cdImpFile').addEventListener('change', async e => {
  cdImpRows = null; $('cdImpGo').disabled = true;
  const f = e.target.files[0];
  $('cdImpMsg').textContent = '';
  if (!f) return;
  try {
    const wb = XLSX.read(await f.arrayBuffer(), { type: 'array', cellDates: true });
    const res = cdParseStudents(wb);
    if (!res || !res.list.length) { $('cdImpMsg').textContent = t('cdImpBad'); return; }
    cdImpRows = res.list;
    let msg = t('cdImpCount').replace('{n}', res.list.length);
    if (res.missing.length) msg += '\n' + t('cdImpMissing').replace('{f}', res.missing.join(', '));
    $('cdImpMsg').textContent = msg;
    $('cdImpGo').disabled = false;
  } catch (err) { $('cdImpMsg').textContent = err.message || t('cdImpBad'); }
});
$('cdImpGo').addEventListener('click', async () => {
  const cd = state.cd;
  const year = $('cdImpYear').value.trim();
  if (!cd.admin) { $('cdImpMsg').textContent = t('cdImpNoAdmin'); return; }
  if (!year) { $('cdImpMsg').textContent = t('cdImpNeedYear'); return; }
  if (!cdImpRows) return;
  if (cd.years.includes(year) && !confirm(t('cdImpReplace'))) return;
  $('cdImpGo').disabled = true;
  try {
    $('cdImpMsg').textContent = t('cdImpBusy');
    const del = await sb.from('students_yearly').delete().eq('academic_year', year);
    if (del.error) throw del.error;
    const rows = cdImpRows.map(r => ({ ...r, academic_year: year }));
    for (let i = 0; i < rows.length; i += 300) {
      const { error } = await sb.from('students_yearly').insert(rows.slice(i, i + 300));
      if (error) throw error;
    }
    $('cdImpDlg').close();
    cd.years = []; cd.year = year; cd.grade = ''; cd.loaded = false;
    await loadCards();
  } catch (err) {
    $('cdImpMsg').textContent = err.message || t('cdFail');
    $('cdImpGo').disabled = false;
  }
});
$('content').addEventListener('click', e => {
  if (state.view !== 'cards') return;
  if (e.target.id === 'cdImp') {
    if (!state.cd.admin) { toast(t('cdImpNoAdmin')); return; }
    openCdImport();
  } else if (e.target.id === 'cdDel') {
    deleteCdYear();
  } else if (e.target.id === 'cdExp') {
    exportCdExcel();
  } else if (e.target.id === 'cdAdd') {
    openCdAdd();
  } else if (e.target.id === 'cdCopy') {
    copyCdFromPrev();
  }
});

// Copies "has card" from the previous academic year to the selected year, for students who have no card yet here.
async function copyCdFromPrev() {
  const cd = state.cd;
  if (!cd.admin) { toast(t('cdImpNoAdmin')); return; }
  // cd.years is newest first, so the previous year is the next one in the list.
  const src = cd.years[cd.years.indexOf(cd.year) + 1];
  if (!src) { toast(t('cdCopyNone')); return; }
  const had = await cdFetchAll(() => sb.from('id_cards').select('student_id').eq('academic_year', src).eq('has_card', true));
  const hadSet = new Set(had.map(r => r.student_id));
  const list = cd.students.filter(s => hadSet.has(s.student_id) && !(cd.cards.get(s.student_id) || {}).has_card);
  if (!list.length) { toast(t('cdCopyNothing')); return; }
  if (!confirm(t('cdCopyConfirm').replace('{src}', src).replace('{cur}', cd.year).replace('{n}', list.length))) return;
  await setCdCards(list, true, false);
}

// ---- Add one new student to the selected year (admin) ----
const CDA_IDS = ['cdaId', 'cdaEn', 'cdaKm', 'cdaSex', 'cdaGroup', 'cdaGrade'];
function openCdAdd() {
  const cd = state.cd;
  if (!cd.admin) { toast(t('cdImpNoAdmin')); return; }
  if (!cd.year) { toast(t('cdDelNoYear')); return; }
  CDA_IDS.forEach(id => { $(id).value = ''; });
  $('cdaMsg').textContent = '';
  $('cdaDlg').showModal();
  $('cdaId').focus();
}
$('cdaCancel').addEventListener('click', () => $('cdaDlg').close());
$('cdaSave').addEventListener('click', async () => {
  const cd = state.cd;
  const v = id => $(id).value.trim();
  const sid = v('cdaId');
  if (!cd.admin) { $('cdaMsg').textContent = t('cdImpNoAdmin'); return; }
  if (!sid) { $('cdaMsg').textContent = t('cdaNeedId'); return; }
  if (!v('cdaEn') && !v('cdaKm')) { $('cdaMsg').textContent = t('cdaNeedName'); return; }
  if (cd.students.some(s => s.student_id === sid)) { $('cdaMsg').textContent = t('cdImpDup').replace('{id}', sid); return; }
  const row = { academic_year: cd.year, student_id: sid, name_en: v('cdaEn') || null, name_km: v('cdaKm') || null,
    sex: v('cdaSex') || null, stu_group: v('cdaGroup') || null, grade: v('cdaGrade') || null };
  $('cdaSave').disabled = true;
  const { error } = await sb.from('students_yearly').insert(row);
  $('cdaSave').disabled = false;
  if (error) { $('cdaMsg').textContent = error.message || t('cdFail'); return; }
  $('cdaDlg').close();
  await loadCardYear();
  fillCdControls();
  renderCardRows();
  toast(t('cdaDone'));
});

// Exports the list as currently shown, in the same column layout as the import file.
function exportCdExcel() {
  const cd = state.cd;
  const list = cdFiltered();
  if (!list.length) { toast(t('cdNoMatch')); return; }
  const rows = list.map((s, i) => {
    const c = cd.cards.get(s.student_id) || {};
    const r = { 'No.': i + 1, 'Student ID': s.student_id, 'Student Name English': s.name_en, 'Student Name Khmer': s.name_km,
      'Gender English': s.sex, 'Group': s.stu_group, 'Grade/Class': s.grade };
    r['Has card'] = c.has_card ? 'Yes' : 'No';
    r['Status'] = c.has_card ? 'មានកាត' : 'មិនទាន់មានកាត';
    r['Received on'] = c.received_on || '';
    r['Note'] = c.note || '';
    return r;
  });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), (cd.year || 'students').slice(0, 31));
  XLSX.writeFile(wb, `students-${cd.year || 'all'}.xlsx`);
}

// Sets the card status for many students at once (used by the header tick box).
async function setCdCards(list, value, clear) {
  const cd = state.cd;
  const stamp = new Date().toISOString();
  const rows = list.map(s => {
    const c = cd.cards.get(s.student_id) || {};
    return { academic_year: cd.year, student_id: s.student_id, has_card: value,
      printed_on: clear ? null : (c.printed_on || null), received_on: clear ? null : (c.received_on || null),
      note: clear ? null : (c.note || null), updated_at: stamp };
  });
  for (let i = 0; i < rows.length; i += 300) {
    const { error } = await sb.from('id_cards').upsert(rows.slice(i, i + 300), { onConflict: 'academic_year,student_id' });
    if (error) { toast(t('cdFail')); renderCardRows(); return; }
  }
  rows.forEach(r => cd.cards.set(r.student_id, r));
  renderCardRows();
  toast(`${t('cdSaved')} (${rows.length})`);
}

// Deletes one academic year: its student list and its card records. Needs the year typed out exactly.
async function deleteCdYear() {
  const cd = state.cd;
  const y = cd.year;
  if (!cd.admin) { toast(t('cdImpNoAdmin')); return; }
  if (!y) { toast(t('cdDelNoYear')); return; }
  const typed = prompt(t('cdDelPrompt').replace('{y}', y));
  if (typed === null) return;
  if (typed.trim() !== y) { toast(t('cdDelWrong')); return; }
  try {
    const c = await sb.from('id_cards').delete().eq('academic_year', y);
    if (c.error) throw c.error;
    const st = await sb.from('students_yearly').delete().eq('academic_year', y);
    if (st.error) throw st.error;
    toast(t('cdDelDone').replace('{y}', y));
    cd.years = []; cd.year = ''; cd.grade = ''; cd.loaded = false;
    await loadCards();
  } catch (err) {
    toast(err.message || t('cdFail'));
  }
}

// One delegated listener for the cards view: the table is rebuilt on each change.
async function saveCard(tr) {
  const cd = state.cd;
  const get = k => tr.querySelector(`[data-cd="${k}"]`);
  const sid = tr.dataset.sid;
  const row = {
    academic_year: cd.year, student_id: sid,
    has_card: get('has').checked,
    printed_on: get('printed').value || null,
    received_on: (cd.cards.get(sid) || {}).received_on || null,
    note: get('note').value.trim() || null,
    updated_at: new Date().toISOString()
  };
  const st = tr.querySelector('[data-cd-save]');
  st.textContent = t('cdSaving'); st.className = 'cd-save';
  const { error } = await sb.from('id_cards').upsert(row, { onConflict: 'academic_year,student_id' });
  if (error) { st.textContent = t('cdFail'); st.className = 'cd-save err'; return; }
  cd.cards.set(sid, row);
  // Names are highlighted only while the student has no card.
  tr.querySelectorAll('td:nth-child(3), td:nth-child(4)').forEach(td => td.classList.toggle('cd-red', !row.has_card));
  // A tick shows "saved" in the status cell; unticking shows nothing.
  if (row.has_card) { st.textContent = t('cdSaved'); st.className = 'cd-save ok'; }
  else { st.textContent = ''; st.className = 'cd-save'; }
  // Keep the "saved" text on screen; only the counts and a status filter need a refresh.
  renderCardStat();
  if (cd.card !== 'all') renderCardRows();
}

$('content').addEventListener('input', e => {
  if (state.view === 'cards' && e.target.id === 'cdQ') { state.cd.q = e.target.value; renderCardRows(); }
});
$('content').addEventListener('change', async e => {
  if (state.view !== 'cards') return;
  const cd = state.cd, id = e.target.id;
  if (id === 'cdYear') {
    cd.year = e.target.value; cd.grade = '';
    try { await loadCardYear(); } catch (err) { cd.error = err.message || t('cdLoadErr'); }
    fillCdControls(); renderCardRows(); return;
  }
  if (id === 'cdGrade') { cd.grade = e.target.value; renderCardRows(); return; }
  if (id === 'cdCard') { cd.card = e.target.value; renderCardRows(); return; }
  if (id === 'cdAll') {
    if (!cd.admin) { toast(t('cdNoSession')); e.target.checked = !e.target.checked; return; }
    const want = e.target.checked;
    if (want) {
      const list = cdFiltered().filter(s => !(cd.cards.get(s.student_id) || {}).has_card);
      if (list.length) await setCdCards(list, true, false);
      return;
    }
    // Untick clears everything recorded for the students shown: card status, received date, note and printed date.
    const list = cdFiltered().filter(s => {
      const c = cd.cards.get(s.student_id) || {};
      return c.has_card || c.received_on || c.note || c.printed_on;
    });
    if (!list.length) return;
    if (!confirm(t('cdClearConfirm').replace('{n}', list.length))) { e.target.checked = true; return; }
    await setCdCards(list, false, true);
    return;
  }
  if (e.target.dataset.cd) {
    if (!cd.admin) { toast(t('cdNoSession')); return; }
    const tr = e.target.closest('tr[data-sid]');
    if (tr) saveCard(tr);
  }
});

function renderTable(rows) {
  if (!rows.length) return `<div class="empty">${t('empty')}</div>`;
  return `<div class="table-wrap tbl-scroll"><table><thead><tr>
    <th>${t('no')}</th><th>${t('nameEn')}</th><th>${t('nameKm')}</th><th>${t('subject')}</th><th>${t('classes')}</th>
    <th>${t('dueCol')}</th><th>${t('submittedCol')}</th><th>${t('status')}</th><th>${t('days')}</th>
    <th>${t('remark')}</th><th>${t('actions')}</th>
  </tr></thead><tbody>
  ${rows.map((r, i) => `<tr>
    <td class="idx">${i + 1}</td>
    <td><strong>${esc(r.name_en)}</strong></td>
    <td>${esc(r.name_km)}</td>
    <td>${esc(r.subject)}</td>
    <td><span class="code">${esc(r.classes)}</span></td>
    <td>${fmt(calcDue(r))}</td>
    <td><input type="date" value="${r.submitted_date || ''}" data-sub="${r.id}" ${state.role === 'viewer' ? 'disabled' : ''} /></td>
    <td><span class="pill ${r.ev.key}">${t(STATUS_KEY[r.ev.key])}</span></td>
    <td class="days ${r.ev.key}">${dayLabel(r.ev)}</td>
    <td class="muted">${esc(r.remark)}</td>
    <td><button class="btn sm" data-edit="${r.id}">${t('edit')}</button>
        <button class="btn sm danger" data-del="${r.id}">${t('del')}</button></td>
  </tr>`).join('')}
  </tbody></table></div>`;
}

function renderBoard(rows) {
  if (!rows.length) return `<div class="empty">${t('empty')}</div>`;
  return `<div class="board">${rows.map(r => `
    <div class="bcard">
      <strong>${esc(r.name_en)}</strong>
      ${r.name_km ? `<div class="muted">${esc(r.name_km)}</div>` : ''}
      <div class="muted">${esc(r.subject)} · ${esc(r.classes)}</div>
      <div class="days notsub" style="margin-top:6px">${dayLabel(r.ev)}</div>
    </div>`).join('')}</div>`;
}

function renderCharts(rows) {
  if (!rows.length) return `<div class="empty">${t('empty')}</div>`;
  const groups = {};
  rows.forEach(r => {
    const k = r.subject || '—';
    groups[k] ||= { ontime: 0, late: 0, notsub: 0, total: 0 };
    groups[k][r.ev.key]++;
    groups[k].total++;
  });
  const pct = (x, total) => (total ? (x / total * 100) : 0).toFixed(2) + '%';
  const bars = Object.entries(groups).sort((a, b) => b[1].total - a[1].total).map(([k, g]) => `
    <div style="margin:14px 0">
      <div style="display:flex;justify-content:space-between;margin-bottom:4px"><strong>${esc(k)}</strong><span class="muted">${g.total}</span></div>
      <div class="bar">
        <span style="width:${pct(g.ontime, g.total)};background:#1b9a5e"></span>
        <span style="width:${pct(g.late, g.total)};background:#e0931c"></span>
        <span style="width:${pct(g.notsub, g.total)};background:#d33a4b"></span>
      </div>
    </div>`).join('');
  return `<h3 style="margin:4px 0">${t('chartTitle')}</h3>${bars}
    <div class="legend">
      <span><i class="dot" style="background:#1b9a5e"></i>${t('lgOn')}</span>
      <span><i class="dot" style="background:#e0931c"></i>${t('lgLate')}</span>
      <span><i class="dot" style="background:#d33a4b"></i>${t('lgNot')}</span>
    </div>`;
}

function toast(msg) {
  const el = $('toast');
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(toast._t);
  toast._t = setTimeout(() => el.classList.remove('show'), 2200);
}

function fail(err) {
  console.error(err);
  toast(`${t('errSave')}: ${err.message || err}`);
}

function setCloud(s) {
  $('cloud').textContent = s === 'ok' ? t('cloudOk') : s === 'error' ? t('cloudErr') : t('cloudLoading');
}

async function loadAll() {
  setCloud('loading');
  const [s, tc] = await Promise.all([
    sb.from('app_settings').select('*').eq('id', 1).maybeSingle(),
    sb.from('teachers').select('*').order('name_en')
  ]);
  if (s.error || tc.error) {
    setCloud('error');
    toast(t('errLoad'));
    console.error(s.error || tc.error);
    return;
  }
  state.settings = s.data || {};
  state.teachers = tc.data || [];
  renderQuarters();
  $('calcDate').value = todayStr();
  setCloud('ok');
  await loadHomeroom();
  render();
}

async function saveSetting(patch) {
  if (guardWrite()) return;
  const { error } = await sb.from('app_settings').update(patch).eq('id', 1);
  if (error) return fail(error);
  Object.assign(state.settings, patch);
  toast(t('saved'));
  renderQuarters();
  render();
}

async function updateTeacher(id, patch) {
  if (guardWrite()) return;
  const { error } = await sb.from('teachers').update({ ...patch, updated_at: new Date().toISOString() }).eq('id', id);
  if (error) return fail(error);
  Object.assign(state.teachers.find(x => x.id === id), patch);
  toast(t('saved'));
  render();
}

async function removeTeacher(id) {
  if (guardWrite()) return;
  if (!confirm(t('confirmDel'))) return;
  const { error } = await sb.from('teachers').delete().eq('id', id);
  if (error) return fail(error);
  await loadAll();
}

const FIELDS = ['name_en', 'name_km', 'subject', 'classes', 'due_date', 'submitted_date', 'remark'];

function openForm(id) {
  if (guardWrite()) return;
  const f = $('teacherForm');
  f.reset();
  state.editId = id || null;
  $('dlgTitle').textContent = id ? t('editTitle') : t('addTitle');
  if (id) {
    const tc = state.teachers.find(x => x.id === id);
    FIELDS.forEach(k => { f.elements[k].value = tc[k] || ''; });
  }
  $('dlg').showModal();
}

$('teacherForm').addEventListener('submit', async e => {
  e.preventDefault();
  if (guardWrite()) return;
  const f = e.target;
  const data = {};
  FIELDS.forEach(k => { data[k] = f.elements[k].value.trim() || null; });
  if (!data.name_en) return;
  const res = state.editId
    ? await sb.from('teachers').update(data).eq('id', state.editId)
    : await sb.from('teachers').insert(data);
  if (res.error) return fail(res.error);
  $('dlg').close();
  await loadAll();
  toast(t('saved'));
});

$('cancelBtn').onclick = () => $('dlg').close();
$('addBtn').onclick = () => openForm(null);

$('content').addEventListener('change', e => {
  const id = e.target.dataset.sub;
  if (id) updateTeacher(id, { submitted_date: e.target.value || null });
});

$('content').addEventListener('click', e => {
  const dc = e.target.closest('[data-duty-clear]');
  if (dc) return clearHrDuty(dc.dataset.dutyClear);
  const hr = e.target.closest('[data-hr]');
  if (hr) return openHrDialog(hr.dataset.hr);
  const ed = e.target.closest('[data-edit]');
  if (ed) return openForm(ed.dataset.edit);
  const dl = e.target.closest('[data-del]');
  if (dl) return removeTeacher(dl.dataset.del);
});

document.querySelectorAll('[data-filter]').forEach(b => b.onclick = () => { state.filter = b.dataset.filter; render(); });
document.querySelectorAll('[data-view]').forEach(b => b.onclick = () => { state.view = b.dataset.view; render(); });
$('search').oninput = e => { state.search = e.target.value; render(); };
$('sort').onchange = e => { state.sort = e.target.value; render(); };
$('hrSem').onchange = e => { state.hr.sel = e.target.value; updateHrButtons(); render(); };
$('hrBk').onclick = () => backupHomeroom();
$('hrMk').onclick = () => createOtherSemester();
$('hrDlgClose').onclick = () => $('hrDlg').close();
$('hrFile').addEventListener('change', async e => {
  const f = e.target.files[0];
  e.target.value = '';
  if (f) await importHomeroom(f);
});

// Quarter dates (set by admin) are stored in app_settings.quarters, so every user sees the same ones.
function renderQuarters() {
  const q = state.settings.quarters || {};
  const due = state.settings.due_date || '';
  [1, 2, 3, 4].forEach(n => {
    const input = $('qDate' + n);
    input.value = q[n] || '';
    input.disabled = state.role === 'viewer';
    const label = document.querySelector(`[data-q="${n}"]`);
    label.disabled = state.role === 'viewer';
    // The quarter whose date is the one applied to the teachers is highlighted.
    const on = !!q[n] && q[n] === due;
    label.classList.toggle('on', on);
    label.parentElement.classList.toggle('on', on);
  });
}

// Each quarter's submission dates and remarks are kept in quarter_submissions, so switching quarter never loses them.
function quarterOf(date, quarters) {
  const q = quarters || state.settings.quarters || {};
  return [1, 2, 3, 4].find(n => q[n] && q[n] === date) || null;
}

// Saves the submissions shown now as the record of quarter n.
async function archiveQuarter(n) {
  const now = new Date().toISOString();
  const rows = state.teachers.filter(x => x.submitted_date || x.remark).map(x => ({
    quarter: n, teacher_id: x.id, submitted_date: x.submitted_date || null, remark: x.remark || null, updated_at: now
  }));
  const { error: delErr } = await sb.from('quarter_submissions').delete().eq('quarter', n);
  if (delErr) throw delErr;
  for (let i = 0; i < rows.length; i += 300) {
    const { error } = await sb.from('quarter_submissions').insert(rows.slice(i, i + 300));
    if (error) throw error;
  }
}

// Shows quarter n's saved submissions on the teachers. With no quarter (or nothing saved) they are blank.
async function restoreQuarter(n) {
  let saved = [];
  if (n) {
    const { data, error } = await sb.from('quarter_submissions').select('teacher_id, submitted_date, remark').eq('quarter', n);
    if (error) throw error;
    saved = data || [];
  }
  const byId = new Map(saved.map(r => [r.teacher_id, r]));
  const now = new Date().toISOString();
  const rows = state.teachers.map(x => {
    const r = byId.get(x.id) || {};
    return { id: x.id, name_en: x.name_en, submitted_date: r.submitted_date || null, remark: r.remark || null, due_date: null, updated_at: now };
  });
  for (let i = 0; i < rows.length; i += 300) {
    const { error } = await sb.from('teachers').upsert(rows.slice(i, i + 300), { onConflict: 'id' });
    if (error) throw error;
  }
}

// Sets the applied quarter date for all teachers. Switching quarter saves the one being left and shows the one being entered.
// Re-picking the same quarter only clears the teachers' due dates.
// quarters: optional new quarter map to save with it.
async function applyDueDate(due, quarters) {
  if (guardWrite()) return;
  const oldDue = state.settings.due_date || null;
  try {
    if (due !== oldDue) {
      const from = quarterOf(oldDue);
      const to = quarterOf(due, quarters);
      if (from) await archiveQuarter(from);
      await restoreQuarter(to);
    } else {
      const { error } = await sb.from('teachers').update({ due_date: null }).not('id', 'is', null);
      if (error) throw error;
    }
  } catch (err) { return fail(err); }
  await saveSetting(quarters ? { due_date: due, quarters } : { due_date: due });
  // Reload so the list shows the new date, not the teachers' old dates still held in memory.
  await loadAll();
}

[1, 2, 3, 4].forEach(n => {
  // Picking a quarter date saves it and applies it to all teachers (admin only).
  $('qDate' + n).addEventListener('change', e => {
    if (guardWrite()) { renderQuarters(); return; }
    const date = e.target.value || null;
    const quarters = { ...(state.settings.quarters || {}), [n]: date };
    if (date) applyDueDate(date, quarters);
    else saveSetting({ quarters });
  });
  // Clicking a quarter label applies that quarter's saved date to all teachers.
  document.querySelector(`[data-q="${n}"]`).addEventListener('click', () => {
    const date = (state.settings.quarters || {})[n];
    if (!date) return toast(t('qNone'));
    applyDueDate(date);
  });
});

// The calculation date is always the device's date, so it is not saved or editable.
// Refresh it if the page stays open past midnight.
let lastDay = todayStr();
setInterval(() => {
  const now = todayStr();
  if (now !== lastDay) {
    lastDay = now;
    $('calcDate').value = now;
    render();
  }
}, 60000);

$('resetBtn').onclick = async () => {
  if (guardWrite()) return;
  if (!confirm(t('confirmReset'))) return;
  const { error } = await sb.from('teachers').update({ submitted_date: null }).not('id', 'is', null);
  if (error) return fail(error);
  await loadAll();
};

$('clearBtn').onclick = async () => {
  if (guardWrite()) return;
  if (!confirm(t('confirmClear'))) return;
  const { error } = await sb.from('teachers').delete().not('id', 'is', null);
  if (error) return fail(error);
  await loadAll();
};

$('refreshBtn').onclick = loadAll;

$('langBtn').onclick = () => {
  state.lang = state.lang === 'km' ? 'en' : 'km';
  localStorage.setItem('lang', state.lang);
  render();
};

$('themeBtn').onclick = () => {
  state.theme = state.theme === 'dark' ? 'light' : 'dark';
  localStorage.setItem('theme', state.theme);
  applyStatic();
};

// Imports the school's full schedule workbook (TIMESHEET layout).
// Returns false when the file is not in that layout, so the simple importer runs instead.
async function importTimesheet(file) {
  const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
  const order = [...wb.SheetNames].sort((a, b) => (b === 'TIMESHEET') - (a === 'TIMESHEET'));
  let parsed = null;
  for (const name of order) {
    const p = parseTimesheet(wb.Sheets[name]);
    if (p && p.length) { parsed = p; break; }
  }
  if (!parsed) return false;

  const byName = new Map(state.teachers.map(x => [x.name_en.toLowerCase(), x]));
  const ops = [];
  const inserts = [];
  let updated = 0;
  parsed.forEach(r => {
    const ex = byName.get(r.name_en.toLowerCase());
    if (ex) {
      // The schedule file is the source of truth for subject and classes.
      ops.push(sb.from('teachers').update({ subject: r.subject, classes: r.classes }).eq('id', ex.id));
      updated++;
    } else {
      inserts.push({ name_en: r.name_en, subject: r.subject, classes: r.classes });
    }
  });

  const inFile = new Set(parsed.map(r => r.name_en.toLowerCase()));
  const notInFile = state.teachers.filter(x => !inFile.has(x.name_en.toLowerCase())).length;

  const results = await Promise.all(ops);
  const bad = results.find(x => x.error);
  if (bad) { fail(bad.error); return true; }
  if (inserts.length) {
    const { error } = await sb.from('teachers').insert(inserts);
    if (error) { fail(error); return true; }
  }
  const tt = await importTimetable(wb);
  if (tt && tt.error) { fail(tt.error); return true; }
  await loadAll();
  const ttMsg = typeof tt === 'number' && tt > 0 ? `, ${t('ttImported')}: ${tt}` : '';
  toast(`${t('importDone')}: ${updated} updated, ${inserts.length} added, ${notInFile} not in file${ttMsg}`);
  return true;
}

// Saves the weekly timetable found in the class sheets (G6 … G12) of the schedule file.
// Replaces the same academic year + semester. Returns the number of slots, or { error }.
async function importTimetable(wb) {
  const tt = parseTimetableWorkbook(wb);
  if (!tt.slots.length || !tt.academic_year || !tt.semester) return 0;
  const del = await sb.from('teacher_timetable').delete()
    .eq('academic_year', tt.academic_year).eq('semester', tt.semester);
  if (del.error) return { error: del.error };
  const payload = tt.slots.map(s => ({ ...s, academic_year: tt.academic_year, semester: tt.semester }));
  for (let i = 0; i < payload.length; i += 400) {
    const { error } = await sb.from('teacher_timetable').insert(payload.slice(i, i + 400));
    if (error) return { error };
  }
  return payload.length;
}

$('importFile').addEventListener('change', async e => {
  if (guardWrite()) { e.target.value = ''; return; }
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  try {
    if (await importTimesheet(file)) return;
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
    if (!rows.length) return toast(t('noRows'));

    const keys = Object.keys(rows[0]);
    const pick = re => keys.find(k => re.test(k));
    const nameKeys = keys.filter(k => /ឈ្មោះ|name/i.test(k));
    const enKey = nameKeys.find(k => /\ben\b|english|អង់គ្លេស/i.test(k)) || nameKeys[0];
    const kmKey = nameKeys.find(k => k !== enKey && /ខ្មែរ|khmer|km/i.test(k)) || nameKeys.find(k => k !== enKey);
    const subjKey = pick(/subject|មុខវិជ្ជា/i);
    const classKey = pick(/class|ថ្នាក់/i);
    const remarkKey = pick(/remark|ចំណាំ|កំណត់ហេតុ/i);

    const seen = new Set();
    const incoming = rows.map(r => {
      const rec = {
        name_en: enKey ? String(r[enKey]).trim() : '',
        name_km: kmKey ? String(r[kmKey]).trim() : '',
        subject: subjKey ? String(r[subjKey]).trim() : '',
        classes: classKey ? String(r[classKey]).trim() : '',
        remark: remarkKey ? String(r[remarkKey]).trim() : ''
      };
      return rec;
    }).filter(r => {
      const key = r.name_en.toLowerCase();
      if (!key || seen.has(key)) return false;
      seen.add(key);
      return true;
    });

    const byName = new Map(state.teachers.map(x => [x.name_en.toLowerCase(), x]));
    const ops = [];
    const inserts = [];
    incoming.forEach(r => {
      // Only write non-empty values so blanks in Excel never erase existing data.
      const clean = Object.fromEntries(Object.entries(r).filter(([, v]) => v !== ''));
      const ex = byName.get(r.name_en.toLowerCase());
      if (ex) ops.push(sb.from('teachers').update(clean).eq('id', ex.id));
      else inserts.push(clean);
    });

    const results = await Promise.all(ops);
    const bad = results.find(x => x.error);
    if (bad) return fail(bad.error);
    if (inserts.length) {
      const { error } = await sb.from('teachers').insert(inserts);
      if (error) return fail(error);
    }
    await loadAll();
    toast(`${t('importDone')}: ${incoming.length}`);
  } catch (err) {
    fail(err);
  }
});

// Excel rows for the given score rows (the same columns for the export and the quarter backup).
function scoreExportData(rows) {
  return rows.map((r, i) => ({
    '#': i + 1,
    [t('nameEn')]: r.name_en,
    [t('nameKm')]: r.name_km || '',
    [t('subject')]: r.subject || '',
    [t('classes')]: r.classes || '',
    [t('dueCol')]: fmt(calcDue(r)),
    [t('submittedCol')]: fmt(r.submitted_date),
    [t('status')]: t(STATUS_KEY[r.ev.key]),
    [t('days')]: dayLabel(r.ev),
    [t('remark')]: r.remark || ''
  }));
}

$('exportBtn').onclick = () => {
  const ws = XLSX.utils.json_to_sheet(scoreExportData(visibleRows(computeRows())));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Scores');
  XLSX.writeFile(wb, `score-submission-${todayStr()}.xlsx`);
};

// Quarter backup: download all teachers' data as Excel, then clear the submission data.
// Teacher names, subjects and classes stay; submitted dates, due dates and remarks are cleared.
async function backupQuarter(n) {
  if (guardWrite()) return;
  const ws = XLSX.utils.json_to_sheet(scoreExportData(computeRows()));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, `Q${n}`);
  XLSX.writeFile(wb, `backup-Q${n}-${todayStr()}.xlsx`);
  if (!confirm(t('bkConfirm').replace('{q}', t('qLabel' + n)))) return;
  const { error } = await sb.from('teachers')
    .update({ submitted_date: null, due_date: null, remark: null }).not('id', 'is', null);
  if (error) return fail(error);
  await saveSetting({ due_date: null });
  await loadAll();
  toast(t('bkDone'));
}

document.querySelectorAll('[data-qb]').forEach(b => b.addEventListener('click', () => backupQuarter(Number(b.dataset.qb))));

// ---- Homeroom teachers (គ្រូបន្ទុកថ្នាក់) ----
const hrCombo = r => `${r.academic_year}|${r.semester}`;
const gradeKey = g => { const m = /^(\d+)/.exec(g || ''); return m ? Number(m[1]) : 0; };

async function loadHomeroom() {
  const { data, error } = await sb.from('homeroom_assignments').select('*').order('grade');
  if (error) {
    console.error(error);
    state.hr.rows = [];
    state.hr.error = true;
    return;
  }
  state.hr.rows = data || [];
  state.hr.error = false;
  await loadHrDuty();
  renderHrControls();
}

// Counts the saved duty days per homeroom teacher: key = "academic_year|semester|teacher_key".
async function loadHrDuty() {
  const { data, error } = await sb.from('homeroom_duty').select('academic_year, semester, teacher_key, day, period').limit(5000);
  if (error) { console.error(error); state.hr.duty = {}; return; }
  const map = {};
  (data || []).forEach(d => {
    const k = `${d.academic_year}|${d.semester}|${d.teacher_key}`;
    const e = map[k] || (map[k] = { n: 0, byDay: {} });
    e.n++;
    e.byDay[d.day] = d.period;
  });
  state.hr.duty = map;
}

// Deletes all duty hours of one homeroom teacher for the selected academic year + semester.
async function clearHrDuty(id) {
  if (guardWrite()) return;
  const r = state.hr.rows.find(x => String(x.id) === String(id));
  if (!r || !confirm(t('ttClearConfirm'))) return;
  const [ay, sem] = hrCombo(r).split('|');
  const del = await sb.from('homeroom_duty').delete()
    .eq('academic_year', ay).eq('semester', Number(sem)).eq('teacher_key', teacherKey(r.name_en));
  if (del.error) return fail(del.error);
  await loadHrDuty();
  render();
  toast(t('ttCleared'));
}

// Two table cells per teacher: duty-hour count (pill) and actions (admin only).
const HR_DUTY_TOTAL = 2; // duty hours each homeroom teacher must set per week

// Weekday cells (chosen period in an amber pill), the total pill, and actions for admin.
function hrDutyCells(r) {
  const d = state.hr.duty[`${hrCombo(r)}|${teacherKey(r.name_en)}`] || { n: 0, byDay: {} };
  const n = d.n;
  const done = n >= HR_DUTY_TOTAL;
  const gear = `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><circle cx="12" cy="12" r="3"/><path d="M12 2v3M12 19v3M2 12h3M19 12h3M4.9 4.9l2.1 2.1M17 17l2.1 2.1M4.9 19.1L7 17M17 7l2.1-2.1"/></svg>`;
  const days = TT_DAYS.map(day => {
    const p = d.byDay[day];
    if (!p) return '<td><span class="muted">-</span></td>';
    const label = TT_UI_PERIODS[p - 1].replace(/ (AM|PM)$/, '');
    return `<td><span class="duty-slot">${gear}${label}</span></td>`;
  }).join('');
  const pill = `<td><span class="duty-pill${done ? ' ok' : ''}">${done ? '✓ ' : ''}${n}/${HR_DUTY_TOTAL} ${t('ttHours')}</span></td>`;
  let actions = '';
  if (state.role === 'admin') {
    const pencil = `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/></svg>`;
    const trash = `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M3 6h18M8 6V4h8v2M6 6l1 14h10l1-14"/></svg>`;
    actions = `<div class="duty-actions">
        <button class="btn ghost sm" type="button" data-hr="${esc(r.id)}">${pencil}${n ? t('ttEditHours') : t('ttSetHours')}</button>
        ${n ? `<button class="btn ghost sm duty-del" type="button" data-duty-clear="${esc(r.id)}" title="${t('ttClear')}">${trash}</button>` : ''}
      </div>`;
  }
  return days + pill + (state.role === 'admin' ? `<td>${actions}</td>` : '');
}

// Fills the year/semester dropdown: years found in the data, plus the current year's two semesters.
function renderHrControls() {
  const combos = new Set(state.hr.rows.map(hrCombo));
  const now = new Date();
  const y = now.getFullYear();
  const ay = now.getMonth() >= 7 ? `${y}-${y + 1}` : `${y - 1}-${y}`;
  combos.add(`${ay}|1`);
  combos.add(`${ay}|2`);
  const list = [...combos].sort().reverse();
  // Default to semester 1 of the latest academic year that has data (keeps a choice made during the session).
  const withData = [...new Set(state.hr.rows.map(hrCombo))].sort().reverse();
  const latestAy = (withData[0] || list[0]).split('|')[0];
  const sem1 = `${latestAy}|1`;
  if (!list.includes(state.hr.sel)) state.hr.sel = list.includes(sem1) ? sem1 : (withData[0] || list[0]);
  $('hrSem').innerHTML = list.map(c => {
    const [a, s] = c.split('|');
    return `<option value="${c}">${a} · ${t('hrSemLbl')} ${s}</option>`;
  }).join('');
  $('hrSem').value = state.hr.sel;
  updateHrButtons();
}

// Backup and create buttons follow the selected semester (called whenever the selection changes).
function updateHrButtons() {
  const curSem = Number(state.hr.sel.split('|')[1]);
  $('hrBk').textContent = t('hrBk').replaceAll('{s}', curSem);
  $('hrMk').textContent = t('hrMk').replaceAll('{s}', curSem === 1 ? 2 : 1);
}

function renderHomeroom() {
  if (state.hr.error) return `<div class="empty">${t('hrError')}</div>`;
  const q = state.search.trim().toLowerCase();
  const rows = state.hr.rows
    .filter(r => hrCombo(r) === state.hr.sel)
    .filter(r => !q || [r.grade, r.name_en, r.name_km, r.subject].some(v => (v || '').toLowerCase().includes(q)))
    .sort((a, b) => gradeKey(a.grade) - gradeKey(b.grade) || a.grade.localeCompare(b.grade));
  if (!rows.length) return `<div class="empty">${t('hrNone')}</div>`;

  // Summary pills for the selected semester (not affected by the search box).
  const all = state.hr.rows.filter(r => hrCombo(r) === state.hr.sel);
  const doneCount = all.filter(r => (state.hr.duty[`${hrCombo(r)}|${teacherKey(r.name_en)}`]?.n || 0) >= HR_DUTY_TOTAL).length;
  const svgUsers = `<svg width="18" height="18" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M16 11c1.7 0 3-1.3 3-3s-1.3-3-3-3-3 1.3-3 3 1.3 3 3 3zM8 11c1.7 0 3-1.3 3-3S9.7 5 8 5 5 6.3 5 8s1.3 3 3 3zm0 2c-2.3 0-7 1.2-7 3.5V19h14v-2.5C15 14.2 10.3 13 8 13zm8 0c-.3 0-.6 0-1 .1 1.2.9 2 2 2 3.4V19h6v-2.5c0-2.3-4.7-3.5-7-3.5z"/></svg>`;
  const svgDone = `<svg width="18" height="18" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M12 2a10 10 0 100 20 10 10 0 000-20zm-2 15l-5-5 1.4-1.4L10 14.2l7.6-7.6L19 8z"/></svg>`;
  const svgPending = `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>`;
  const statsHtml = `<div class="hr-stats">
      <span class="hr-stat">${svgUsers}<span>គ្រូបន្ទុកសរុប: <b>${all.length}</b> នាក់</span></span>
      <span class="hr-stat ok">${svgDone}<span>បានដាក់ម៉ោងរួច: <b>${doneCount}</b> នាក់</span></span>
      <span class="hr-stat pending">${svgPending}<span>មិនទាន់ដាក់ម៉ោង: <b>${all.length - doneCount}</b> នាក់</span></span>
    </div>`;
  // Phone and actions are admin only. Campus is not shown in this table.
  const admin = state.role === 'admin';
  const dayHead = ['ថ្ងៃចន្ទ (Mon)', 'ថ្ងៃអង្គារ (Tue)', 'ថ្ងៃពុធ (Wed)', 'ថ្ងៃព្រហស្បតិ៍ (Thu)', 'ថ្ងៃសុក្រ (Fri)'];
  let body = '';
  rows.forEach((r, i) => {
    body += `<tr>
      <td class="idx">${i + 1}</td>
      <td><span class="class-pill">${esc(r.grade)}</span></td>
      <td><button class="hr-name hr-stack" data-hr="${esc(r.id)}"><span class="hr-km">${esc(r.name_km)}</span><span class="hr-en">${esc(r.name_en)}</span></button></td>
      <td>${esc(r.subject)}</td>
      ${admin ? `<td>${esc(r.phone)}</td>` : ''}
      ${hrDutyCells(r)}
    </tr>`;
  });
  return `${statsHtml}<div class="table-wrap hr-scroll"><table class="hr-duty"><thead><tr>
      <th>ល.រ</th><th>ថ្នាក់</th><th>ឈ្មោះគ្រូបន្ទុកថ្នាក់</th><th>មុខវិជ្ជា</th>${admin ? '<th>លេខទូរស័ព្ទ (Phone)</th>' : ''}
      ${dayHead.map(d => `<th>${d}</th>`).join('')}
      <th>ម៉ោងសរុប</th>${admin ? '<th>សកម្មភាព</th>' : ''}
    </tr></thead><tbody>${body}</tbody></table></div>
    <div class="legend">${t('hrCount')}: ${rows.length}</div>`;
}

// Labels for the timetable pop-up (days Mon–Fri; periods 1–8 by bell time).
const TT_UI_DAYS = ['ថ្ងៃចន្ទ', 'ថ្ងៃអង្គារ', 'ថ្ងៃពុធ', 'ថ្ងៃព្រហស្បតិ៍', 'ថ្ងៃសុក្រ'];
const TT_UI_PERIODS = ['8:00-8:50 AM', '9:00-9:50 AM', '10:00-10:50 AM', '11:00-11:50 AM',
  '1:00-1:50 PM', '2:00-2:50 PM', '3:00-3:50 PM', '4:00-4:50 PM'];

// One row per weekday: the homeroom duty period (admin picks and saves it).
// rows = the teacher's timetable slots, shown under each dropdown as a hint.
// duty = saved picks [{ day, period }]. editable = admin only.
function ttDutyHtml(rows, duty, editable) {
  const dutyBy = {};
  duty.forEach(d => { dutyBy[d.day] = d.period; });
  const icon = `<svg width="16" height="16" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M7 2h2v2h6V2h2v2h3v18H4V4h3V2zm13 8H4v10h16V10z"/></svg>`;
  const body = TT_DAYS.map((day, i) => {
    const opts = TT_UI_PERIODS.map((label, p) =>
      `<option value="${p + 1}"${dutyBy[day] === p + 1 ? ' selected' : ''}>${label}</option>`).join('');
    const select = `<select class="tt-select" data-day="${day}"${editable ? '' : ' disabled'}>
      <option value="">-- ជ្រើសរើសម៉ោង --</option>${opts}</select>`;
    return `<tr><td><span class="tt-day">${icon}${TT_UI_DAYS[i]}</span></td>
      <td>${select}</td></tr>`;
  }).join('');
  return `<div class="tt-wrap"><table class="tt"><thead><tr>
      <th>ថ្ងៃ (Day)</th><th>ម៉ោងការងារបន្ទុកថ្នាក់ (Drop List)</th>
    </tr></thead><tbody>${body}</tbody></table></div>
    ${editable ? `<div class="tt-actions"><button class="btn primary" type="button" id="ttSave">${t('ttSave')}</button></div>` : ''}
    <div class="legend" id="ttTotalLine">${t('ttTotal')}: ${duty.length} / ${HR_DUTY_TOTAL}</div>`;
}

// Saves the duty periods of one homeroom teacher for the selected academic year + semester.
// Replaces the teacher's previous picks: delete, then insert the days that have a period.
async function saveHrDuty(r, ay, sem) {
  if (guardWrite()) return;
  const key = teacherKey(r.name_en);
  const picks = [...$('ttBox').querySelectorAll('.tt-select')]
    .map(s => ({ day: s.dataset.day, period: Number(s.value) }))
    .filter(p => p.period);
  const btn = $('ttSave');
  if (btn) btn.disabled = true;
  try {
    const del = await sb.from('homeroom_duty').delete()
      .eq('academic_year', ay).eq('semester', sem).eq('teacher_key', key);
    if (del.error) return fail(del.error);
    if (picks.length) {
      const ins = await sb.from('homeroom_duty').insert(picks.map(p => ({
        academic_year: ay, semester: sem, teacher_key: key, day: p.day, period: p.period
      })));
      if (ins.error) return fail(ins.error);
    }
    await loadHrDuty();
    render();
    $('hrDlg').close();
    toast(t('ttSaved'));
  } finally {
    if (btn) btn.disabled = false;
  }
}

// Admin saves a homeroom teacher's name, subject and phone. If the English name changes,
// the teacher's saved duty hours move to the new name so they are not lost.
async function saveHrInfo(r) {
  if (guardWrite()) return;
  const val = id => $(id).value.replace(/\s+/g, ' ').trim();
  const name_en = val('hrEdEn');
  if (!name_en) return toast(t('hrEdNameReq'));
  const payload = {
    name_en,
    name_km: val('hrEdKm') || null,
    subject: val('hrEdSubj') || null,
    phone: val('hrEdPhone') || null
  };
  const btn = $('hrEdSave');
  if (btn) btn.disabled = true;
  try {
    const up = await sb.from('homeroom_assignments').update(payload).eq('id', r.id).select('id');
    if (up.error) return fail(up.error);
    if (!up.data || !up.data.length) return toast(t('hrEdNoRow'));
    const oldKey = teacherKey(r.name_en);
    const newKey = teacherKey(name_en);
    if (oldKey !== newKey) {
      const [ay, sm] = hrCombo(r).split('|');
      const mv = await sb.from('homeroom_duty').update({ teacher_key: newKey })
        .eq('academic_year', ay).eq('semester', Number(sm)).eq('teacher_key', oldKey);
      if (mv.error) return fail(mv.error);
    }
    Object.assign(r, payload);
    await loadHomeroom(); // refreshes the table rows and duty counts
    render();
    toast(t('hrEdSaved'));
  } finally {
    if (btn) btn.disabled = false;
  }
}

let hrDlgSeq = 0;

// Pop-up for a homeroom teacher: subject, phone (admin only) and the weekly timetable.
async function openHrDialog(id) {
  const r = state.hr.rows.find(x => String(x.id) === String(id));
  if (!r) return;
  const seq = ++hrDlgSeq;
  $('hrDlgTitle').textContent = `${t('hrClass')} ${r.grade}`;
  const line = (label, val, big) => `
    <div class="hr-line">
      <span class="hr-label">${esc(label)}</span>
      <span class="hr-val ${big ? 'big' : ''}">${esc(val) || '—'}</span>
    </div>`;
  let html;
  if (state.role === 'admin') {
    // Admin can change the teacher's details here.
    html = `<div class="hr-edit">
      <label>${esc(t('hrTeacherEn'))}<input id="hrEdEn" value="${esc(r.name_en)}"></label>
      <label>${esc(t('hrTeacherKm'))}<input id="hrEdKm" value="${esc(r.name_km)}"></label>
      <label>${esc(t('subject'))}<input id="hrEdSubj" value="${esc(r.subject)}"></label>
      <label>${esc(t('phone'))}<input id="hrEdPhone" value="${esc(r.phone)}" inputmode="tel"></label>
      <div class="tt-actions"><button class="btn primary" type="button" id="hrEdSave">${esc(t('hrEdSave'))}</button></div>
    </div>`;
  } else {
    html = line(t('hrTeacherEn'), r.name_en, true) + line(t('hrTeacherKm'), r.name_km) + line(t('subject'), r.subject);
  }
  html += `<div id="ttBox"></div>`;
  $('hrDlgBody').innerHTML = html;
  const edBtn = $('hrEdSave');
  if (edBtn) edBtn.onclick = () => saveHrInfo(r);
  $('hrDlg').showModal();

  const [ay, smStr] = state.hr.sel.split('|');
  const sem = Number(smStr) || 1;
  const key = teacherKey(r.name_en);
  const [tt, duty] = await Promise.all([
    sb.from('teacher_timetable')
      .select('academic_year, semester, day, period, grade, subject')
      .eq('teacher_key', key),
    sb.from('homeroom_duty')
      .select('day, period')
      .eq('academic_year', ay).eq('semester', sem).eq('teacher_key', key)
  ]);
  if (seq !== hrDlgSeq) return; // another teacher was opened meanwhile
  const box = $('ttBox');
  if (tt.error || duty.error) { box.innerHTML = `<div class="empty">${t('hrError')}</div>`; return; }
  // Hints use the latest academic year and semester that has timetable data for this teacher.
  const data = tt.data || [];
  const latest = data.reduce((best, x) =>
    (!best || x.academic_year > best.academic_year || (x.academic_year === best.academic_year && x.semester > best.semester)) ? x : best, null);
  const rows = latest ? data.filter(x => x.academic_year === latest.academic_year && x.semester === latest.semester) : [];
  box.innerHTML = ttDutyHtml(rows, duty.data || [], state.role === 'admin');
  const btn = $('ttSave');
  if (btn) btn.onclick = () => saveHrDuty(r, ay, sem);
  // Total line at the bottom follows the picks as the admin changes them.
  const refreshTotal = () => {
    const n = [...box.querySelectorAll('.tt-select')].filter(s => s.value).length;
    const el = $('ttTotalLine');
    if (el) el.textContent = `${t('ttTotal')}: ${n} / ${HR_DUTY_TOTAL}`;
  };
  box.querySelectorAll('.tt-select').forEach(s => s.addEventListener('change', refreshTotal));
}

// Replaces one academic year + semester with the classes in the chosen Excel file.
// Each class has one homeroom teacher, and the database rejects a teacher listed twice.
async function importHomeroom(file) {
  if (guardWrite()) return;
  const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
  const res = parseHomeroomWorkbook(wb);
  if (!res || !res.academic_year) return toast(t('hrBadFile'));

  const sem = Number(state.hr.sel.split('|')[1]) || 1;
  const msg = t('hrConfirm').replace('{y}', res.academic_year).replace('{s}', sem).replace('{n}', res.rows.length);
  if (!confirm(msg)) return;

  const del = await sb.from('homeroom_assignments').delete()
    .eq('academic_year', res.academic_year).eq('semester', sem);
  if (del.error) return fail(del.error);

  const payload = res.rows.map(r => ({
    academic_year: res.academic_year, semester: sem, campus: r.campus, grade: r.grade,
    name_en: r.name_en, name_km: r.name_km, subject: r.subject, remark: r.remark, phone: r.phone
  }));
  const ins = await sb.from('homeroom_assignments').insert(payload);
  if (ins.error) return fail(ins.error);

  state.hr.sel = `${res.academic_year}|${sem}`;
  await loadHomeroom();
  render();
  toast(`${t('hrImported')}: ${payload.length}`);
}

// Semester backup: download the selected semester's classes and duty hours as Excel,
// then clear that semester's duty hours. The class list (who teaches which class) stays.
async function backupHomeroom() {
  if (guardWrite()) return;
  const [ay, semStr] = state.hr.sel.split('|');
  const sem = Number(semStr);
  const rows = state.hr.rows.filter(r => hrCombo(r) === state.hr.sel)
    .sort((a, b) => gradeKey(a.grade) - gradeKey(b.grade) || a.grade.localeCompare(b.grade));
  if (!rows.length) return toast(t('hrBkEmpty'));

  const data = rows.map((r, i) => {
    const d = state.hr.duty[`${hrCombo(r)}|${teacherKey(r.name_en)}`] || { n: 0, byDay: {} };
    const line = {
      '#': i + 1,
      'ថ្នាក់': r.grade,
      'ឈ្មោះ (EN)': r.name_en,
      'ឈ្មោះ (KM)': r.name_km || '',
      'មុខវិជ្ជា': r.subject || '',
      'លេខទូរស័ព្ទ': r.phone || ''
    };
    TT_DAYS.forEach((day, j) => {
      const p = d.byDay[day];
      line[TT_UI_DAYS[j]] = p ? TT_UI_PERIODS[p - 1] : '';
    });
    line['ម៉ោងសរុប'] = d.n;
    return line;
  });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data), `S${sem}`);
  XLSX.writeFile(wb, `homeroom-${ay}-S${sem}-${todayStr()}.xlsx`);

  if (!confirm(t('hrBkConfirm').replaceAll('{s}', sem))) return;
  const del = await sb.from('homeroom_duty').delete()
    .eq('academic_year', ay).eq('semester', sem);
  if (del.error) return fail(del.error);
  await loadHrDuty();
  render();
  toast(t('hrBkDone').replaceAll('{s}', sem));
}

// Creates the other semester of the same academic year by copying the selected semester's class list.
// Duty hours are not copied, so the new semester starts with no hours.
async function createOtherSemester() {
  if (guardWrite()) return;
  const [ay, semStr] = state.hr.sel.split('|');
  const from = Number(semStr);
  const to = from === 1 ? 2 : 1;
  const target = `${ay}|${to}`;
  if (state.hr.rows.some(r => hrCombo(r) === target)) return toast(t('hrMkExists').replaceAll('{s}', to));
  const src = state.hr.rows.filter(r => hrCombo(r) === state.hr.sel);
  if (!src.length) return toast(t('hrBkEmpty'));
  if (!confirm(t('hrMkConfirm').replaceAll('{s}', to).replaceAll('{o}', from))) return;

  const payload = src.map(r => ({
    academic_year: ay, semester: to, campus: r.campus, grade: r.grade,
    name_en: r.name_en, name_km: r.name_km, subject: r.subject, remark: r.remark, phone: r.phone
  }));
  const ins = await sb.from('homeroom_assignments').insert(payload);
  if (ins.error) return fail(ins.error);
  state.hr.sel = target;
  await loadHomeroom();
  render();
  toast(t('hrMkDone').replaceAll('{s}', to).replaceAll('{n}', payload.length));
}

// ---- Roles: admin (full) and viewer (read-only, UI level) ----
function setRole(r) {
  state.role = r;
  document.body.classList.toggle('viewer', r === 'viewer');
}

// Returns true (and shows a message) when the current user may not change data.
function guardWrite() {
  if (state.role === 'viewer') {
    toast(t('viewerNo'));
    return true;
  }
  return false;
}

// ---- Shared-password gate ----
// Stores only the SHA-256 hash of the password, never the plain text.
const HASHES = {
  admin: '5313e5bf17148de844ff74be3663d47c6e361ca469b30a36337701233c89a15e'  // full access
};
const AUTH_KEY = 'tst_auth';

async function sha256(text) {
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
  return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
}

function startApp() {
  applyStatic();
  loadAll();
}

const savedRole = sessionStorage.getItem(AUTH_KEY);
if (savedRole === 'admin' || savedRole === 'viewer') {
  setRole(savedRole);
  startApp();
} else {
  applyStatic();
  $('gate').style.display = 'flex';
  $('gatePass').focus();
}

// Language on the sign-in screen (shared with the header button). Foreign teachers pick English here.
document.querySelectorAll('[data-gate-lang]').forEach(b => b.addEventListener('click', () => {
  state.lang = b.dataset.gateLang;
  try { localStorage.setItem('lang', state.lang); } catch (e) { /* storage blocked: keep the choice for this page only */ }
  $('gateErr').textContent = '';
  applyStatic();
}));

// Show or hide the typed password.
$('gateEye').addEventListener('click', () => {
  const p = $('gatePass');
  p.type = p.type === 'password' ? 'text' : 'password';
  p.focus();
});

$('gateForm').addEventListener('submit', async e => {
  e.preventDefault();
  const pw = $('gatePass').value;
  const hash = await sha256(pw);
  if (hash === HASHES.admin) {
    sessionStorage.setItem(AUTH_KEY, 'admin');
    setRole('admin');
    // Admin also signs in to Supabase with the same password, so card edits pass the database rules.
    try { await sb.auth.signInWithPassword({ email: 'admin@wis.local', password: pw }); } catch (err) { /* card editing stays off */ }
    state.cd = { ...state.cd, loaded: false, loading: false, years: [], year: '', cards: new Map(), students: [] };
    $('gate').style.display = 'none';
    startApp();
  } else {
    $('gateErr').textContent = t('gateWrong');
    $('gatePass').value = '';
    $('gatePass').focus();
  }
});

// Back to the sign-in screen (admin or view only) from any mode.
$('signOutBtn').addEventListener('click', async () => {
  sessionStorage.removeItem(AUTH_KEY);
  try { await sb.auth.signOut(); } catch (err) { /* already signed out */ }
  location.reload();
});

// "View only" needs no password: entering it gives read-only access to one page.
document.querySelectorAll('[data-view-only]').forEach(b => b.addEventListener('click', () => {
  sessionStorage.setItem(AUTH_KEY, 'viewer');
  setRole('viewer');
  state.view = b.dataset.viewOnly;
  $('gate').style.display = 'none';
  startApp();
}));
