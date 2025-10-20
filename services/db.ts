import type { Student, AttendanceRecord, MessageRecord, BehaviorIncident, ReportHistoryItem, NewStudentData, InstitutionInfo, ReportSignatureRecord } from '../types';

// --- MOCK DATA FOR INITIAL SEEDING ---
const initialStudents: Student[] = [
    {
      id: 1,
      photoUrl: "https://i.pravatar.cc/150?u=a042581f4e29026704d",
      code: 13,
      lastName: "علي",
      firstName: "طالب",
      gender: 'ذكر',
      dob: "2025-02-14",
      pob: "البيضاء",
      class: "2APIC-1",
      phone: "0714892263",
    },
    {
      id: 2,
      photoUrl: "https://i.pravatar.cc/150?u=a042581f4e29026704e",
      code: 14,
      lastName: "محمد",
      firstName: "لبصير",
      gender: 'ذكر',
      dob: "2025-02-15",
      pob: "البيضاء",
      class: "2APIC-1",
      phone: "0612345678",
    },
    {
      id: 3,
      photoUrl: "https://i.pravatar.cc/150?u=a042581f4e29026704f",
      code: 12,
      lastName: "مروة",
      firstName: "نجمي",
      gender: 'أنثى',
      dob: "2025-02-13",
      pob: "البيضاء",
      class: "1APIC-1",
      phone: "",
    },
  ];
  
const initialBehaviorIncidents: BehaviorIncident[] = [
      { id: 'b1', studentId: 2, date: '2024-05-10', incident: 'عدم إحضار الواجب المدرسي', actionTaken: 'إنذار شفوي', teacher: 'أحمد فلاح', subject: 'الرياضيات', teacherReport: 'لا', teacherReportScanned: 'لا', note: '', guardianNotificationMethod: 'لا يوجد' },
      { id: 'b2', studentId: 2, date: '2024-05-15', incident: 'التحدث أثناء الدرس', actionTaken: 'تنبيه', teacher: 'فاطمة الزهراء', subject: 'الفرنسية', teacherReport: 'لا', teacherReportScanned: 'لا', note: 'تكرر الأمر عدة مرات', guardianNotificationMethod: 'رسالة نصية' },
];

const initialInstitutionInfo: InstitutionInfo = {
  name: 'اسم المؤسسة',
  logoUrl: '', // Default empty logo
  phone: '0500000000',
  whatsappApiUrl: '',
  whatsappApiToken: '',
  whatsappFromNumber: '',
};

// --- LOCALSTORAGE KEYS ---
const STUDENTS_KEY = 'students';
const ATTENDANCE_KEY = 'attendance';
const BEHAVIOR_KEY = 'behavior';
const MESSAGE_LOG_KEY = 'messageLog';
const REPORT_HISTORY_KEY = 'reportHistory';
const REPORT_SIGNATURES_KEY = 'reportSignatures';
const INSTITUTION_INFO_KEY = 'institutionInfo';


// --- UTILITY FUNCTIONS ---
const getFromStorage = <T>(key: string, defaultValue: T): T => {
    try {
        const storedValue = localStorage.getItem(key);
        return storedValue ? JSON.parse(storedValue) : defaultValue;
    } catch (e) {
        console.error(`Could not parse JSON from localStorage for key "${key}"`, e);
        return defaultValue;
    }
};

const saveToStorage = <T>(key: string, value: T) => {
    localStorage.setItem(key, JSON.stringify(value));
};

// --- DATABASE INITIALIZATION ---
export const initializeDatabase = () => {
    if (!localStorage.getItem(STUDENTS_KEY)) {
        saveToStorage(STUDENTS_KEY, initialStudents);
    }
    if (!localStorage.getItem(ATTENDANCE_KEY)) {
        saveToStorage(ATTENDANCE_KEY, []);
    }
    if (!localStorage.getItem(BEHAVIOR_KEY)) {
        saveToStorage(BEHAVIOR_KEY, initialBehaviorIncidents);
    }
    if (!localStorage.getItem(MESSAGE_LOG_KEY)) {
        saveToStorage(MESSAGE_LOG_KEY, []);
    }
    if (!localStorage.getItem(REPORT_HISTORY_KEY)) {
        saveToStorage(REPORT_HISTORY_KEY, []);
    }
    if (!localStorage.getItem(INSTITUTION_INFO_KEY)) {
        saveToStorage(INSTITUTION_INFO_KEY, initialInstitutionInfo);
    }
    if (!localStorage.getItem(REPORT_SIGNATURES_KEY)) {
        saveToStorage(REPORT_SIGNATURES_KEY, []);
    }
};

// --- API-LIKE FUNCTIONS ---

// READ operations
export const getStudents = async (): Promise<Student[]> => Promise.resolve(getFromStorage(STUDENTS_KEY, []));
export const getAttendanceHistory = async (): Promise<AttendanceRecord[]> => Promise.resolve(getFromStorage(ATTENDANCE_KEY, []));
export const getBehaviorIncidents = async (): Promise<BehaviorIncident[]> => Promise.resolve(getFromStorage(BEHAVIOR_KEY, []));
export const getMessageLog = async (): Promise<MessageRecord[]> => Promise.resolve(getFromStorage(MESSAGE_LOG_KEY, []));
export const getReportHistory = async (): Promise<ReportHistoryItem[]> => Promise.resolve(getFromStorage(REPORT_HISTORY_KEY, []));
export const getReportSignatures = async (): Promise<ReportSignatureRecord[]> => Promise.resolve(getFromStorage(REPORT_SIGNATURES_KEY, []));
export const getInstitutionInfo = async (): Promise<InstitutionInfo> => Promise.resolve(getFromStorage(INSTITUTION_INFO_KEY, initialInstitutionInfo));


// WRITE operations
export const saveAttendance = async (newRecords: AttendanceRecord[]): Promise<void> => {
    const allRecords = await getAttendanceHistory();
    const newRecordMap = new Map(newRecords.map(r => [r.id, r]));
    const updatedRecords = allRecords.filter(r => !newRecordMap.has(r.id));
    updatedRecords.push(...newRecords);
    saveToStorage(ATTENDANCE_KEY, updatedRecords);
    return Promise.resolve();
};

export const addMessageLogs = async (newLogsData: Omit<MessageRecord, 'id' | 'status'>[]): Promise<void> => {
    const allLogs = await getMessageLog();
    const newLogs = newLogsData.map((log, index) => ({
        ...log,
        id: `msg-${Date.now() + index}`,
        status: 'sent' as const
    }));
    const updatedLogs = [...newLogs, ...allLogs];
    saveToStorage(MESSAGE_LOG_KEY, updatedLogs);
    return Promise.resolve();
};

export const addBehaviorIncident = async (incident: Omit<BehaviorIncident, 'id'>): Promise<BehaviorIncident> => {
    const allIncidents = await getBehaviorIncidents();
    const newIncident = { ...incident, id: `b${Date.now()}` };
    allIncidents.push(newIncident);
    saveToStorage(BEHAVIOR_KEY, allIncidents);
    return Promise.resolve(newIncident);
};

export const addMultipleBehaviorIncidents = async (incidents: Omit<BehaviorIncident, 'id'>[]): Promise<void> => {
    const allIncidents = await getBehaviorIncidents();
    const newIncidentsWithIds = incidents.map((inc, index) => ({
        ...inc,
        id: `b${Date.now() + index}` // Add index to ensure unique IDs in a quick batch
    }));
    allIncidents.push(...newIncidentsWithIds);
    saveToStorage(BEHAVIOR_KEY, allIncidents);
    return Promise.resolve();
};

export const addReportHistoryItem = async (studentId: number): Promise<ReportHistoryItem> => {
    const allHistory = await getReportHistory();
    const newReportItem: ReportHistoryItem = {
        id: `rep-${Date.now()}`,
        studentId: studentId,
        generationDate: new Date().toISOString(),
    };
    allHistory.push(newReportItem);
    saveToStorage(REPORT_HISTORY_KEY, allHistory);
    return Promise.resolve(newReportItem);
};

export const addReportSignature = async (studentId: number): Promise<void> => {
    const allSignatures = await getReportSignatures();
    const newSignature: ReportSignatureRecord = {
        id: `sig-${Date.now()}`,
        studentId,
        signedAt: new Date().toISOString(),
    };
    allSignatures.push(newSignature);
    saveToStorage(REPORT_SIGNATURES_KEY, allSignatures);
    return Promise.resolve();
};

export const addStudent = async (data: NewStudentData, photoUrl: string): Promise<Student> => {
    const allStudents = await getStudents();
    const existingCodes = new Set(allStudents.map(s => s.code));

    if (existingCodes.has(data.code)) {
        throw new Error(`رمز التلميذ ${data.code} موجود بالفعل.`);
    }

    let maxId = allStudents.reduce((max, s) => Math.max(max, s.id), 0);
    const newId = maxId + 1;

    const newStudent: Student = {
        ...data,
        id: newId,
        photoUrl: photoUrl || `https://i.pravatar.cc/150?u=${newId}` // Use provided photo or default
    };

    allStudents.push(newStudent);
    saveToStorage(STUDENTS_KEY, allStudents);
    
    return Promise.resolve(newStudent);
};


export const addStudents = async (newStudentsData: NewStudentData[]): Promise<number> => {
    const allStudents = await getStudents();
    const existingCodes = new Set(allStudents.map(s => s.code));
    let maxId = allStudents.reduce((max, s) => Math.max(max, s.id), 0);
    
    const studentsToAdd: Student[] = [];

    newStudentsData.forEach(newStudent => {
        if (!existingCodes.has(newStudent.code)) {
            maxId++;
            studentsToAdd.push({
                ...newStudent,
                id: maxId,
                photoUrl: `https://i.pravatar.cc/150?u=${maxId}` // Generate a placeholder avatar
            });
            existingCodes.add(newStudent.code); // Add to set to handle duplicates within the import file itself
        }
    });

    if (studentsToAdd.length > 0) {
        const updatedStudents = [...allStudents, ...studentsToAdd];
        saveToStorage(STUDENTS_KEY, updatedStudents);
    }

    return Promise.resolve(studentsToAdd.length);
};

export const updateStudent = async (updatedStudent: Student): Promise<Student> => {
    const allStudents = await getStudents();
    const studentIndex = allStudents.findIndex(s => s.id === updatedStudent.id);
    if (studentIndex > -1) {
        allStudents[studentIndex] = updatedStudent;
        saveToStorage(STUDENTS_KEY, allStudents);
    }
    return Promise.resolve(updatedStudent);
};

export const deleteStudent = async (studentId: number): Promise<void> => {
    // Delete student
    const allStudents = await getStudents();
    const updatedStudents = allStudents.filter(s => s.id !== studentId);
    saveToStorage(STUDENTS_KEY, updatedStudents);

    // Delete associated records
    const allAttendance = await getAttendanceHistory();
    const updatedAttendance = allAttendance.filter(r => r.studentId !== studentId);
    saveToStorage(ATTENDANCE_KEY, updatedAttendance);

    const allBehavior = await getBehaviorIncidents();
    const updatedBehavior = allBehavior.filter(i => i.studentId !== studentId);
    saveToStorage(BEHAVIOR_KEY, updatedBehavior);

    const allMessages = await getMessageLog();
    const updatedMessages = allMessages.filter(msg => msg.studentId !== studentId);
    saveToStorage(MESSAGE_LOG_KEY, updatedMessages);

    const allReports = await getReportHistory();
    const updatedReports = allReports.filter(rep => rep.studentId !== studentId);
    saveToStorage(REPORT_HISTORY_KEY, updatedReports);

    const allSignatures = await getReportSignatures();
    const updatedSignatures = allSignatures.filter(sig => sig.studentId !== studentId);
    saveToStorage(REPORT_SIGNATURES_KEY, updatedSignatures);
    
    return Promise.resolve();
};

export const saveInstitutionInfo = async (info: InstitutionInfo): Promise<void> => {
    saveToStorage(INSTITUTION_INFO_KEY, info);
    return Promise.resolve();
};

export const importDatabase = async (jsonString: string): Promise<void> => {
    try {
        const data = JSON.parse(jsonString);
        // Basic validation
        if (!data.students || !data.attendance || !data.behavior || !data.reportHistory || !data.institutionInfo) {
            throw new Error("ملف النسخة الاحتياطية غير صالح أو تالف.");
        }
        
        const messageLog: MessageRecord[] = [];
        if (data.messageLog) {
            messageLog.push(...data.messageLog);
        } else { // Handle backwards compatibility
            if (data.whatsappLog) {
                messageLog.push(...data.whatsappLog.map((log: any) => ({ ...log, channel: 'WhatsApp', id: log.id.replace('wp-', 'msg-') })));
            }
            if (data.smsLog) { // For very old backups
                messageLog.push(...data.smsLog.map((log: any) => ({ ...log, channel: 'SMS', status: 'sent', id: log.id.replace('sms-', 'msg-') })));
            }
        }

        saveToStorage(STUDENTS_KEY, data.students);
        saveToStorage(ATTENDANCE_KEY, data.attendance);
        saveToStorage(BEHAVIOR_KEY, data.behavior);
        saveToStorage(MESSAGE_LOG_KEY, messageLog);
        saveToStorage(REPORT_HISTORY_KEY, data.reportHistory);
        saveToStorage(INSTITUTION_INFO_KEY, data.institutionInfo);
        saveToStorage(REPORT_SIGNATURES_KEY, data.reportSignatures || []);
        return Promise.resolve();
    } catch (error) {
        console.error("Failed to import database:", error);
        throw new Error("فشل في استيراد قاعدة البيانات. تأكد من أن الملف صحيح.");
    }
};

export const exportDatabase = async (): Promise<string> => {
    const data = {
        students: await getStudents(),
        attendance: await getAttendanceHistory(),
        behavior: await getBehaviorIncidents(),
        messageLog: await getMessageLog(),
        reportHistory: await getReportHistory(),
        reportSignatures: await getReportSignatures(),
        institutionInfo: await getInstitutionInfo(),
    };
    return JSON.stringify(data, null, 2); // Pretty print JSON
};

export const resetDatabase = async (): Promise<void> => {
    localStorage.removeItem(STUDENTS_KEY);
    localStorage.removeItem(ATTENDANCE_KEY);
    localStorage.removeItem(BEHAVIOR_KEY);
    localStorage.removeItem(MESSAGE_LOG_KEY);
    localStorage.removeItem(REPORT_HISTORY_KEY);
    localStorage.removeItem(INSTITUTION_INFO_KEY);
    localStorage.removeItem(REPORT_SIGNATURES_KEY);
    initializeDatabase();
    return Promise.resolve();
};