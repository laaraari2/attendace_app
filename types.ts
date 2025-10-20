export interface Student {
  id: number;
  photoUrl: string;
  code: number;
  lastName: string;
  firstName: string;
  gender: 'ذكر' | 'أنثى';
  dob: string;
  pob: string;
  class: string;
  phone: string;
}

export interface AttendanceRecord {
  id: string; // Unique ID, e.g., `${studentId}-${date}`
  studentId: number;
  date: string;
  status: 'حاضر' | 'متغيب';
  isJustified: boolean;
  reason: string;
  hours: number;
  notificationMethod: string;
}

export interface MessageRecord {
  id: string; // Unique ID
  studentId: number;
  studentName: string;
  date: string; // ISO date string of when it was sent
  message: string;
  channel: 'WhatsApp' | 'SMS';
  status: 'sent' | 'delivered' | 'read' | 'failed';
}

export interface BehaviorIncident {
  id: string; // Unique ID
  studentId: number;
  date: string;
  incident: string; // Now represents the type of incident from the dropdown
  actionTaken: string;
  teacher: string;
  subject: string; // New field as per the UI
  teacherReport: 'نعم' | 'لا';
  teacherReportScanned: 'نعم' | 'لا';
  note: string;
  guardianNotificationMethod: string;
  teacherReportScanUrl?: string;
}

export interface ReportHistoryItem {
  id: string;
  studentId: number;
  generationDate: string; // ISO date string
}

export interface ReportSignatureRecord {
  id: string;
  studentId: number;
  signedAt: string; // ISO date string
}

export interface Notification {
  id: number;
  message: string;
  type: 'success' | 'warning' | 'info' | 'error';
}

export type NewStudentData = Omit<Student, 'id' | 'photoUrl'>;

export interface InstitutionInfo {
  name: string;
  logoUrl: string; // base64 data URL
  phone: string;
  whatsappApiUrl?: string;
  whatsappApiToken?: string;
  whatsappFromNumber?: string;
}