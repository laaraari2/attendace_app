import React, { useState, FC, useMemo, useEffect, useRef } from 'react';
import type { Student, AttendanceRecord, MessageRecord, BehaviorIncident, ReportHistoryItem, Notification, NewStudentData, InstitutionInfo, ReportSignatureRecord } from './types';
import { analyzeStudentData, generateParentReportAnalysis, generateDashboardAnalysis } from './services/geminiService';
import * as db from './services/db';

// Initialize the local storage database on app start
db.initializeDatabase();

// Make XLSX library available from global scope
declare const XLSX: any;
declare const QRCode: any;


// --- SVG ICONS ---
const UserIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M16 7a4 4 0 11-8 0 4 4 0 018 0zM12 14a7 7 0 00-7 7h14a7 7 0 00-7-7z" />
    </svg>
);
const XIcon: FC<{ className?: string, title?: string }> = ({ className, title }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        {title && <title>{title}</title>}
        <path strokeLinecap="round" strokeLinejoin="round" d="M6 18L18 6M6 6l12 12" />
    </svg>
);

const CheckCircleIcon: FC<{ className?: string, title?: string }> = ({ className, title }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        {title && <title>{title}</title>}
        <path strokeLinecap="round" strokeLinejoin="round" d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z" />
    </svg>
);

const ExclamationTriangleIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z" />
    </svg>
);

const InformationCircleIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z" />
    </svg>
);

const CameraIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M3 9a2 2 0 012-2h.93a2 2 0 001.664-.89l.812-1.22A2 2 0 0110.07 4h3.86a2 2 0 011.664.89l.812 1.22A2 2 0 0018.07 7H19a2 2 0 012 2v9a2 2 0 01-2 2H5a2 2 0 01-2-2V9z" />
        <path strokeLinecap="round" strokeLinejoin="round" d="M15 13a3 3 0 11-6 0 3 3 0 016 0z" />
    </svg>
);

const DownloadIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
    </svg>
);

const UploadIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-8l4 4m0 0l4-4m-4 4V4" />
    </svg>
);

const RefreshIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M4 4v5h5M20 20v-5h-5M4 4l1.5 1.5A9 9 0 0120.5 11M20 20l-1.5-1.5A9 9 0 003.5 13" />
    </svg>
);

const QrCodeIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M12 4v1m6 11h-1m-1-6v1M6 12H5m1-6V5m1 6v1m6-1h1M7 7h1m6 6h1m-1-6h1m-6 0H9m1 6H9m-6 6h1m6 0h1m6 0h1M9 4v1m-6 6H2m1 6H2m18-1h-1m-6-1h-1M9 12v1m6-1v1m-6 6v1m6-1v1" />
    </svg>
);

const ArrowRightIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} viewBox="0 0 20 20" fill="currentColor">
      <path fillRule="evenodd" d="M12.293 5.293a1 1 0 011.414 1.414l-4 4a1 1 0 01-1.414 0l-4-4a1 1 0 011.414-1.414L10 8.586l2.293-2.293z" clipRule="evenodd" transform="rotate(-90 10 10)" />
    </svg>
);

const CalendarIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M8 7V3m8 4V3m-9 8h10M5 21h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v12a2 2 0 002 2z" />
    </svg>
);

const LocationMarkerIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M17.657 16.657L13.414 20.9a1.998 1.998 0 01-2.827 0l-4.244-4.243a8 8 0 1111.314 0z" />
        <path strokeLinecap="round" strokeLinejoin="round" d="M15 11a3 3 0 11-6 0 3 3 0 016 0z" />
    </svg>
);

const PhoneIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M3 5a2 2 0 012-2h3.28a1 1 0 01.948.684l1.498 4.493a1 1 0 01-.502 1.21l-2.257 1.13a11.042 11.042 0 005.516 5.516l1.13-2.257a1 1 0 011.21-.502l4.493 1.498a1 1 0 01.684.949V19a2 2 0 01-2 2h-1C9.716 21 3 14.284 3 6V5z" />
    </svg>
);

const IdentificationIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M10 6H5a2 2 0 00-2 2v9a2 2 0 002 2h14a2 2 0 002-2V8a2 2 0 00-2-2h-5m-4 0V5a2 2 0 012-2h4a2 2 0 012 2v1m-4 0h4" />
        <path strokeLinecap="round" strokeLinejoin="round" d="M15 12a3 3 0 11-6 0 3 3 0 016 0z" />
    </svg>
);

const SparklesIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
      <path strokeLinecap="round" strokeLinejoin="round" d="M5 3v4M3 5h4M6 17v4m-2-2h4m5-16l2.286 6.857L21 12l-5.714 2.143L13 21l-2.286-6.857L5 12l5.714-2.143L13 3z" />
    </svg>
);

const PrinterIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M17 17h2a2 2 0 002-2v-4a2 2 0 00-2-2H5a2 2 0 00-2 2v4a2 2 0 002 2h2m2 4h6a2 2 0 002-2v-4a2 2 0 00-2-2H9a2 2 0 00-2 2v4a2 2 0 002 2zm8-12V5a2 2 0 00-2-2H9a2 2 0 00-2 2v4h10z" />
    </svg>
);

const ChartBarIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M9 19v-6a2 2 0 00-2-2H5a2 2 0 00-2 2v6a2 2 0 002 2h2a2 2 0 002-2zm0 0V9a2 2 0 012-2h2a2 2 0 012 2v10m-6 0a2 2 0 002 2h2a2 2 0 002-2m0 0V5a2 2 0 012-2h2a2 2 0 012 2v14a2 2 0 01-2 2h-2a2 2 0 01-2-2z" />
    </svg>
);

const MailIcon: FC<{ className?: string }> = ({ className }) => (
  <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
    <path strokeLinecap="round" strokeLinejoin="round" d="M3 8l7.89 5.26a2 2 0 002.22 0L21 8M5 19h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v10a2 2 0 002 2z" />
  </svg>
);

const WhatsAppIcon: FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} viewBox="0 0 24 24" fill="currentColor">
        <path d="M.057 24l1.687-6.163c-1.041-1.804-1.588-3.849-1.587-5.946.003-6.556 5.338-11.891 11.893-11.891 3.181.001 6.167 1.24 8.413 3.488 2.245 2.248 3.481 5.236 3.48 8.414-.003 6.557-5.338 11.892-11.894 11.892-1.99-.001-3.951-.5-5.688-1.448l-6.305 1.654zm6.597-3.807c1.676.995 3.276 1.591 5.392 1.592 5.448 0 9.886-4.434 9.889-9.885.002-5.462-4.415-9.89-9.881-9.892-5.452 0-9.887 4.434-9.889 9.884-.001 2.225.651 4.315 1.919 6.066l-1.225 4.485 4.635-1.218zM8.311 10.241c.335 1.622 1.348 2.943 2.801 3.511 1.453.566 2.958.225 4.195-.836l.12-.132c.215-.229.41-.48.588-.746.09-.13.109-.308.052-.462-.119-.32-.33-.604-.618-.809-.311-.224-.68-.349-1.068-.363-.223-.008-.447.03-.663.106-.24.086-.473.21-.687.368-.337.25-.718.448-1.11.569-.39.121-.804.14-1.202.052-.49-.107-.95-.36-1.32-.702-.457-.425-.81-.95-1.037-1.527-.14-.37-.194-.77-.153-1.162.042-.396.18-.775.399-1.11.265-.403.61-.73.999-.969.231-.143.48-.24.734-.282.25-.04.502-.023.748.049.27.08.522.213.738.39.24.195.438.435.586.711.062.115.14.22.229.314l.11.107c.03.029.06.057.091.084.225.195.474.354.744.472.34.15.715.207 1.085.158.44-.06 1.06-.31 1.17-.37.24-.13.46-.3.66-.5.18-.18.34-.38.49-.59.23-.31.39-.67.46-1.05.07-.38.03-1.03 0-1.23-.03-.2-.08-.4-.15-.59-.19-.51-.53-1.05-1.02-1.42-.49-.37-1.1-.62-1.74-.72-.64-.1-1.3-.02-1.92.23-.62.25-1.2.65-1.68 1.16-.48.51-.85 1.13-1.09 1.79-.24.66-.34 1.36-.29 2.05z" />
    </svg>
);

const CheckIcon: FC<{ className?: string, title?: string }> = ({ className, title }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={3}>
      {title && <title>{title}</title>}
      <path strokeLinecap="round" strokeLinejoin="round" d="M5 13l4 4L19 7" />
    </svg>
);


// --- UTILITY FUNCTIONS ---
const formatPhoneNumber = (phone: string): string | null => {
    if (!phone) return null;
    let cleaned = phone.replace(/\D/g, ''); // Remove non-digits
    // Morocco-specific logic
    if (cleaned.startsWith('0')) {
        cleaned = '212' + cleaned.substring(1);
    } else if (!cleaned.startsWith('212')) {
        return null; // Invalid format if it's not starting with 0 or 212
    }
    if (cleaned.length === 12) return cleaned; // 212 + 9 digits
    return null;
};


// --- NOTIFICATION COMPONENTS ---
interface NotificationToastProps {
    notification: Notification;
    onClose: (id: number) => void;
}

const NotificationToast: FC<NotificationToastProps> = ({ notification, onClose }) => {
    const { id, message, type } = notification;

    useEffect(() => {
        const timer = setTimeout(() => {
            onClose(id);
        }, 5000);
        return () => clearTimeout(timer);
    }, [id, onClose]);

    const baseClasses = "flex items-center p-4 w-full max-w-sm bg-white rounded-lg shadow-lg border-l-4 rtl:border-r-4 rtl:border-l-0";
    const typeClasses = {
        success: "border-green-500 text-green-700",
        warning: "border-orange-500 text-orange-700",
        info: "border-sky-500 text-sky-700",
        error: "border-red-500 text-red-700",
    };
    const classes = `${baseClasses} ${typeClasses[type] || typeClasses.info}`;

    return (
        <div className={classes} role="status">
            <div className="flex-1">
                <div className="text-sm">{message}</div>
            </div>
            <button onClick={() => onClose(id)} className="ml-3 text-slate-500 hover:text-slate-700">
                <XIcon className="w-5 h-5" title="إغلاق" />
            </button>
        </div>
    );
};

interface NotificationContainerProps {
    notifications: Notification[];
    onClose: (id: number) => void;
}

const NotificationContainer: FC<NotificationContainerProps> = ({ notifications, onClose }) => (
    <div className="fixed top-4 right-4 z-50 w-full max-w-sm space-y-2">
        {notifications.map(notification => (
            <NotificationToast
                key={notification.id}
                notification={notification}
                onClose={onClose}
            />
        ))}
    </div>
);


// --- UI COMPONENTS ---

const Header: FC<{ institutionName?: string; institutionLogoUrl?: string }> = ({ institutionName, institutionLogoUrl }) => (
    <header className="bg-white text-slate-800 shadow-sm border-b border-slate-200">
        <div className="container mx-auto px-4 py-3 flex justify-between items-center">
             <div className="flex items-center gap-3">
                {institutionLogoUrl && (
                    <img src={institutionLogoUrl} alt="شعار المؤسسة" className="h-10 w-10 object-contain" />
                )}
                <div className="text-xl font-bold">{institutionName || 'تطبيق إدارة التلاميذ'}</div>
             </div>
        </div>
    </header>
);

interface TopNavBarProps {
    activeTab: string;
    setActiveTab: (tab: string) => void;
}

const TopNavBar: FC<TopNavBarProps> = ({ activeTab, setActiveTab }) => {
    const navItems = [
        'لوحة القيادة', 'إدارة التلاميذ', 'ضبط الغياب', 'إدارة السلوك', 'سجل الرسائل النصية', 'تقارير أولياء الأمور', 'التقارير', 'الإعدادات'
    ];

    const getButtonClass = (item: string) => {
        const baseClass = 'px-5 py-2 rounded-md font-semibold transition-colors duration-200 text-sm';
        if (item === activeTab) {
            if (item === 'ضبط الغياب') return `${baseClass} bg-red-500 text-white`;
            if (item === 'إدارة السلوك') return `${baseClass} bg-orange-500 text-white`;
            if (item === 'الإعدادات') return `${baseClass} bg-slate-600 text-white`;
            if (item === 'سجل الرسائل النصية') return `${baseClass} bg-green-500 text-white`;
            if (item === 'التقارير') return `${baseClass} bg-purple-500 text-white`;
            return `${baseClass} bg-sky-500 text-white`;
        }
        return `${baseClass} text-slate-600 bg-slate-100 hover:bg-slate-200`;
    };

    return (
        <nav className="bg-white p-2 rounded-lg shadow-sm flex justify-center gap-1 flex-wrap">
            {navItems.map(item => (
                <button
                    key={item}
                    onClick={() => setActiveTab(item)}
                    className={getButtonClass(item)}
                >
                    {item}
                </button>
            ))}
        </nav>
    );
};

interface AddStudentFormProps {
    onAddStudent: (data: NewStudentData, photoUrl: string) => Promise<void>;
    onCancel: () => void;
}

const AddStudentForm: FC<AddStudentFormProps> = ({ onAddStudent, onCancel }) => {
    const initialFormState: NewStudentData = {
        code: 0,
        lastName: '',
        firstName: '',
        gender: 'ذكر',
        dob: '',
        pob: '',
        class: '',
        phone: '',
    };
    const [formData, setFormData] = useState(initialFormState);
    const [photoPreview, setPhotoPreview] = useState<string>('');
    const photoInputRef = useRef<HTMLInputElement>(null);

    const handleChange = (e: React.ChangeEvent<HTMLInputElement | HTMLSelectElement>) => {
        const { name, value } = e.target;
        setFormData(prev => ({ ...prev, [name]: name === 'code' ? (value ? parseInt(value) : 0) : value }));
    };

    const handlePhotoChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (file) {
            const reader = new FileReader();
            reader.onloadend = () => {
                setPhotoPreview(reader.result as string);
            };
            reader.readAsDataURL(file);
        }
    };

    const handleSubmit = async (e: React.FormEvent) => {
        e.preventDefault();
        if (!formData.code || !formData.lastName || !formData.firstName || !formData.class) {
            alert('الرجاء ملء الحقول الإلزامية: الرمز، النسب، الإسم، والقسم.');
            return;
        }
        await onAddStudent(formData, photoPreview);
        setFormData(initialFormState);
        setPhotoPreview('');
    };

    return (
        <div className="p-6">
            <form onSubmit={handleSubmit}>
                <div className="grid grid-cols-1 md:grid-cols-3 gap-8">
                    <div className="md:col-span-1 flex flex-col items-center">
                        <div className="w-40 h-40 rounded-full bg-slate-200 flex items-center justify-center mb-4 border-4 border-slate-300">
                            {photoPreview ? (
                                <img src={photoPreview} alt="Student Preview" className="w-full h-full rounded-full object-cover" />
                            ) : (
                                <UserIcon className="w-20 h-20 text-slate-400" />
                            )}
                        </div>
                        <input
                            type="file"
                            ref={photoInputRef}
                            className="hidden"
                            accept="image/*"
                            onChange={handlePhotoChange}
                        />
                        <button
                            type="button"
                            onClick={() => photoInputRef.current?.click()}
                            className="flex items-center gap-2 px-4 py-2 bg-white border border-slate-300 text-slate-700 font-semibold rounded-md hover:bg-slate-100"
                        >
                            <CameraIcon className="w-5 h-5" />
                            <span>رفع صورة</span>
                        </button>
                    </div>

                    <div className="md:col-span-2 grid grid-cols-1 md:grid-cols-2 gap-4">
                        <div>
                            <label className="block text-sm font-medium text-slate-700">الرمز *</label>
                            <input type="number" name="code" value={formData.code || ''} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" required />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">القسم *</label>
                            <input type="text" name="class" value={formData.class} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" required />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">النسب *</label>
                            <input type="text" name="lastName" value={formData.lastName} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" required />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">الإسم *</label>
                            <input type="text" name="firstName" value={formData.firstName} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" required />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">الجنس</label>
                            <select name="gender" value={formData.gender} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md">
                                <option value="ذكر">ذكر</option>
                                <option value="أنثى">أنثى</option>
                            </select>
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">تاريخ الإزدياد</label>
                            <input type="date" name="dob" value={formData.dob} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">مكان الإزدياد</label>
                            <input type="text" name="pob" value={formData.pob} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">الهاتف</label>
                            <input type="tel" name="phone" value={formData.phone} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                        </div>
                    </div>
                </div>

                <div className="pt-6 border-t mt-6 flex justify-end gap-3">
                    <button type="button" onClick={onCancel} className="px-5 py-2 bg-white border border-slate-300 text-slate-700 font-semibold rounded-md hover:bg-slate-100">
                        إلغاء
                    </button>
                    <button type="submit" className="px-5 py-2 bg-green-600 text-white font-bold rounded-md hover:bg-green-700">
                        حفظ التلميذ
                    </button>
                </div>
            </form>
        </div>
    );
};


interface StudentsViewProps {
    students: Student[];
    onSelectStudent: (student: Student) => void;
    onImportStudents: (file: File) => void;
    onEditStudent: (student: Student) => void;
    onDeleteStudent: (studentId: number) => void;
    onAddStudent: (data: NewStudentData, photoUrl: string) => Promise<void>;
    onShowQrCode: (student: Student) => void;
}

const StudentsView: FC<StudentsViewProps> = ({ students, onSelectStudent, onImportStudents, onEditStudent, onDeleteStudent, onAddStudent, onShowQrCode }) => {
    const [activeSubTab, setActiveSubTab] = useState('لائحة التلاميذ');
    const [searchTerm, setSearchTerm] = useState('');
    const [selectedClass, setSelectedClass] = useState('الكل');
    
    const subNavItems = ['لائحة التلاميذ', 'إضافة تلميذ', 'استيراد لوائح التلاميذ'];
    const fileInputRef = useRef<HTMLInputElement>(null);

    const classes = useMemo(() => ['الكل', ...new Set(students.map(s => s.class).sort())], [students]);

    const filteredStudents = useMemo(() => {
        return students.filter(s => {
            const term = searchTerm.toLowerCase();
            const nameMatch = `${s.firstName} ${s.lastName}`.toLowerCase().includes(term);
            const codeMatch = s.code.toString().includes(term);
            const classMatch = selectedClass === 'الكل' || s.class === selectedClass;
            return (nameMatch || codeMatch) && classMatch;
        });
    }, [students, searchTerm, selectedClass]);

    const handleImportClick = () => {
        fileInputRef.current?.click();
    };

    const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
        const file = event.target.files?.[0];
        if (file) {
            onImportStudents(file);
        }
        if(event.target) {
            event.target.value = '';
        }
    };
    
    const handleStudentAdded = async (data: NewStudentData, photoUrl: string) => {
        await onAddStudent(data, photoUrl);
        setActiveSubTab('لائحة التلاميذ');
    };

    return (
        <div className="mt-6 bg-white rounded-lg shadow-sm border border-slate-200">
            <div className="p-4 border-b border-slate-200 flex justify-between items-center flex-wrap gap-4">
                <h2 className="text-xl font-bold text-slate-700">إدارة التلاميذ</h2>
                <div className="flex gap-2">
                    {subNavItems.map(item => (
                        <button
                            key={item}
                            onClick={() => {
                                if (item === 'استيراد لوائح التلاميذ') {
                                    handleImportClick();
                                } else {
                                    setActiveSubTab(item);
                                }
                            }}
                            className={`px-4 py-2 rounded-md font-semibold text-sm
                                ${activeSubTab === item && item !== 'استيراد لوائح التلاميذ'
                                    ? 'bg-sky-500 text-white'
                                    : 'bg-slate-500 text-white hover:bg-slate-600'
                                }
                            `}
                        >
                            {item}
                        </button>
                    ))}
                </div>
            </div>
            
            <input 
                type="file" 
                ref={fileInputRef} 
                onChange={handleFileChange} 
                className="hidden" 
                accept=".xlsx" 
            />
            
            {activeSubTab === 'لائحة التلاميذ' && (
                 <>
                    <div className="p-4 grid grid-cols-1 md:grid-cols-2 gap-4 border-b">
                        <input
                            type="text"
                            placeholder="بحث بالاسم أو الرمز..."
                            value={searchTerm}
                            onChange={(e) => setSearchTerm(e.target.value)}
                            className="w-full p-2 border border-slate-300 rounded-md"
                        />
                        <select
                            value={selectedClass}
                            onChange={(e) => setSelectedClass(e.target.value)}
                            className="w-full p-2 border border-slate-300 rounded-md"
                        >
                            {classes.map(c => <option key={c} value={c}>{c === 'الكل' ? 'جميع الأقسام' : c}</option>)}
                        </select>
                    </div>
                    <div className="overflow-x-auto">
                        <table className="w-full text-right text-sm">
                            <thead className="bg-slate-100 text-slate-600 uppercase">
                                <tr>
                                    <th className="p-3">الصورة</th>
                                    <th className="p-3">الرمز</th>
                                    <th className="p-3">النسب</th>
                                    <th className="p-3">الإسم</th>
                                    <th className="p-3">القسم</th>
                                    <th className="p-3 text-center">الإجراءات</th>
                                </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-200">
                                {filteredStudents.length > 0 ? filteredStudents.map(student => (
                                    <tr key={student.id} className="hover:bg-slate-50">
                                        <td className="p-3">
                                            <img src={student.photoUrl} alt={`${student.firstName} ${student.lastName}`} className="w-10 h-10 rounded-full object-cover" />
                                        </td>
                                        <td className="p-3 font-mono">{student.code}</td>
                                        <td className="p-3 font-semibold">{student.lastName}</td>
                                        <td className="p-3 font-semibold">{student.firstName}</td>
                                        <td className="p-3">{student.class}</td>
                                        <td className="p-3">
                                            <div className="flex justify-center items-center gap-1">
                                                <button onClick={() => onSelectStudent(student)} className="bg-slate-500 hover:bg-slate-600 text-white p-2 rounded-md" title="عرض ملف التلميذ"><UserIcon className="w-4 h-4" /></button>
                                                <button onClick={() => onShowQrCode(student)} className="bg-slate-500 hover:bg-slate-600 text-white p-2 rounded-md" title="عرض QR Code"><QrCodeIcon className="w-4 h-4" /></button>
                                                <button onClick={() => onEditStudent(student)} className="bg-sky-500 text-white p-2 rounded-md hover:bg-sky-600 text-xs">تعديل</button>
                                                <button onClick={() => onDeleteStudent(student.id)} className="bg-red-500 text-white p-2 rounded-md hover:bg-red-600 text-xs">حذف</button>
                                            </div>
                                        </td>
                                    </tr>
                                )) : (
                                    <tr><td colSpan={6} className="text-center p-6 text-slate-500">لا يوجد تلاميذ مطابقون لخيارات البحث.</td></tr>
                                )}
                            </tbody>
                        </table>
                    </div>
                </>
            )}
            
            {activeSubTab === 'إضافة تلميذ' && (
                <AddStudentForm
                    onAddStudent={handleStudentAdded}
                    onCancel={() => setActiveSubTab('لائحة التلاميذ')}
                />
            )}

        </div>
    );
};

interface StudentAttendanceState {
    status: 'حاضر' | 'متغيب';
    isJustified: boolean;
    reason: string;
    hours: number;
    notificationMethod: string;
}

interface AbsenceListViewProps {
    attendanceHistory: AttendanceRecord[];
    students: Student[];
}

const AbsenceListView: FC<AbsenceListViewProps> = ({ attendanceHistory, students }) => {
    const [searchTerm, setSearchTerm] = useState('');
    const [startDate, setStartDate] = useState('');
    const [endDate, setEndDate] = useState('');

    const absentRecords = useMemo(() => {
        const studentMap = new Map(students.map(s => [s.id, s]));
        return attendanceHistory
            .filter(rec => rec.status === 'متغيب')
            .map(rec => ({ ...rec, student: studentMap.get(rec.studentId) }))
            .filter(rec => {
                if (!rec.student) return false;
                const term = searchTerm.toLowerCase();
                const nameMatch = `${rec.student.lastName} ${rec.student.firstName}`.toLowerCase().includes(term);
                const date = new Date(rec.date);
                const start = startDate ? new Date(startDate) : null;
                const end = endDate ? new Date(endDate) : null;
                if (start && date < start) return false;
                if (end) {
                    end.setHours(23, 59, 59, 999); // Include the whole end day
                    if (date > end) return false;
                }
                return nameMatch;
            });
    }, [attendanceHistory, students, searchTerm, startDate, endDate]);

    return (
        <>
            <div className="p-4 grid grid-cols-1 md:grid-cols-3 gap-4 border-b">
                <input
                    type="text"
                    placeholder="بحث باسم التلميذ..."
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    className="w-full p-2 border border-slate-300 rounded-md"
                />
                <input
                    type="date"
                    value={startDate}
                    onChange={(e) => setStartDate(e.target.value)}
                    className="w-full p-2 border border-slate-300 rounded-md"
                    title="تاريخ البدء"
                />
                <input
                    type="date"
                    value={endDate}
                    onChange={(e) => setEndDate(e.target.value)}
                    className="w-full p-2 border border-slate-300 rounded-md"
                    title="تاريخ الانتهاء"
                />
            </div>
             <div className="overflow-x-auto">
                {absentRecords.length === 0 ? (
                     <div className="p-6 text-center text-slate-500">لا توجد سجلات غياب مطابقة للبحث.</div>
                ) : (
                    <table className="w-full text-right text-sm">
                        <thead className="bg-slate-100 text-slate-600">
                            <tr>
                                <th className="p-3 font-semibold">التاريخ</th>
                                <th className="p-3 font-semibold">التلميذ</th>
                                <th className="p-3 font-semibold">القسم</th>
                                <th className="p-3 font-semibold">مبرر؟</th>
                                <th className="p-3 font-semibold">السبب</th>
                                <th className="p-3 font-semibold">عدد الساعات</th>
                                <th className="p-3 font-semibold">طريقة الإشعار</th>
                            </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                            {absentRecords.map(rec => (
                                <tr key={rec.id} className="hover:bg-slate-50">
                                    <td className="p-3">{rec.date}</td>
                                    <td className="p-3 font-semibold">{`${rec.student!.lastName} ${rec.student!.firstName}`}</td>
                                    <td className="p-3">{rec.student!.class}</td>
                                    <td className="p-3">{rec.isJustified ? 'نعم' : 'لا'}</td>
                                    <td className="p-3">{rec.reason}</td>
                                    <td className="p-3 text-center">{rec.hours}</td>
                                    <td className="p-3">{rec.notificationMethod}</td>
                                </tr>
                            ))}
                        </tbody>
                    </table>
                )}
            </div>
        </>
    )
};


interface AttendanceViewProps {
    students: Student[];
    attendanceHistory: AttendanceRecord[];
    onSaveAttendance: (records: AttendanceRecord[]) => void;
    onSendAbsenceNotifications: (studentRecords: { student: Student; record: AttendanceRecord }[]) => void;
}

const AttendanceView: FC<AttendanceViewProps> = ({ students, attendanceHistory, onSaveAttendance, onSendAbsenceNotifications }) => {
    const [activeSubTab, setActiveSubTab] = useState('تسجيل اليوم');
    
    const classes = useMemo(() => [...new Set(students.map(s => s.class))], [students]);
    const [selectedClass, setSelectedClass] = useState(classes[0] || '');

    const [attendanceDate, setAttendanceDate] = useState(() => {
        const today = new Date();
        return today.toISOString().split('T')[0]; // YYYY-MM-DD
    });
    
    const filteredStudents = useMemo(() => students.filter(s => s.class === selectedClass), [students, selectedClass]);
    
    const [studentAttendance, setStudentAttendance] = useState<Record<number, StudentAttendanceState>>({});

    useEffect(() => {
        const todayRecords = attendanceHistory.filter(r => r.date === new Date(attendanceDate).toLocaleDateString('fr-CA'));
        const todayMap: Map<number, AttendanceRecord> = new Map(todayRecords.map(r => [r.studentId, r]));

        const newStudentAttendance: Record<number, StudentAttendanceState> = {};
        students.forEach(student => {
            const existingRecord = todayMap.get(student.id);
            if (existingRecord) {
                newStudentAttendance[student.id] = {
                    status: existingRecord.status,
                    isJustified: existingRecord.isJustified,
                    reason: existingRecord.reason,
                    hours: existingRecord.hours,
                    notificationMethod: existingRecord.notificationMethod,
                };
            } else {
                newStudentAttendance[student.id] = {
                    status: 'حاضر',
                    isJustified: false,
                    reason: 'بدون',
                    hours: 0,
                    notificationMethod: 'لا يوجد',
                };
            }
        });
        setStudentAttendance(newStudentAttendance);

    }, [students, attendanceHistory, attendanceDate, selectedClass]);


    const handleAttendanceChange = <K extends keyof StudentAttendanceState>(
        studentId: number,
        field: K,
        value: StudentAttendanceState[K]
    ) => {
        setStudentAttendance(prev => {
            const newState = { ...prev[studentId], [field]: value };
            
            if (field === 'status' && value === 'حاضر') {
                newState.isJustified = false;
                newState.reason = 'بدون';
                newState.hours = 0;
                newState.notificationMethod = 'لا يوجد';
            }
            
            if (field === 'isJustified' && value === false) {
                newState.reason = 'بدون';
            }
            
            return { ...prev, [studentId]: newState };
        });
    };

    const handleSave = () => {
        const recordsToSave = filteredStudents
            .map(student => {
                const attendance = studentAttendance[student.id];
                if (!attendance) return null;
                return {
                    id: `${student.id}-${attendanceDate}`,
                    studentId: student.id,
                    date: new Date(attendanceDate).toLocaleDateString('fr-CA'), // YYYY-MM-DD
                    ...attendance,
                };
            })
            .filter((r): r is AttendanceRecord => r !== null);
        onSaveAttendance(recordsToSave);
    };
    
    const handleNotify = () => {
      const recordsToNotify = filteredStudents
        .map(student => {
          const attendance = studentAttendance[student.id];
          if (!attendance || attendance.status !== 'متغيب' || (attendance.notificationMethod !== 'WhatsApp' && attendance.notificationMethod !== 'SMS')) {
            return null;
          }
          const record = {
            id: `${student.id}-${attendanceDate}`,
            studentId: student.id,
            date: new Date(attendanceDate).toLocaleDateString('fr-CA'),
            ...attendance,
          };
          return { student, record };
        })
        .filter((item): item is { student: Student; record: AttendanceRecord } => item !== null);

        onSendAbsenceNotifications(recordsToNotify);
    };


    return (
        <div className="mt-4 bg-white rounded-lg shadow-sm">
            <div className="p-4 flex justify-between items-center">
                <h2 className="text-xl font-bold text-slate-700">ضبط الغياب</h2>
                <div className="flex gap-2">
                    <button
                        onClick={() => setActiveSubTab('تسجيل اليوم')}
                        className={`px-4 py-2 rounded-md font-semibold text-sm ${activeSubTab === 'تسجيل اليوم' ? 'bg-red-500 text-white' : 'bg-slate-500 text-white hover:bg-slate-600'}`}>
                        تسجيل اليوم
                    </button>
                    <button
                        onClick={() => setActiveSubTab('لائحة الغيابات')}
                        className={`px-4 py-2 rounded-md font-semibold text-sm ${activeSubTab === 'لائحة الغيابات' ? 'bg-red-500 text-white' : 'bg-slate-500 text-white hover:bg-slate-600'}`}>
                        لائحة الغيابات
                    </button>
                </div>
            </div>

            {activeSubTab === 'تسجيل اليوم' && (
                <>
                    <div className="px-4 pb-4 border-b border-slate-200 grid grid-cols-1 md:grid-cols-3 gap-4 items-end">
                        <div>
                            <label className="block text-sm font-medium text-slate-600 mb-1">اختر القسم</label>
                            <select 
                                value={selectedClass} 
                                onChange={(e) => setSelectedClass(e.target.value)}
                                className="w-full p-2 border border-slate-300 rounded-md shadow-sm focus:ring-sky-500 focus:border-sky-500"
                            >
                                {classes.map(c => <option key={c} value={c}>{c}</option>)}
                            </select>
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-600 mb-1">تاريخ اليوم</label>
                            <input
                                type="date"
                                value={attendanceDate}
                                onChange={e => setAttendanceDate(e.target.value)}
                                className="w-full p-2 border border-slate-300 rounded-md bg-white"
                            />
                        </div>
                    </div>
                    
                    <div className="overflow-x-auto">
                        <table className="w-full text-right text-sm">
                            <thead className="bg-slate-100 text-slate-600">
                                <tr>
                                    <th className="p-3 font-semibold">التلميذ</th>
                                    <th className="p-3 font-semibold">الحالة</th>
                                    <th className="p-3 font-semibold">مبرر؟</th>
                                    <th className="p-3 font-semibold">السبب</th>
                                    <th className="p-3 font-semibold">عدد الساعات</th>
                                    <th className="p-3 font-semibold">طريقة الإشعار</th>
                                </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-200">
                                {filteredStudents.map(student => {
                                     const attendance = studentAttendance[student.id];
                                     if (!attendance) return null; // In case state is not ready yet
                                     const isAbsent = attendance.status === 'متغيب';
                                     const isUnjustified = !attendance.isJustified;
                                     
                                     return (
                                        <tr key={student.id} className="hover:bg-slate-50">
                                            <td className="p-3 font-semibold text-slate-800">{`${student.lastName} ${student.firstName}`}</td>
                                            <td className="p-3">
                                                <div className="flex items-center gap-4">
                                                    <label className="flex items-center gap-1 cursor-pointer">
                                                        <input type="radio" name={`status-${student.id}`} value="حاضر" checked={!isAbsent} onChange={() => handleAttendanceChange(student.id, 'status', 'حاضر')} className="form-radio text-green-500 focus:ring-green-500"/>
                                                        <span className="text-green-600 font-semibold">حاضر</span>
                                                    </label>
                                                    <label className="flex items-center gap-1 cursor-pointer">
                                                        <input type="radio" name={`status-${student.id}`} value="متغيب" checked={isAbsent} onChange={() => handleAttendanceChange(student.id, 'status', 'متغيب')} className="form-radio text-red-500 focus:ring-red-500"/>
                                                        <span>متغيب</span>
                                                    </label>
                                                </div>
                                            </td>
                                            <td className="p-3">
                                                <div className="flex items-center gap-4">
                                                    <label className={`flex items-center gap-1 ${isAbsent ? 'cursor-pointer' : 'cursor-not-allowed opacity-50'}`}>
                                                        <input type="radio" name={`justified-${student.id}`} value="لا" checked={isUnjustified} disabled={!isAbsent} onChange={() => handleAttendanceChange(student.id, 'isJustified', false)} className="form-radio text-orange-500 focus:ring-orange-500"/>
                                                        <span>لا</span>
                                                    </label>
                                                    <label className={`flex items-center gap-1 ${isAbsent ? 'cursor-pointer' : 'cursor-not-allowed opacity-50'}`}>
                                                        <input type="radio" name={`justified-${student.id}`} value="نعم" checked={!isUnjustified} disabled={!isAbsent} onChange={() => handleAttendanceChange(student.id, 'isJustified', true)} className="form-radio text-sky-500 focus:ring-sky-500"/>
                                                        <span>نعم</span>
                                                    </label>
                                                </div>
                                            </td>
                                            <td className="p-3">
                                                <input
                                                    type="text"
                                                    value={attendance.reason}
                                                    onChange={(e) => handleAttendanceChange(student.id, 'reason', e.target.value)}
                                                    disabled={!isAbsent || !attendance.isJustified}
                                                    className="w-full p-1 border border-slate-300 rounded-md disabled:bg-slate-100 disabled:cursor-not-allowed"
                                                />
                                            </td>
                                            <td className="p-3">
                                                 <input
                                                    type="number"
                                                    min="0"
                                                    value={attendance.hours}
                                                    onChange={(e) => handleAttendanceChange(student.id, 'hours', parseInt(e.target.value) || 0)}
                                                    disabled={!isAbsent}
                                                    className="w-20 p-1 border border-slate-300 rounded-md text-center disabled:bg-slate-100 disabled:cursor-not-allowed"
                                                />
                                            </td>
                                             <td className="p-3">
                                                <select
                                                    value={attendance.notificationMethod}
                                                    onChange={(e) => handleAttendanceChange(student.id, 'notificationMethod', e.target.value)}
                                                    disabled={!isAbsent}
                                                    className="w-full p-1 border border-slate-300 rounded-md disabled:bg-slate-100 disabled:cursor-not-allowed"
                                                >
                                                    <option value="لا يوجد">لا يوجد</option>
                                                    <option value="WhatsApp">WhatsApp</option>
                                                    <option value="SMS">SMS</option>
                                                    <option value="اتصال هاتفي">اتصال هاتفي</option>
                                                </select>
                                            </td>
                                        </tr>
                                     );
                                })}
                            </tbody>
                        </table>
                    </div>
                    <div className="p-4 bg-slate-50 border-t border-slate-200 flex justify-end gap-3">
                         <button onClick={handleNotify} className="flex items-center gap-2 px-5 py-2 bg-green-500 text-white font-bold rounded-md hover:bg-green-600">
                             <WhatsAppIcon className="w-5 h-5"/>
                            <span>إرسال إشعار للمتغيبين</span>
                        </button>
                        <button onClick={handleSave} className="px-6 py-2 bg-sky-500 text-white font-bold rounded-md hover:bg-sky-600">
                            حفظ الحضور
                        </button>
                    </div>
                </>
            )}

            {activeSubTab === 'لائحة الغيابات' && (
                <AbsenceListView attendanceHistory={attendanceHistory} students={students} />
            )}
            
        </div>
    );
};


interface BehaviorViewProps {
    students: Student[];
    behaviorIncidents: BehaviorIncident[];
    onSaveIncident: (incident: Omit<BehaviorIncident, 'id'>) => Promise<void>;
    onSaveMultipleIncidents: (incidents: Omit<BehaviorIncident, 'id'>[]) => Promise<void>;
    onSendNotification: (student: Student, incident: BehaviorIncident) => void;
    onViewReport: (url: string) => void;
}

const BehaviorView: FC<BehaviorViewProps> = ({ students, behaviorIncidents, onSaveMultipleIncidents, onViewReport }) => {
    const [activeSubTab, setActiveSubTab] = useState('تسجيل المخالفات');
    const [incidentDate, setIncidentDate] = useState(new Date().toISOString().split('T')[0]);

    // State for the new list view
    const [searchTerm, setSearchTerm] = useState('');
    const [selectedClass, setSelectedClass] = useState('الكل');
    const [showAll, setShowAll] = useState(true);
    const [incidentsData, setIncidentsData] = useState<Record<number, Partial<Omit<BehaviorIncident, 'id' | 'studentId' | 'date'>>>>({});
    const [selectedStudents, setSelectedStudents] = useState<Record<number, boolean>>({});

    const classes = useMemo(() => ['الكل', ...new Set(students.map(s => s.class).sort())], [students]);
    
    const filteredStudents = useMemo(() => {
        return students.filter(student => {
            const classMatch = showAll || selectedClass === 'الكل' || student.class === selectedClass;
            if (!classMatch) {
                return false;
            }
            if (searchTerm.trim() === '') {
                return true;
            }
            const term = searchTerm.toLowerCase();
            const nameMatch = `${student.firstName} ${student.lastName}`.toLowerCase().includes(term);
            const codeMatch = student.code.toString().includes(term);
            return nameMatch || codeMatch;
        });
    }, [students, searchTerm, selectedClass, showAll]);

    const handleIncidentDataChange = (studentId: number, field: keyof Omit<BehaviorIncident, 'id' | 'studentId' | 'date'>, value: any) => {
        setIncidentsData(prev => ({
            ...prev,
            [studentId]: {
                ...prev[studentId],
                [field]: value
            }
        }));
        if (value && value !== 'سلوك عادي' && value !== 'لا يوجد' && value !== 'لا' && !selectedStudents[studentId]) {
             handleStudentSelect(studentId, true);
        }
    };
    
    const handleReportUpload = (e: React.ChangeEvent<HTMLInputElement>, studentId: number) => {
        const file = e.target.files?.[0];
        if (file) {
            const reader = new FileReader();
            reader.onloadend = () => {
                handleIncidentDataChange(studentId, 'teacherReportScanUrl', reader.result as string);
                handleIncidentDataChange(studentId, 'teacherReportScanned', 'نعم');
            };
            reader.readAsDataURL(file);
        }
        e.target.value = '';
    };

    const removeReportUpload = (studentId: number) => {
        handleIncidentDataChange(studentId, 'teacherReportScanUrl', undefined);
        handleIncidentDataChange(studentId, 'teacherReportScanned', 'لا');
    };

    const handleStudentSelect = (studentId: number, isSelected: boolean) => {
        setSelectedStudents(prev => ({ ...prev, [studentId]: isSelected }));
    };

    const handleSelectAll = (e: React.ChangeEvent<HTMLInputElement>) => {
        const isSelected = e.target.checked;
        const newSelected: Record<number, boolean> = {};
        filteredStudents.forEach(s => {
            newSelected[s.id] = isSelected;
        });
        setSelectedStudents(newSelected);
    };

    const handleSave = async () => {
        const incidentsToSave: Omit<BehaviorIncident, 'id'>[] = Object.keys(selectedStudents)
            .filter(id => selectedStudents[Number(id)])
            .map(idStr => {
                const studentId = Number(idStr);
                const data = incidentsData[studentId];
                if (!data || !data.incident || data.incident === 'سلوك عادي') {
                    return null;
                }
                const incident: Omit<BehaviorIncident, 'id'> = {
                    studentId,
                    date: incidentDate,
                    incident: data.incident,
                    actionTaken: data.actionTaken || 'لا يوجد',
                    teacher: data.teacher || '',
                    subject: data.subject || '',
                    teacherReport: data.teacherReport || 'لا',
                    teacherReportScanned: data.teacherReportScanned || 'لا',
                    note: data.note || '',
                    guardianNotificationMethod: data.guardianNotificationMethod || 'لا يوجد',
                    ...(data.teacherReportScanUrl && { teacherReportScanUrl: data.teacherReportScanUrl })
                };
                return incident;
            })
            .filter((inc): inc is Omit<BehaviorIncident, 'id'> => inc !== null);

        if (incidentsToSave.length === 0) {
            alert('الرجاء تحديد تلميذ واحد على الأقل وإدخال نوع المخالفة.');
            return;
        }

        await onSaveMultipleIncidents(incidentsToSave);
        setIncidentsData({});
        setSelectedStudents({});
    };

    const incidentOptions = [
        'سلوك عادي',
        'التحدث أثناء الدرس',
        'عدم إحضار الواجب المدرسي',
        'عدم الانتباه',
        'الشغب داخل الفصل',
        'استعمال الهاتف',
        'الغش في الامتحان',
        'تخريب ممتلكات',
        'العنف اللفظي',
        'العنف الجسدي',
        'مخالفة أخرى'
    ];
    const actionOptions = [
        'لا يوجد',
        'تنبيه',
        'إنذار شفوي',
        'إنذار كتابي',
        'إخبار ولي الأمر',
        'عرض على المجلس التأديبي'
    ];
    const notificationOptions = ['لا يوجد', 'WhatsApp', 'SMS', 'اتصال هاتفي'];
    const yesNoOptions = ['لا', 'نعم'];

    const studentMap = useMemo(() => new Map(students.map(s => [s.id, s])), [students]);
    
    return (
        <div className="mt-4 bg-white rounded-lg shadow-sm border border-slate-200">
             <div className="p-4 flex justify-between items-center border-b border-slate-200">
                <h2 className="text-xl font-bold text-slate-700">إدارة السلوك</h2>
                 <div className="flex gap-2">
                    <button
                        onClick={() => setActiveSubTab('تسجيل المخالفات')}
                        className={`px-4 py-2 rounded-md font-semibold text-sm ${activeSubTab === 'تسجيل المخالفات' ? 'bg-orange-500 text-white' : 'bg-slate-200 text-slate-800 hover:bg-slate-300'}`}>
                        تسجيل المخالفات
                    </button>
                    <button
                        onClick={() => setActiveSubTab('سجل المخالفات')}
                        className={`px-4 py-2 rounded-md font-semibold text-sm ${activeSubTab === 'سجل المخالفات' ? 'bg-gray-700 text-white' : 'bg-slate-200 text-slate-800 hover:bg-slate-300'}`}>
                        سجل المخالفات
                    </button>
                </div>
            </div>
            
            {activeSubTab === 'تسجيل المخالفات' && (
                <>
                    <div className="p-4 grid grid-cols-1 md:grid-cols-4 gap-4 items-center border-b border-slate-200 bg-slate-50">
                        <div className="md:col-span-1">
                            <label className="block text-xs font-medium text-slate-600 mb-1">بحث عن التلميذ بالاسم</label>
                            <input
                                type="text"
                                placeholder="اكتب اسم التلميذ..."
                                value={searchTerm}
                                onChange={e => setSearchTerm(e.target.value)}
                                className="w-full p-2 border border-slate-300 rounded-md"
                            />
                        </div>
                        <div>
                             <label className="block text-xs font-medium text-slate-600 mb-1">فلترة بالقسم</label>
                            <select
                                value={selectedClass}
                                onChange={e => setSelectedClass(e.target.value)}
                                disabled={showAll}
                                className="w-full p-2 border border-slate-300 rounded-md bg-white disabled:bg-slate-200"
                            >
                                {classes.map(c => <option key={c} value={c}>{c === 'الكل' ? 'الكل' : c}</option>)}
                            </select>
                        </div>
                        <div className="flex items-end h-full">
                            <label className="flex items-center gap-2 cursor-pointer">
                                <input
                                    type="checkbox"
                                    checked={showAll}
                                    onChange={e => setShowAll(e.target.checked)}
                                    className="form-checkbox h-5 w-5 rounded text-sky-600"
                                />
                                <span className="text-sm font-medium text-slate-700">عرض كل التلاميذ</span>
                            </label>
                        </div>
                        <div>
                            <label className="block text-xs font-medium text-slate-600 mb-1">التاريخ</label>
                            <input
                                type="date"
                                value={incidentDate}
                                onChange={e => setIncidentDate(e.target.value)}
                                className="w-full p-2 border border-slate-300 rounded-md"
                            />
                        </div>
                    </div>
                    
                    <div className="overflow-x-auto" style={{maxHeight: '60vh'}}>
                        <table className="w-full text-right text-sm">
                            <thead className="bg-slate-100 sticky top-0 z-10">
                                <tr>
                                    <th className="p-2 w-10 text-center"><input type="checkbox" onChange={handleSelectAll} className="form-checkbox rounded" /></th>
                                    <th className="p-2 font-semibold">التلميذ</th>
                                    <th className="p-2 font-semibold w-40">نوع المخالفة</th>
                                    <th className="p-2 font-semibold w-32">الأستاذ</th>
                                    <th className="p-2 font-semibold w-32">المادة</th>
                                    <th className="p-2 font-semibold w-32">تقرير الأستاذ</th>
                                    <th className="p-2 font-semibold w-32">مسح التقرير</th>
                                    <th className="p-2 font-semibold w-40">ملاحظة</th>
                                    <th className="p-2 font-semibold w-32">الإجراءات</th>
                                    <th className="p-2 font-semibold w-32">إخبار ولي الأمر</th>
                                </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-100">
                                {filteredStudents.length > 0 ? filteredStudents.map(student => {
                                    const incident = incidentsData[student.id] || {};
                                    return (
                                        <tr key={student.id} className={selectedStudents[student.id] ? 'bg-sky-50' : 'hover:bg-slate-50'}>
                                            <td className="p-2 text-center"><input type="checkbox" checked={!!selectedStudents[student.id]} onChange={e => handleStudentSelect(student.id, e.target.checked)} className="form-checkbox rounded" /></td>
                                            <td className="p-2 font-semibold">{`${student.lastName} ${student.firstName}`}</td>
                                            <td className="p-1"><select value={incident.incident || 'سلوك عادي'} onChange={e => handleIncidentDataChange(student.id, 'incident', e.target.value)} className="w-full p-1.5 border border-slate-200 rounded-md text-xs"><option disabled value="سلوك عادي">اختر نوع المخالفة</option>{incidentOptions.map(o => <option key={o} value={o}>{o}</option>)}</select></td>
                                            <td className="p-1"><input type="text" placeholder="اسم الأستاذ" value={incident.teacher || ''} onChange={e => handleIncidentDataChange(student.id, 'teacher', e.target.value)} className="w-full p-1.5 border border-slate-200 rounded-md text-xs" /></td>
                                            <td className="p-1"><input type="text" placeholder="المادة" value={incident.subject || ''} onChange={e => handleIncidentDataChange(student.id, 'subject', e.target.value)} className="w-full p-1.5 border border-slate-200 rounded-md text-xs" /></td>
                                            <td className="p-1"><select value={incident.teacherReport || 'لا'} onChange={e => handleIncidentDataChange(student.id, 'teacherReport', e.target.value as 'نعم' | 'لا')} className="w-full p-1.5 border border-slate-200 rounded-md text-xs">{yesNoOptions.map(o => <option key={o} value={o}>{o}</option>)}</select></td>
                                            <td className="p-1">
                                                {incident.teacherReportScanUrl ? (
                                                    <div className="flex items-center justify-between text-xs p-1.5 text-green-700 bg-green-50 rounded-md">
                                                        <div className="flex items-center gap-1">
                                                            <CheckIcon className="w-4 h-4 text-green-500" />
                                                            <span>تم الرفع</span>
                                                        </div>
                                                        <button type="button" onClick={() => removeReportUpload(student.id)} className="text-red-500 hover:text-red-700">
                                                            <XIcon className="w-4 h-4" title="إزالة" />
                                                        </button>
                                                    </div>
                                                ) : (
                                                    <>
                                                        <input
                                                            type="file"
                                                            id={`report-upload-${student.id}`}
                                                            className="hidden"
                                                            onChange={(e) => handleReportUpload(e, student.id)}
                                                            accept="image/*,.pdf"
                                                        />
                                                        <button
                                                            type="button"
                                                            onClick={() => document.getElementById(`report-upload-${student.id}`)?.click()}
                                                            className="w-full p-1.5 border border-slate-200 rounded-md text-xs bg-white hover:bg-slate-50 text-slate-600 font-semibold"
                                                        >
                                                            رفع التقرير
                                                        </button>
                                                    </>
                                                )}
                                            </td>
                                            <td className="p-1"><input type="text" placeholder="ملاحظة" value={incident.note || ''} onChange={e => handleIncidentDataChange(student.id, 'note', e.target.value)} className="w-full p-1.5 border border-slate-200 rounded-md text-xs" /></td>
                                            <td className="p-1"><select value={incident.actionTaken || 'لا يوجد'} onChange={e => handleIncidentDataChange(student.id, 'actionTaken', e.target.value)} className="w-full p-1.5 border border-slate-200 rounded-md text-xs">{actionOptions.map(o => <option key={o} value={o}>{o}</option>)}</select></td>
                                            <td className="p-1"><select value={incident.guardianNotificationMethod || 'لا يوجد'} onChange={e => handleIncidentDataChange(student.id, 'guardianNotificationMethod', e.target.value)} className="w-full p-1.5 border border-slate-200 rounded-md text-xs">{notificationOptions.map(o => <option key={o} value={o}>{o}</option>)}</select></td>
                                        </tr>
                                    );
                                }) : (
                                    <tr><td colSpan={10} className="text-center p-6 text-slate-500">لا يوجد تلاميذ مطابقون لخيارات البحث.</td></tr>
                                )}
                            </tbody>
                        </table>
                    </div>
                     <div className="p-4 bg-slate-100 border-t-2 border-slate-200 flex justify-end sticky bottom-0">
                        <button onClick={handleSave} className="px-8 py-3 bg-green-600 text-white font-bold rounded-md hover:bg-green-700 text-base shadow-lg transition-transform transform hover:scale-105">
                            حفظ المخالفات ({Object.values(selectedStudents).filter(Boolean).length})
                        </button>
                    </div>
                </>
            )}
            
            {activeSubTab === 'سجل المخالفات' && (
                <div className="overflow-x-auto">
                    {behaviorIncidents.length === 0 ? (
                        <p className="p-6 text-center text-slate-500">لا توجد مخالفات مسجلة.</p>
                    ) : (
                        <table className="w-full text-right text-sm">
                            <thead className="bg-slate-100">
                                <tr>
                                    <th className="p-3">التاريخ</th>
                                    <th className="p-3">التلميذ</th>
                                    <th className="p-3">المخالفة</th>
                                    <th className="p-3">الإجراء المتخذ</th>
                                    <th className="p-3">الأستاذ</th>
                                    <th className="p-3">المادة</th>
                                    <th className="p-3">إشعار ولي الأمر</th>
                                    <th className="p-3">التقرير المرفق</th>
                                </tr>
                            </thead>
                            <tbody className="divide-y">
                                {behaviorIncidents.sort((a,b) => new Date(b.date).getTime() - new Date(a.date).getTime()).map(incident => {
                                    const student = studentMap.get(incident.studentId);
                                    return (
                                        <tr key={incident.id}>
                                            <td className="p-3">{incident.date}</td>
                                            <td className="p-3 font-semibold">{student ? `${student.lastName} ${student.firstName}` : `(تلميذ محذوف)`}</td>
                                            <td className="p-3">{incident.incident}</td>
                                            <td className="p-3">{incident.actionTaken}</td>
                                            <td className="p-3">{incident.teacher}</td>
                                            <td className="p-3">{incident.subject}</td>
                                            <td className="p-3">{incident.guardianNotificationMethod}</td>
                                            <td className="p-3 text-center">
                                                {incident.teacherReportScanUrl ? (
                                                    <button onClick={() => onViewReport(incident.teacherReportScanUrl!)} className="px-3 py-1 bg-sky-100 text-sky-700 text-xs font-bold rounded-md hover:bg-sky-200">
                                                        عرض التقرير
                                                    </button>
                                                ) : (
                                                    <span className="text-slate-400">-</span>
                                                )}
                                            </td>
                                        </tr>
                                    );
                                })}
                            </tbody>
                        </table>
                    )}
                </div>
            )}
        </div>
    );
};


interface MessageLogViewProps {
    log: MessageRecord[];
    students: Student[];
}

const MessageLogView: FC<MessageLogViewProps> = ({ log, students }) => {
    const studentMap = useMemo(() => new Map(students.map(s => [s.id, s])), [students]);
    
    return (
        <div className="mt-4 bg-white rounded-lg shadow-sm">
             <div className="p-4 border-b">
                <h2 className="text-xl font-bold text-slate-700">سجل الرسائل النصية</h2>
            </div>
             <div className="overflow-x-auto">
                <table className="w-full text-right text-sm">
                    <thead className="bg-slate-100 text-slate-600">
                        <tr>
                            <th className="p-3">تاريخ الإرسال</th>
                            <th className="p-3">اسم التلميذ</th>
                            <th className="p-3">القسم</th>
                            <th className="p-3">القناة</th>
                            <th className="p-3">نص الرسالة</th>
                            <th className="p-3">الحالة</th>
                        </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                        {log.map(record => {
                             const student = studentMap.get(record.studentId);
                             return (
                                <tr key={record.id} className="hover:bg-slate-50">
                                    <td className="p-3">{new Date(record.date).toLocaleString('ar-MA')}</td>
                                    <td className="p-3 font-semibold">{record.studentName}</td>
                                    <td className="p-3">{student?.class || 'غير معروف'}</td>
                                    <td className="p-3">
                                        <div className="flex items-center gap-2">
                                            {record.channel === 'WhatsApp' ? 
                                                <WhatsAppIcon className="w-5 h-5 text-green-500" /> : 
                                                <MailIcon className="w-5 h-5 text-sky-500" />
                                            }
                                            <span className="font-semibold">{record.channel}</span>
                                        </div>
                                    </td>
                                    <td className="p-3"><div className="max-w-md whitespace-pre-wrap">{record.message}</div></td>
                                    <td className="p-3">
                                        <span className="px-2 py-1 text-xs font-semibold text-green-800 bg-green-100 rounded-full">
                                            {record.status === 'sent' ? 'مرسلة' : record.status}
                                        </span>
                                    </td>
                                </tr>
                             );
                        })}
                    </tbody>
                </table>
            </div>
        </div>
    );
};


interface ParentReportViewProps {
    students: Student[];
    attendanceHistory: AttendanceRecord[];
    behaviorIncidents: BehaviorIncident[];
    institutionInfo: InstitutionInfo;
    onReportGenerated: (studentId: number) => Promise<void>;
    onReportSigned: (studentId: number) => Promise<void>;
}

const ParentReportView: FC<ParentReportViewProps> = ({ students, attendanceHistory, behaviorIncidents, institutionInfo, onReportGenerated, onReportSigned }) => {
    const [selectedClass, setSelectedClass] = useState<string>('');
    const [selectedStudentId, setSelectedStudentId] = useState<number | null>(null);
    const [analysis, setAnalysis] = useState<string>('');
    const [isLoadingAnalysis, setIsLoadingAnalysis] = useState(false);
    const [showReport, setShowReport] = useState(false);
    const [includeAnalysisInPrint, setIncludeAnalysisInPrint] = useState(true);
    const reportContentRef = useRef<HTMLDivElement>(null);

    const classes = useMemo(() => [...new Set(students.map(s => s.class).sort())], [students]);
    const studentsInClass = useMemo(() => {
        if (!selectedClass) return [];
        return students.filter(s => s.class === selectedClass);
    }, [students, selectedClass]);
    
    const selectedStudent = useMemo(() => {
        return students.find(s => s.id === selectedStudentId);
    }, [students, selectedStudentId]);

    useEffect(() => {
        setShowReport(false);
        setAnalysis('');
    }, [selectedStudentId, selectedClass]);

    const filteredAttendance = useMemo(() => {
        if (!selectedStudentId) return [];
        return attendanceHistory.filter(r => r.studentId === selectedStudentId);
    }, [attendanceHistory, selectedStudentId]);

    const filteredBehavior = useMemo(() => {
         if (!selectedStudentId) return [];
        return behaviorIncidents.filter(i => i.studentId === selectedStudentId);
    }, [behaviorIncidents, selectedStudentId]);

    const handleCreateReport = () => {
        if (!selectedStudentId) {
            alert('الرجاء اختيار القسم ثم التلميذ.');
            return;
        }
        setShowReport(true);
    };

    const handleGenerateAnalysis = async () => {
        if (!selectedStudent) return;
        setIsLoadingAnalysis(true);
        setAnalysis('');
        try {
            const result = await generateParentReportAnalysis(selectedStudent, filteredAttendance, filteredBehavior);
            setAnalysis(result);
        } catch (error) {
            console.error("Error generating analysis:", error);
            setAnalysis("حدث خطأ أثناء إنشاء التحليل.");
        } finally {
            setIsLoadingAnalysis(false);
        }
    };
    
    const handlePrint = async () => {
        if (!reportContentRef.current || !selectedStudent) return;
    
        await onReportGenerated(selectedStudent.id);
        await onReportSigned(selectedStudent.id);
    
        const printWindow = window.open('', '_blank');
        if (!printWindow) {
            alert('الرجاء السماح بالنوافذ المنبثقة لطباعة التقرير.');
            return;
        }
    
        const reportNode = reportContentRef.current.cloneNode(true) as HTMLElement;
    
        if (!includeAnalysisInPrint) {
            const analysisSection = reportNode.querySelector('#ai-analysis-section');
            if (analysisSection) {
                analysisSection.remove();
            }
        }
    
        const content = reportNode.innerHTML;
    
        printWindow.document.write(`
            <html>
                <head>
                    <title>تقرير التلميذ(ة)</title>
                    <script src="https://cdn.tailwindcss.com"></script>
                    <link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700&display=swap" rel="stylesheet">
                    <style>
                        body { 
                            font-family: 'Cairo', sans-serif; 
                            direction: rtl; 
                        }
                        @media print {
                            @page {
                                size: A4 portrait;
                                margin: 1cm;
                            }
                            html, body {
                                height: 100%;
                                margin: 0;
                                padding: 0;
                                -webkit-print-color-adjust: exact; 
                            }
                            .no-print { display: none; }
                            .print-page-container {
                                display: flex;
                                flex-direction: column;
                                height: 100%;
                                width: 100%;
                                box-sizing: border-box;
                            }
                            .print-copy {
                                flex-basis: 50%;
                                max-height: 50%;
                                box-sizing: border-box;
                                padding: 0.5rem;
                                border: 1px solid #ccc;
                                overflow: hidden; /* Important: prevents content from pushing layout */
                            }
                            .print-copy:first-of-type {
                                border-bottom: 2px dashed #999;
                            }
                        }
                    </style>
                </head>
                <body>
                    <div class="print-page-container">
                        <div class="print-copy">
                            <h2 class="text-center font-bold mb-2">نسخة ولي الأمر</h2>
                            ${content}
                        </div>
                        <div class="print-copy">
                             <h2 class="text-center font-bold mb-2">نسخة للإدارة (ملف التلميذ)</h2>
                            ${content}
                        </div>
                    </div>
                </body>
            </html>
        `);
        printWindow.document.close();
        printWindow.focus();
        setTimeout(() => {
            printWindow.print();
            printWindow.close();
        }, 500);
    };

    return (
        <div className="mt-4 bg-white rounded-lg shadow-sm">
            <div className="p-4 border-b">
                <h2 className="text-xl font-bold text-slate-700">تقارير أولياء الأمور</h2>
            </div>
            <div className="p-4 grid grid-cols-1 md:grid-cols-3 gap-4 items-end">
                 <div>
                    <label htmlFor="class-select" className="block text-sm font-medium text-slate-700">اختر القسم</label>
                    <select 
                        id="class-select"
                        value={selectedClass} 
                        onChange={(e) => {
                            setSelectedClass(e.target.value);
                            setSelectedStudentId(null);
                        }} 
                        className="mt-1 block w-full p-2 border border-slate-300 rounded-md"
                    >
                        <option value="" disabled>-- اختر قسماً --</option>
                        {classes.map(c => <option key={c} value={c}>{c}</option>)}
                    </select>
                </div>
                <div className="md:col-span-1">
                    <label htmlFor="student-select" className="block text-sm font-medium text-slate-700">اختر التلميذ</label>
                    <select 
                        id="student-select"
                        value={selectedStudentId ?? ''} 
                        onChange={(e) => setSelectedStudentId(e.target.value ? parseInt(e.target.value) : null)} 
                        className="mt-1 block w-full p-2 border border-slate-300 rounded-md"
                        disabled={!selectedClass}
                    >
                        <option value="" disabled>-- اختر تلميذاً --</option>
                        {studentsInClass.map(s => <option key={s.id} value={s.id}>{`${s.lastName} ${s.firstName}`}</option>)}
                    </select>
                </div>
                <div>
                    <button 
                        onClick={handleCreateReport} 
                        className="w-full px-6 py-2 bg-sky-500 text-white font-bold rounded-md hover:bg-sky-600 disabled:bg-slate-300 whitespace-nowrap"
                        disabled={!selectedStudentId}
                    >
                        إنشاء تقرير
                    </button>
                </div>
            </div>
            
            {showReport && selectedStudent && (
                <div className="p-4 border-t border-slate-200">
                    <div ref={reportContentRef} className="p-6 border rounded-md bg-white">
                        {/* Report Header */}
                        <div className="flex justify-between items-start pb-4 border-b mb-4">
                            <div>
                                <h3 className="text-2xl font-bold text-slate-800">{institutionInfo.name}</h3>
                                {institutionInfo.phone && <p className="text-sm text-slate-500">{institutionInfo.phone}</p>}
                            </div>
                            {institutionInfo.logoUrl && (
                                <img src={institutionInfo.logoUrl} alt="شعار المؤسسة" className="h-16 w-16 object-contain" />
                            )}
                        </div>
                         <h4 className="text-xl font-bold text-center mb-6 bg-slate-100 p-2 rounded-md">تقرير التلميذ(ة)</h4>
                        
                        {/* Student Info */}
                        <div className="grid grid-cols-3 gap-4 mb-6 text-sm">
                            <div className="p-2 bg-slate-50 rounded"><strong>الاسم الكامل:</strong> {`${selectedStudent.firstName} ${selectedStudent.lastName}`}</div>
                            <div className="p-2 bg-slate-50 rounded"><strong>الرمز:</strong> {selectedStudent.code}</div>
                            <div className="p-2 bg-slate-50 rounded"><strong>القسم:</strong> {selectedStudent.class}</div>
                        </div>

                        {/* Attendance Section */}
                        <div className="mb-6">
                            <h5 className="font-bold text-lg mb-2 border-b-2 border-slate-200 pb-1">ملخص الحضور</h5>
                            {filteredAttendance.length > 0 ? (
                                <ul className="list-disc pr-5 space-y-1">
                                     {filteredAttendance.filter(r => r.status === 'متغيب').map(r => (
                                        <li key={r.id}>
                                            <span className="font-semibold">{r.date}:</span> متغيب ({r.hours} ساعات) - {r.isJustified ? `مبرر (${r.reason})` : '(غير مبرر)'}
                                        </li>
                                    ))}
                                    {filteredAttendance.filter(r => r.status === 'متغيب').length === 0 && <p className="text-slate-600">لم يتم تسجيل أي غياب خلال هذه الفترة.</p>}
                                </ul>
                            ) : <p className="text-slate-600">لا توجد بيانات حضور لهذه الفترة.</p>}
                        </div>

                        {/* Behavior Section */}
                         <div className="mb-6">
                            <h5 className="font-bold text-lg mb-2 border-b-2 border-slate-200 pb-1">ملخص السلوك</h5>
                             {filteredBehavior.length > 0 ? (
                                <ul className="list-disc pr-5 space-y-1">
                                    {filteredBehavior.map(i => (
                                        <li key={i.id}>
                                            <span className="font-semibold">{i.date}:</span> {i.incident} (الإجراء: {i.actionTaken})
                                        </li>
                                    ))}
                                </ul>
                            ) : <p className="text-slate-600">لم يتم تسجيل أي ملاحظات سلوكية خلال هذه الفترة.</p>}
                        </div>
                        
                        {/* AI Analysis Section */}
                         <div id="ai-analysis-section" className="mb-6">
                            <div className="flex justify-between items-center mb-2 border-b-2 border-slate-200 pb-1">
                                <h5 className="font-bold text-lg">تحليل وملاحظات</h5>
                                <button onClick={handleGenerateAnalysis} disabled={isLoadingAnalysis} className="no-print flex items-center gap-2 px-3 py-1 bg-sky-100 text-sky-700 text-xs font-bold rounded-md hover:bg-sky-200 disabled:opacity-50">
                                    <SparklesIcon className="w-4 h-4" />
                                    <span>{isLoadingAnalysis ? 'جاري التحليل...' : 'تحليل بالذاء الاصطناعي'}</span>
                                </button>
                            </div>
                             {isLoadingAnalysis && <p className="text-slate-500 animate-pulse">جاري إنشاء التحليل...</p>}
                             {analysis && <div className="prose prose-sm max-w-none" dangerouslySetInnerHTML={{ __html: analysis.replace(/\n/g, '<br />') }}></div>}
                        </div>
                        
                        {/* Signature Section */}
                        <div className="pt-16 flex justify-around text-center text-sm text-slate-800">
                            <div>
                                <p className="font-bold mb-2">توقيع ولي الأمر</p>
                                <div className="h-16 w-48"></div> {/* Spacer for signature */}
                                <p className="border-t pt-1 text-xs text-slate-500">(الاسم الكامل والتوقيع)</p>
                            </div>
                            <div>
                                <p className="font-bold mb-2">خاتم وتوقيع الإدارة</p>
                                <div className="h-16 w-48"></div> {/* Spacer for signature */}
                                <p className="border-t pt-1 text-xs text-slate-500">(الخاتم والتوقيع)</p>
                            </div>
                        </div>

                        {/* Footer */}
                        <div className="pt-4 mt-8 text-xs text-center text-slate-400 border-t">
                            <p>تم إنشاء هذا التقرير بتاريخ {new Date().toLocaleDateString('ar-MA')}</p>
                            <p>هذا التقرير صالح للمراجعة من طرف ولي الأمر فقط.</p>
                        </div>
                    </div>
                    
                    <div className="mt-4 flex justify-end items-center gap-4">
                        <label className="flex items-center gap-2 text-sm text-slate-600 cursor-pointer">
                            <input 
                                type="checkbox"
                                checked={includeAnalysisInPrint}
                                onChange={(e) => setIncludeAnalysisInPrint(e.target.checked)}
                                className="form-checkbox h-4 w-4 rounded text-sky-600"
                            />
                            <span>تضمين التحليل بالذكاء الاصطناعي في الطباعة</span>
                        </label>
                        <button onClick={handlePrint} className="flex items-center gap-2 px-5 py-2 bg-slate-700 text-white font-bold rounded-md hover:bg-slate-800">
                           <PrinterIcon className="w-5 h-5"/>
                            <span>طباعة التقرير</span>
                        </button>
                    </div>
                </div>
            )}
        </div>
    );
};


interface ReportsViewProps {
    students: Student[];
    attendanceHistory: AttendanceRecord[];
    behaviorIncidents: BehaviorIncident[];
    reportHistory: ReportHistoryItem[];
    reportSignatures: ReportSignatureRecord[];
}

const ReportsView: FC<ReportsViewProps> = ({ students, attendanceHistory, behaviorIncidents, reportHistory, reportSignatures }) => {
    const [selectedClass, setSelectedClass] = useState<string>('all');
    const [startDate, setStartDate] = useState('');
    const [endDate, setEndDate] = useState('');

    const classes = useMemo(() => ['all', ...Array.from(new Set(students.map(s => s.class))).sort()], [students]);

    const reportData = useMemo(() => {
        let filteredStudents = students;
        if (selectedClass !== 'all') {
            filteredStudents = students.filter(s => s.class === selectedClass);
        }

        const dateInRange = (dateStr: string) => {
            if (!dateStr) return false;
            if (!startDate && !endDate) return true; // No date filter
            const date = new Date(dateStr);
            const start = startDate ? new Date(startDate) : null;
            const end = endDate ? new Date(endDate) : null;
            
            if (start && date < start) return false;
            if (end) {
                end.setHours(23, 59, 59, 999);
                if (date > end) return false;
            }
            return true;
        };
        
        const studentDataMap = new Map<number, {
            absences: number,
            incidentsCount: number,
            reportsCount: number,
            signaturesCount: number,
        }>();
        
        students.forEach(s => {
            studentDataMap.set(s.id, {
                absences: 0,
                incidentsCount: 0,
                reportsCount: 0,
                signaturesCount: 0,
            });
        });

        attendanceHistory.forEach(rec => {
            if (rec.status === 'متغيب' && dateInRange(rec.date)) {
                const data = studentDataMap.get(rec.studentId);
                if (data) {
                    data.absences += rec.hours;
                }
            }
        });

        behaviorIncidents.forEach(inc => {
            if (dateInRange(inc.date)) {
                const data = studentDataMap.get(inc.studentId);
                if (data) {
                    data.incidentsCount += 1;
                }
            }
        });

        reportHistory.forEach(rep => {
            if (dateInRange(rep.generationDate)) {
                const data = studentDataMap.get(rep.studentId);
                if (data) {
                    data.reportsCount += 1;
                }
            }
        });
        
        reportSignatures.forEach(sig => {
            if (dateInRange(sig.signedAt)) {
                const data = studentDataMap.get(sig.studentId);
                if (data) {
                    data.signaturesCount += 1;
                }
            }
        });
        
        return filteredStudents.map(student => {
            const data = studentDataMap.get(student.id)!;
            return {
                student,
                totalAbsences: data.absences,
                incidentsCount: data.incidentsCount,
                reportsCount: data.reportsCount,
                signaturesCount: data.signaturesCount,
            };
        }).sort((a, b) => b.totalAbsences - a.totalAbsences);

    }, [students, attendanceHistory, behaviorIncidents, reportHistory, reportSignatures, selectedClass, startDate, endDate]);

    const handleExport = () => {
        const dataToExport = reportData.map(item => ({
            'الرمز': item.student.code,
            'النسب': item.student.lastName,
            'الإسم': item.student.firstName,
            'القسم': item.student.class,
            'غياب (ساعات)': item.totalAbsences,
            'المخالفات (عدد)': item.incidentsCount,
            'تقارير (عدد)': item.reportsCount,
            'حضور ولي الأمر (عدد)': item.signaturesCount
        }));
        
        const worksheet = XLSX.utils.json_to_sheet(dataToExport);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, 'تقرير إحصائي');
        
        const period = (startDate && endDate) ? `${startDate}_${endDate}` : 'general';
        const className = selectedClass === 'all' ? 'tous' : selectedClass;
        XLSX.writeFile(workbook, `rapport_statistiques_${className}_${period}.xlsx`);
    };

    return (
        <div className="mt-4 bg-white rounded-lg shadow-sm">
            <div className="p-4 border-b">
                <h2 className="text-xl font-bold text-slate-700">التقارير الإحصائية</h2>
            </div>
            <div className="p-4 grid grid-cols-1 md:grid-cols-4 gap-4">
                 <div>
                    <label className="block text-sm font-medium text-slate-700">القسم</label>
                     <select value={selectedClass} onChange={(e) => setSelectedClass(e.target.value)} className="mt-1 block w-full p-2 border border-slate-300 rounded-md">
                        {classes.map(c => <option key={c} value={c}>{c === 'all' ? 'جميع الأقسام' : c}</option>)}
                    </select>
                </div>
                 <div>
                    <label className="block text-sm font-medium text-slate-700">من تاريخ</label>
                    <input type="date" value={startDate} onChange={e => setStartDate(e.target.value)} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                </div>
                 <div>
                    <label className="block text-sm font-medium text-slate-700">إلى تاريخ</label>
                    <input type="date" value={endDate} onChange={e => setEndDate(e.target.value)} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                </div>
                <div className="self-end">
                     <button onClick={handleExport} className="w-full flex items-center justify-center gap-2 px-5 py-2 bg-green-600 text-white font-bold rounded-md hover:bg-green-700">
                        <DownloadIcon className="w-5 h-5"/>
                        <span>تصدير إلى Excel</span>
                    </button>
                </div>
            </div>
             <div className="overflow-x-auto">
                <table className="w-full text-right text-sm">
                    <thead className="bg-slate-100">
                        <tr>
                            <th className="p-3">التلميذ</th>
                            <th className="p-3">القسم</th>
                            <th className="p-3">غياب (ساعات)</th>
                            <th className="p-3">المخالفات (عدد)</th>
                            <th className="p-3">تقارير (عدد)</th>
                            <th className="p-3">حضور ولي الأمر (عدد)</th>
                        </tr>
                    </thead>
                    <tbody className="divide-y">
                        {reportData.map(item => (
                            <tr key={item.student.id}>
                                <td className="p-3 font-semibold">{`${item.student.lastName} ${item.student.firstName}`}</td>
                                <td className="p-3">{item.student.class}</td>
                                <td className="p-3 text-center font-bold text-red-600">{item.totalAbsences}</td>
                                <td className="p-3 text-center">{item.incidentsCount}</td>
                                <td className="p-3 text-center">{item.reportsCount}</td>
                                <td className="p-3 text-center">{item.signaturesCount}</td>
                            </tr>
                        ))}
                    </tbody>
                </table>
            </div>
        </div>
    );
};


interface SettingsViewProps {
    institutionInfo: InstitutionInfo;
    onSave: (info: InstitutionInfo) => Promise<void>;
    onExport: () => void;
    onImport: (file: File) => void;
    onReset: () => void;
}

const SettingsView: FC<SettingsViewProps> = ({ institutionInfo: initialInfo, onSave, onExport, onImport, onReset }) => {
    const [info, setInfo] = useState(initialInfo);
    const importInputRef = useRef<HTMLInputElement>(null);

    useEffect(() => {
        setInfo(initialInfo);
    }, [initialInfo]);

    const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const { name, value } = e.target;
        setInfo(prev => ({ ...prev, [name]: value }));
    };

    const handleLogoChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (file) {
            const reader = new FileReader();
            reader.onloadend = () => {
                setInfo(prev => ({ ...prev, logoUrl: reader.result as string }));
            };
            reader.readAsDataURL(file);
        }
    };
    
    const handleSaveClick = () => {
        onSave(info);
    };

    const handleImportClick = () => {
        importInputRef.current?.click();
    };

    const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (file) {
            onImport(file);
        }
        if (e.target) {
            e.target.value = ''; // Reset input to allow re-uploading the same file
        }
    };

    const handleResetClick = () => {
        if (confirm('هل أنت متأكد من رغبتك في إعادة تعيين قاعدة البيانات؟ سيتم حذف جميع البيانات بشكل نهائي.')) {
            onReset();
        }
    };

    return (
        <div className="mt-4 bg-white rounded-lg shadow-sm">
            <div className="p-4 border-b">
                <h2 className="text-xl font-bold text-slate-700">الإعدادات</h2>
            </div>
            <div className="p-6 space-y-8">
                {/* Institution Info */}
                <div className="space-y-4 p-4 border rounded-md">
                    <h3 className="font-bold text-lg text-slate-600">معلومات المؤسسة</h3>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                        <div>
                            <label className="block text-sm font-medium text-slate-700">اسم المؤسسة</label>
                            <input type="text" name="name" value={info.name} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">هاتف المؤسسة</label>
                            <input type="text" name="phone" value={info.phone} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">شعار المؤسسة</label>
                            <div className="flex items-center gap-4 mt-1">
                                {info.logoUrl && <img src={info.logoUrl} alt="logo" className="h-12 w-12 object-contain bg-slate-100 rounded-md p-1" />}
                                <input type="file" accept="image/*" onChange={handleLogoChange} className="text-sm" />
                            </div>
                        </div>
                    </div>
                </div>

                 {/* Twilio WhatsApp API Settings */}
                <div className="space-y-4 p-4 border rounded-md border-green-300 bg-green-50">
                    <h3 className="font-bold text-lg text-green-700">إعدادات Twilio WhatsApp API</h3>
                    <p className="text-sm text-green-600">
                        أدخل معلومات حساب Twilio الخاص بك للإرسال التلقائي. هذا يتطلب حساب Twilio مفعّل مع Sandbox مهيأ.
                        <a href="https://www.twilio.com/docs/whatsapp/sandbox" target="_blank" rel="noopener noreferrer" className="font-bold underline"> تعلم المزيد عن Twilio Sandbox</a>.
                    </p>
                    <div>
                        <label className="block text-sm font-medium text-slate-700">Messages API URL</label>
                        <input 
                            type="text" 
                            name="whatsappApiUrl" 
                            value={info.whatsappApiUrl || ''} 
                            onChange={handleChange} 
                            className="mt-1 block w-full p-2 border border-slate-300 rounded-md font-mono"
                            placeholder="https://api.twilio.com/2010-04-01/Accounts/AC.../Messages.json"
                        />
                    </div>
                    <div>
                        <label className="block text-sm font-medium text-slate-700">Auth Token</label>
                        <input 
                            type="password" 
                            name="whatsappApiToken" 
                            value={info.whatsappApiToken || ''} 
                            onChange={handleChange} 
                            className="mt-1 block w-full p-2 border border-slate-300 rounded-md font-mono"
                            placeholder="Your Twilio Auth Token"
                        />
                    </div>
                    <div>
                        <label className="block text-sm font-medium text-slate-700">Twilio 'From' Number</label>
                        <input
                            type="text"
                            name="whatsappFromNumber"
                            value={info.whatsappFromNumber || ''}
                            onChange={handleChange}
                            className="mt-1 block w-full p-2 border border-slate-300 rounded-md font-mono"
                            placeholder="whatsapp:+14155238886"
                        />
                        <p className="mt-1 text-xs text-slate-500">هذا هو رقم Twilio Sandbox الخاص بك.</p>
                    </div>
                </div>

                <div className="p-4 bg-white border-t-2 border-slate-200 flex justify-end">
                    <button onClick={handleSaveClick} className="px-6 py-2 bg-sky-600 text-white font-bold rounded-md hover:bg-sky-700 shadow-md">
                        حفظ الإعدادات
                    </button>
                </div>

                {/* Data Management */}
                <div className="space-y-4 p-4 border rounded-md border-orange-300 bg-orange-50">
                    <h3 className="font-bold text-lg text-orange-700">إدارة البيانات</h3>
                    <div className="flex flex-wrap gap-4">
                        <button onClick={onExport} className="flex items-center gap-2 px-4 py-2 bg-slate-600 text-white font-semibold rounded-md hover:bg-slate-700">
                            <DownloadIcon className="w-5 h-5"/>
                            <span>تصدير نسخة احتياطية</span>
                        </button>
                         <button onClick={handleImportClick} className="flex items-center gap-2 px-4 py-2 bg-slate-600 text-white font-semibold rounded-md hover:bg-slate-700">
                            <UploadIcon className="w-5 h-5"/>
                            <span>استيراد نسخة احتياطية</span>
                        </button>
                        <input type="file" ref={importInputRef} onChange={handleFileChange} className="hidden" accept=".json" />
                    </div>
                </div>

                 {/* Reset Database */}
                <div className="space-y-4 p-4 border rounded-md border-red-300 bg-red-50">
                     <h3 className="font-bold text-lg text-red-700">إعادة تعيين قاعدة البيانات</h3>
                     <p className="text-sm text-red-600">
                        تحذير: هذا الإجراء سيقوم بحذف جميع البيانات المسجلة (التلاميذ، الحضور، السلوك، إلخ) بشكل نهائي. لا يمكن التراجع عن هذا الإجراء.
                     </p>
                    <button onClick={handleResetClick} className="flex items-center gap-2 px-4 py-2 bg-red-600 text-white font-bold rounded-md hover:bg-red-700">
                        <ExclamationTriangleIcon className="w-5 h-5"/>
                        <span>إعادة تعيين البيانات</span>
                    </button>
                </div>

            </div>
        </div>
    );
};

interface DashboardViewProps {
    students: Student[];
    attendanceHistory: AttendanceRecord[];
    behaviorIncidents: BehaviorIncident[];
}

const DashboardView: FC<DashboardViewProps> = ({ students, attendanceHistory, behaviorIncidents }) => {
    const today = new Date().toLocaleDateString('fr-CA'); // YYYY-MM-DD
    const [analysis, setAnalysis] = useState('');
    const [isAnalyzing, setIsAnalyzing] = useState(false);

    const studentMap = useMemo(() => new Map(students.map(s => [s.id, s])), [students]);
    
    const classes = useMemo(() => [...new Set(students.map(s => s.class).sort())], [students]);

    const dailyData = useMemo(() => {
        const dataByClass: Record<string, { absences: (AttendanceRecord & { student: Student })[], incidents: (BehaviorIncident & { student: Student })[] }> = {};

        classes.forEach(c => {
            dataByClass[c] = { absences: [], incidents: [] };
        });

        attendanceHistory.forEach(att => {
            if (att.date === today && att.status === 'متغيب') {
                const student = studentMap.get(att.studentId);
                if (student && student.class) {
                    if (!dataByClass[student.class]) {
                        dataByClass[student.class] = { absences: [], incidents: [] };
                    }
                    dataByClass[student.class].absences.push({ ...att, student });
                }
            }
        });

        behaviorIncidents.forEach(inc => {
            if (inc.date === today) {
                const student = studentMap.get(inc.studentId);
                if (student && student.class) {
                     if (!dataByClass[student.class]) {
                        dataByClass[student.class] = { absences: [], incidents: [] };
                    }
                    dataByClass[student.class].incidents.push({ ...inc, student });
                }
            }
        });

        return dataByClass;

    }, [today, students, attendanceHistory, behaviorIncidents, classes, studentMap]);
    
    // FIX: The `curr` parameter is inferred as 'unknown' from `Object.values`. Casting to `any` allows accessing properties.
    const totalAbsences = Object.values(dailyData).reduce((acc, curr) => acc + (curr as any).absences.length, 0);
    const totalIncidents = Object.values(dailyData).reduce((acc, curr) => acc + (curr as any).incidents.length, 0);

    const handleGenerateAnalysis = async () => {
        setIsAnalyzing(true);
        setAnalysis('');
        const allDailyAbsences = Object.values(dailyData).flatMap(d => (d as any).absences);
        const allDailyIncidents = Object.values(dailyData).flatMap(d => (d as any).incidents);

        try {
            const result = await generateDashboardAnalysis(allDailyAbsences, allDailyIncidents);
            setAnalysis(result);
        } catch (error) {
            console.error("Analysis generation failed:", error);
            setAnalysis("فشل إنشاء التحليل. الرجاء المحاولة مرة أخرى.");
        } finally {
            setIsAnalyzing(false);
        }
    };

    return (
        <div className="mt-4 space-y-6">
            <div className="p-6 bg-white rounded-lg shadow-sm border border-slate-200">
                <div className="flex justify-between items-center flex-wrap gap-2">
                    <h2 className="text-2xl font-bold text-slate-800">لوحة القيادة: ملخص اليوم</h2>
                    <div className="flex items-center gap-2 text-slate-500">
                        <CalendarIcon className="w-5 h-5" />
                        <span className="font-semibold">{new Date().toLocaleDateString('ar-MA', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' })}</span>
                    </div>
                </div>
                <div className="mt-4 grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div className="p-4 bg-red-50 border-l-4 border-red-500 rounded-r-lg rtl:border-r-4 rtl:border-l-0">
                        <h3 className="text-sm font-semibold text-red-700">إجمالي التلاميذ المتغيبين اليوم</h3>
                        <p className="text-3xl font-bold text-red-800">{totalAbsences}</p>
                    </div>
                    <div className="p-4 bg-orange-50 border-l-4 border-orange-500 rounded-r-lg rtl:border-r-4 rtl:border-l-0">
                        <h3 className="text-sm font-semibold text-orange-700">إجمالي المخالفات المسجلة اليوم</h3>
                        <p className="text-3xl font-bold text-orange-800">{totalIncidents}</p>
                    </div>
                </div>
            </div>

            {/* AI Analysis Section */}
            <div className="p-6 bg-white rounded-lg shadow-sm border border-slate-200">
                <div className="flex items-center gap-3 mb-4">
                    <SparklesIcon className="w-8 h-8 text-sky-500" />
                    <h2 className="text-xl font-bold text-slate-800">تحليل الذكاء الاصطناعي لملخص اليوم</h2>
                </div>
                
                {isAnalyzing ? (
                    <div className="text-center p-4">
                        <p className="animate-pulse text-slate-600 font-semibold">جاري تحليل البيانات...</p>
                    </div>
                ) : analysis ? (
                    <div className="prose prose-sm max-w-none text-slate-700 bg-slate-50 p-4 rounded-md border" dangerouslySetInnerHTML={{ __html: analysis.replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>').replace(/\n/g, '<br />') }}></div>
                ) : (
                    <div className="text-center p-4 border-2 border-dashed rounded-lg">
                        <p className="mb-4 text-slate-600">احصل على نظرة تحليلية سريعة لأهم أحداث اليوم بنقرة زر واحدة.</p>
                        <button 
                            onClick={handleGenerateAnalysis}
                            disabled={isAnalyzing || (totalAbsences === 0 && totalIncidents === 0)}
                            className="inline-flex items-center gap-2 px-6 py-2 bg-sky-500 text-white font-bold rounded-md hover:bg-sky-600 transition-colors shadow-sm disabled:bg-slate-300 disabled:cursor-not-allowed"
                        >
                            <SparklesIcon className="w-5 h-5"/>
                            <span>تحليل ملخص اليوم</span>
                        </button>
                        {(totalAbsences === 0 && totalIncidents === 0) && <p className="text-xs text-slate-500 mt-2">لا توجد بيانات لتحليلها اليوم.</p>}
                    </div>
                )}
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                {classes.map(className => {
                    const classData = dailyData[className] as any;
                    if (!classData || (classData.absences.length === 0 && classData.incidents.length === 0)) return null;
                    
                    return (
                        <div key={className} className="bg-white rounded-lg shadow-sm border border-slate-200 overflow-hidden">
                            <h3 className="p-4 bg-slate-100 text-lg font-bold text-slate-700 border-b border-slate-200">القسم: {className}</h3>
                            
                            <div className="p-4">
                                <h4 className="font-semibold text-red-600 mb-2">الغيابات ({classData.absences.length})</h4>
                                {classData.absences.length > 0 ? (
                                    <ul className="space-y-2 text-sm">
                                        {classData.absences.map((abs: any) => (
                                            <li key={abs.id} className="p-2 bg-red-50 rounded-md flex justify-between items-center">
                                                <span>{abs.student.lastName} {abs.student.firstName}</span>
                                                <span className="font-mono text-xs px-2 py-1 bg-red-200 text-red-800 rounded">{abs.hours} ساعة</span>
                                            </li>
                                        ))}
                                    </ul>
                                ) : (
                                    <p className="text-sm text-slate-500">لا يوجد غيابات مسجلة لهذا القسم اليوم.</p>
                                )}
                            </div>

                            <div className="p-4 border-t border-slate-100">
                                 <h4 className="font-semibold text-orange-600 mb-2">المخالفات ({classData.incidents.length})</h4>
                                 {classData.incidents.length > 0 ? (
                                    <ul className="space-y-2 text-sm">
                                        {classData.incidents.map((inc: any) => (
                                             <li key={inc.id} className="p-2 bg-orange-50 rounded-md">
                                                <div className="flex justify-between items-center">
                                                    <span className="font-semibold">{inc.student.lastName} {inc.student.firstName}</span>
                                                    <span className="text-xs font-semibold">{inc.actionTaken}</span>
                                                </div>
                                                <p className="text-slate-600 mt-1 text-xs pl-1">{inc.incident}</p>
                                            </li>
                                        ))}
                                    </ul>
                                ) : (
                                    <p className="text-sm text-slate-500">لا توجد مخالفات مسجلة لهذا القسم اليوم.</p>
                                )}
                            </div>
                        </div>
                    );
                })}
            </div>
        </div>
    );
}


// --- MODAL COMPONENTS ---
interface ModalProps {
  children: React.ReactNode;
  onClose: () => void;
  title: string;
  maxWidth?: string;
}

const Modal: FC<ModalProps> = ({ children, onClose, title, maxWidth = 'max-w-2xl' }) => (
    <div className="fixed inset-0 bg-black bg-opacity-50 z-40 flex justify-center items-center p-4" onClick={onClose}>
        <div className={`bg-white rounded-lg shadow-xl w-full ${maxWidth}`} onClick={e => e.stopPropagation()}>
            <div className="p-4 flex justify-between items-center border-b">
                <h3 className="text-xl font-bold">{title}</h3>
                <button onClick={onClose} className="text-slate-500 hover:text-slate-800"><XIcon className="w-6 h-6" /></button>
            </div>
            {children}
        </div>
    </div>
);

interface StudentDetailModalProps {
    student: Student;
    attendance: AttendanceRecord[];
    behavior: BehaviorIncident[];
    signatures: ReportSignatureRecord[];
    onClose: () => void;
    onViewReport: (url: string) => void;
}

const StudentDetailModal: FC<StudentDetailModalProps> = ({ student, attendance, behavior, signatures, onClose, onViewReport }) => {
    const sortedBehavior = [...behavior].sort((a,b) => new Date(b.date).getTime() - new Date(a.date).getTime());
    const sortedAttendance = [...attendance].sort((a,b) => new Date(b.date).getTime() - new Date(a.date).getTime());
    const sortedSignatures = [...signatures].sort((a, b) => new Date(b.signedAt).getTime() - new Date(a.signedAt).getTime());


    return (
        <Modal onClose={onClose} title={`ملف التلميذ(ة): ${student.firstName} ${student.lastName}`} maxWidth="max-w-4xl">
            <div className="p-6 bg-slate-50" style={{maxHeight: '80vh', overflowY: 'auto'}}>
                {/* Student Header */}
                <div className="flex items-start gap-6 p-4 bg-white rounded-lg shadow-sm border mb-6">
                    <img src={student.photoUrl} alt="Student" className="w-24 h-24 rounded-full object-cover border-4 border-slate-200" />
                    <div className="grid grid-cols-2 gap-x-6 gap-y-2 flex-1 text-sm">
                        <div className="col-span-2"><strong className="text-slate-500 min-w-[100px] inline-block">الاسم الكامل:</strong> <span className="font-semibold text-base">{`${student.lastName} ${student.firstName}`}</span></div>
                        <div><strong className="text-slate-500 min-w-[100px] inline-block">الرمز:</strong> {student.code}</div>
                        <div><strong className="text-slate-500 min-w-[100px] inline-block">القسم:</strong> {student.class}</div>
                        <div><strong className="text-slate-500 min-w-[100px] inline-block">الجنس:</strong> {student.gender}</div>
                        <div><strong className="text-slate-500 min-w-[100px] inline-block">تاريخ الميلاد:</strong> {student.dob}</div>
                        <div className="col-span-2"><strong className="text-slate-500 min-w-[100px] inline-block">الهاتف:</strong> {student.phone || 'لا يوجد'}</div>
                    </div>
                </div>
                
                {/* Behavior Section */}
                <div className="bg-white rounded-lg shadow-sm border mb-6">
                    <h4 className="p-3 text-lg font-bold text-slate-700 border-b">سجل السلوك</h4>
                    {sortedBehavior.length > 0 ? (
                         <div className="overflow-x-auto">
                            <table className="w-full text-right text-sm">
                                <thead className="bg-slate-100">
                                    <tr>
                                        <th className="p-2">التاريخ</th>
                                        <th className="p-2">المخالفة</th>
                                        <th className="p-2">الإجراء</th>
                                        <th className="p-2">الأستاذ</th>
                                        <th className="p-2">التقرير المرفق</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {sortedBehavior.map(incident => (
                                        <tr key={incident.id} className="border-b last:border-b-0 hover:bg-slate-50">
                                            <td className="p-2">{incident.date}</td>
                                            <td className="p-2">{incident.incident}</td>
                                            <td className="p-2">{incident.actionTaken}</td>
                                            <td className="p-2">{incident.teacher}</td>
                                            <td className="p-2 text-center">
                                                {incident.teacherReportScanUrl ? (
                                                    <button onClick={() => onViewReport(incident.teacherReportScanUrl!)} className="px-3 py-1 bg-sky-100 text-sky-700 text-xs font-bold rounded-md hover:bg-sky-200">
                                                        عرض
                                                    </button>
                                                ) : (
                                                    <span className="text-slate-400">-</span>
                                                )}
                                            </td>
                                        </tr>
                                    ))}
                                </tbody>
                            </table>
                        </div>
                    ) : <p className="p-4 text-slate-500">لا توجد مخالفات مسجلة.</p>}
                </div>

                {/* Attendance Section */}
                <div className="bg-white rounded-lg shadow-sm border">
                    <h4 className="p-3 text-lg font-bold text-slate-700 border-b">سجل الحضور</h4>
                     {sortedAttendance.length > 0 ? (
                         <div className="overflow-x-auto">
                            <table className="w-full text-right text-sm">
                                <thead className="bg-slate-100">
                                    <tr>
                                        <th className="p-2">التاريخ</th>
                                        <th className="p-2">الحالة</th>
                                        <th className="p-2">مبرر؟</th>
                                        <th className="p-2">الساعات</th>
                                        <th className="p-2">السبب</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {sortedAttendance.map(record => (
                                         <tr key={record.id} className={`border-b last:border-b-0 hover:bg-slate-50 ${record.status === 'متغيب' ? 'bg-red-50' : ''}`}>
                                            <td className="p-2">{record.date}</td>
                                            <td className="p-2 font-semibold">{record.status}</td>
                                            <td className="p-2">{record.status === 'متغيب' ? (record.isJustified ? 'نعم' : 'لا') : '-'}</td>
                                            <td className="p-2">{record.hours > 0 ? record.hours : '-'}</td>
                                            <td className="p-2">{record.reason !== 'بدون' ? record.reason : '-'}</td>
                                        </tr>
                                    ))}
                                </tbody>
                            </table>
                        </div>
                     ) : <p className="p-4 text-slate-500">لا توجد سجلات حضور.</p>}
                </div>

                {/* Report Signatures Section */}
                <div className="bg-white rounded-lg shadow-sm border mt-6">
                    <h4 className="p-3 text-lg font-bold text-slate-700 border-b">سجل توقيعات التقارير</h4>
                    {sortedSignatures.length > 0 ? (
                        <ul className="divide-y divide-slate-200">
                            {sortedSignatures.map(sig => (
                                <li key={sig.id} className="p-3 text-sm flex items-center gap-3">
                                    <CheckCircleIcon className="w-5 h-5 text-green-500" />
                                    <span>تم توقيع تقرير ولي الأمر بتاريخ: <strong className="font-mono">{new Date(sig.signedAt).toLocaleString('ar-MA')}</strong></span>
                                </li>
                            ))}
                        </ul>
                    ) : (
                        <p className="p-4 text-slate-500">لم يتم تسجيل أي توقيعات على التقارير.</p>
                    )}
                </div>

            </div>
             <div className="p-4 bg-slate-100 border-t flex justify-end">
                <button onClick={onClose} className="px-5 py-2 bg-slate-600 text-white font-semibold rounded-md hover:bg-slate-700">
                    إغلاق
                </button>
            </div>
        </Modal>
    );
};

interface EditStudentModalProps {
    student: Student;
    onSave: (student: Student) => void;
    onCancel: () => void;
}
const EditStudentModal: FC<EditStudentModalProps> = ({ student, onSave, onCancel }) => {
    const [formData, setFormData] = useState<Student>(student);
    const photoInputRef = useRef<HTMLInputElement>(null);

     const handleChange = (e: React.ChangeEvent<HTMLInputElement | HTMLSelectElement>) => {
        const { name, value } = e.target;
        setFormData(prev => ({ ...prev, [name]: name === 'code' ? (value ? parseInt(value) : 0) : value }));
    };

    const handlePhotoChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (file) {
            const reader = new FileReader();
            reader.onloadend = () => {
                setFormData(prev => ({...prev, photoUrl: reader.result as string}));
            };
            reader.readAsDataURL(file);
        }
    };

    const handleSubmit = (e: React.FormEvent) => {
        e.preventDefault();
        onSave(formData);
    };

    return (
        <Modal onClose={onCancel} title="تعديل بيانات التلميذ" maxWidth="max-w-3xl">
            <div className="p-6">
                 <form onSubmit={handleSubmit}>
                    <div className="grid grid-cols-1 md:grid-cols-3 gap-8">
                        {/* Photo section */}
                        <div className="md:col-span-1 flex flex-col items-center">
                            <img src={formData.photoUrl} alt="Student" className="w-40 h-40 rounded-full object-cover mb-4 border-4 border-slate-300" />
                            <input type="file" ref={photoInputRef} className="hidden" accept="image/*" onChange={handlePhotoChange} />
                            <button type="button" onClick={() => photoInputRef.current?.click()} className="flex items-center gap-2 px-4 py-2 bg-white border border-slate-300 text-slate-700 font-semibold rounded-md hover:bg-slate-100">
                                <CameraIcon className="w-5 h-5" />
                                <span>تغيير الصورة</span>
                            </button>
                        </div>
                        {/* Fields section */}
                        <div className="md:col-span-2 grid grid-cols-1 md:grid-cols-2 gap-4">
                            <div>
                                <label className="block text-sm font-medium text-slate-700">الرمز *</label>
                                <input type="number" name="code" value={formData.code || ''} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" required />
                            </div>
                            <div>
                                <label className="block text-sm font-medium text-slate-700">القسم *</label>
                                <input type="text" name="class" value={formData.class} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" required />
                            </div>
                            <div>
                                <label className="block text-sm font-medium text-slate-700">النسب *</label>
                                <input type="text" name="lastName" value={formData.lastName} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" required />
                            </div>
                            <div>
                                <label className="block text-sm font-medium text-slate-700">الإسم *</label>
                                <input type="text" name="firstName" value={formData.firstName} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" required />
                            </div>
                            <div>
                                <label className="block text-sm font-medium text-slate-700">الجنس</label>
                                <select name="gender" value={formData.gender} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md">
                                    <option value="ذكر">ذكر</option>
                                    <option value="أنثى">أنثى</option>
                                </select>
                            </div>
                            <div>
                                <label className="block text-sm font-medium text-slate-700">تاريخ الإزدياد</label>
                                <input type="date" name="dob" value={formData.dob} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                            </div>
                            <div>
                                <label className="block text-sm font-medium text-slate-700">مكان الإزدياد</label>
                                <input type="text" name="pob" value={formData.pob} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                            </div>
                            <div>
                                <label className="block text-sm font-medium text-slate-700">الهاتف</label>
                                <input type="tel" name="phone" value={formData.phone} onChange={handleChange} className="mt-1 block w-full p-2 border border-slate-300 rounded-md" />
                            </div>
                        </div>
                    </div>

                    <div className="pt-6 border-t mt-6 flex justify-end gap-3">
                        <button type="button" onClick={onCancel} className="px-5 py-2 bg-white border border-slate-300 text-slate-700 font-semibold rounded-md hover:bg-slate-100">
                            إلغاء
                        </button>
                        <button type="submit" className="px-5 py-2 bg-sky-600 text-white font-bold rounded-md hover:bg-sky-700">
                            حفظ التعديلات
                        </button>
                    </div>
                </form>
            </div>
        </Modal>
    );
};

// --- QR CODE MODAL ---
interface QrCodeModalProps {
    student: Student;
    onClose: () => void;
}
const QrCodeModal: FC<QrCodeModalProps> = ({ student, onClose }) => {
    const qrCodeRef = useRef<HTMLDivElement>(null);

    useEffect(() => {
        if (qrCodeRef.current) {
            qrCodeRef.current.innerHTML = '';
            new QRCode(qrCodeRef.current, {
                text: JSON.stringify({ id: student.id, code: student.code }),
                width: 256,
                height: 256,
                colorDark : "#000000",
                colorLight : "#ffffff",
                correctLevel : QRCode.CorrectLevel.H
            });
        }
    }, [student]);

    return (
        <Modal onClose={onClose} title={`QR Code للتلميذ(ة): ${student.firstName} ${student.lastName}`}>
            <div className="p-6 flex flex-col items-center justify-center">
                <div ref={qrCodeRef} className="p-4 bg-white border"></div>
                <p className="mt-4 text-center text-sm text-slate-600">امسح هذا الرمز للتعرف السريع على التلميذ(ة).</p>
            </div>
        </Modal>
    );
};


// --- IMAGE VIEWER MODAL ---
interface ImageViewerModalProps {
    imageUrl: string;
    onClose: () => void;
}
const ImageViewerModal: FC<ImageViewerModalProps> = ({ imageUrl, onClose }) => {
    return (
        <Modal onClose={onClose} title="عرض التقرير" maxWidth="max-w-4xl">
            <div className="p-4 bg-slate-200 flex justify-center items-center">
                <img src={imageUrl} alt="Scanned Report" className="max-w-full max-h-[80vh] object-contain" />
            </div>
        </Modal>
    );
};

// --- MAIN APP COMPONENT ---
const App: FC = () => {
    const [students, setStudents] = useState<Student[]>([]);
    const [attendanceHistory, setAttendanceHistory] = useState<AttendanceRecord[]>([]);
    const [behaviorIncidents, setBehaviorIncidents] = useState<BehaviorIncident[]>([]);
    const [messageLog, setMessageLog] = useState<MessageRecord[]>([]);
    const [reportSignatures, setReportSignatures] = useState<ReportSignatureRecord[]>([]);
    const [reportHistory, setReportHistory] = useState<ReportHistoryItem[]>([]);
    const [institutionInfo, setInstitutionInfo] = useState<InstitutionInfo>({ name: '', logoUrl: '', phone: '' });
    
    const [activeTab, setActiveTab] = useState('لوحة القيادة');
    const [notifications, setNotifications] = useState<Notification[]>([]);
    const [isLoading, setIsLoading] = useState(true);

    const [selectedStudentForDetails, setSelectedStudentForDetails] = useState<Student | null>(null);
    const [editingStudent, setEditingStudent] = useState<Student | null>(null);
    const [qrCodeStudent, setQrCodeStudent] = useState<Student | null>(null);
    const [reportViewUrl, setReportViewUrl] = useState<string | null>(null);

    const loadAllData = async () => {
        setIsLoading(true);
        try {
            const [s, a, b, w, i, sigs, rh] = await Promise.all([
                db.getStudents(),
                db.getAttendanceHistory(),
                db.getBehaviorIncidents(),
                db.getMessageLog(),
                db.getInstitutionInfo(),
                db.getReportSignatures(),
                db.getReportHistory()
            ]);
            setStudents(s);
            setAttendanceHistory(a);
            setBehaviorIncidents(b);
            setMessageLog(w);
            setInstitutionInfo(i);
            setReportSignatures(sigs);
            setReportHistory(rh);
        } catch (error) {
            console.error("Failed to load data:", error);
            addNotification('فشل في تحميل البيانات من قاعدة البيانات المحلية.', 'error');
        } finally {
            setIsLoading(false);
        }
    };

    useEffect(() => {
        loadAllData();
    }, []);

    const addNotification = (message: string, type: Notification['type']) => {
        const id = Date.now();
        setNotifications(prev => [...prev, { id, message, type }]);
    };

    const removeNotification = (id: number) => {
        setNotifications(prev => prev.filter(n => n.id !== id));
    };

    const handleAddStudent = async (data: NewStudentData, photoUrl: string) => {
        try {
            await db.addStudent(data, photoUrl);
            await loadAllData();
            addNotification('تمت إضافة التلميذ بنجاح.', 'success');
        } catch (error: any) {
            addNotification(`خطأ: ${error.message}`, 'error');
        }
    };

    const handleUpdateStudent = async (student: Student) => {
        try {
            await db.updateStudent(student);
            await loadAllData();
            setEditingStudent(null);
            addNotification('تم تحديث بيانات التلميذ بنجاح.', 'success');
        } catch (error) {
            addNotification('فشل تحديث بيانات التلميذ.', 'error');
        }
    };

    const handleDeleteStudent = async (studentId: number) => {
        if (window.confirm('هل أنت متأكد من حذف هذا التلميذ؟ سيتم حذف جميع سجلاته المرتبطة به.')) {
            try {
                await db.deleteStudent(studentId);
                await loadAllData();
                addNotification('تم حذف التلميذ بنجاح.', 'success');
            } catch (error) {
                addNotification('فشل حذف التلميذ.', 'error');
            }
        }
    };
    
    const handleImportStudents = async (file: File) => {
        try {
            const reader = new FileReader();
            reader.onload = async (e) => {
                const data = new Uint8Array(e.target!.result as ArrayBuffer);
                const workbook = XLSX.read(data, { type: 'array' });
                const sheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[sheetName];
                const json: any[] = XLSX.utils.sheet_to_json(worksheet);
                
                const newStudents: NewStudentData[] = json.map(row => ({
                    code: row['الرمز'] || row['code'],
                    lastName: row['النسب'] || row['lastName'],
                    firstName: row['الإسم'] || row['firstName'],
                    // FIX: Explicitly cast gender to the correct type. When `row` is `any`, TypeScript infers `string` which is too wide for the `NewStudentData` type.
                    gender: (row['الجنس'] === 'أنثى' ? 'أنثى' : 'ذكر') as 'ذكر' | 'أنثى',
                    dob: row['تاريخ الإزدياد'] || row['dob'] || '',
                    pob: row['مكان الإزدياد'] || row['pob'] || '',
                    class: row['القسم'] || row['class'],
                    phone: String(row['الهاتف'] || row['phone'] || ''),
                })).filter(s => s.code && s.lastName && s.firstName && s.class);

                if(newStudents.length > 0) {
                    const addedCount = await db.addStudents(newStudents);
                    await loadAllData();
                    addNotification(`تم استيراد ${addedCount} تلميذًا بنجاح. تم تخطي ${newStudents.length - addedCount} تلميذًا لأن الرمز موجود بالفعل.`, 'success');
                } else {
                    addNotification('لم يتم العثور على تلاميذ صالحين للاستيراد في الملف. تأكد من تطابق أسماء الأعمدة.', 'warning');
                }
            };
            reader.readAsArrayBuffer(file);
        } catch (error) {
            addNotification('حدث خطأ أثناء استيراد الملف.', 'error');
        }
    };

    const handleSaveAttendance = async (records: AttendanceRecord[]) => {
        try {
            await db.saveAttendance(records);
            await loadAllData();
            addNotification('تم حفظ بيانات الحضور بنجاح.', 'success');
        } catch (error) {
            addNotification('فشل حفظ بيانات الحضور.', 'error');
        }
    };

    const handleSaveMultipleIncidents = async (incidents: Omit<BehaviorIncident, 'id'>[]) => {
        try {
            await db.addMultipleBehaviorIncidents(incidents);
            await loadAllData();
            addNotification(`تم تسجيل ${incidents.length} مخالفة بنجاح.`, 'success');
        } catch(e) {
            addNotification('فشل تسجيل المخالفات.', 'error');
        }
    };
    
    const handleSendAbsenceNotifications = async (studentRecords: { student: Student; record: AttendanceRecord }[]) => {
        if (!institutionInfo.whatsappApiUrl || !institutionInfo.whatsappApiToken || !institutionInfo.whatsappFromNumber) {
            addNotification('الرجاء إعداد معلومات WhatsApp API في الإعدادات أولاً.', 'error');
            return;
        }

        const logsToAdd: Omit<MessageRecord, 'id' | 'status'>[] = [];
        let successCount = 0;

        for (const { student, record } of studentRecords) {
            const to = formatPhoneNumber(student.phone);
            if (!to) {
                addNotification(`رقم هاتف التلميذ ${student.firstName} ${student.lastName} غير صالح.`, 'warning');
                continue;
            }

            const message = `إشعار من ${institutionInfo.name}:\n\nنخبركم أن ابنكم/ابنتكم ${student.firstName} ${student.lastName} من قسم ${student.class}، قد تغيب(ت) اليوم ${record.date} لمدة ${record.hours} ساعات. المرجو الاتصال بالإدارة للمزيد من المعلومات.`;

            const body = new URLSearchParams();
            const channel = record.notificationMethod as 'WhatsApp' | 'SMS';
            const toAddress = channel === 'WhatsApp' ? `whatsapp:${to}` : to;
            let fromAddress = institutionInfo.whatsappFromNumber;
            if (channel === 'SMS' && fromAddress.startsWith('whatsapp:')) {
                fromAddress = fromAddress.replace('whatsapp:', '');
            }

            body.append('To', toAddress);
            body.append('From', fromAddress);
            body.append('Body', message);

            try {
                const response = await fetch(institutionInfo.whatsappApiUrl, {
                    method: 'POST',
                    headers: {
                        'Authorization': 'Basic ' + btoa(institutionInfo.whatsappApiUrl.split('/Accounts/')[1].split('/')[0] + ':' + institutionInfo.whatsappApiToken),
                        'Content-Type': 'application/x-www-form-urlencoded'
                    },
                    body: body.toString()
                });

                if (response.ok) {
                    logsToAdd.push({
                        studentId: student.id,
                        studentName: `${student.lastName} ${student.firstName}`,
                        date: new Date().toISOString(),
                        message,
                        channel,
                    });
                    successCount++;
                } else {
                    const errorData = await response.json();
                    addNotification(`فشل إرسال رسالة إلى ${student.firstName}: ${errorData.message}`, 'error');
                }
            } catch (error) {
                console.error("Messaging API error:", error);
                addNotification(`فشل الاتصال بـ API لإرسال رسالة إلى ${student.firstName}.`, 'error');
            }
        }
        
        if (logsToAdd.length > 0) {
            await db.addMessageLogs(logsToAdd);
            await loadAllData();
        }

        if(successCount > 0) {
            addNotification(`تم إرسال ${successCount} إشعارًا بنجاح.`, 'success');
        }
    };

    const handleReportGenerated = async (studentId: number) => {
        try {
            await db.addReportHistoryItem(studentId);
            setReportHistory(await db.getReportHistory());
        } catch (error) {
            console.error('Failed to log report generation:', error);
        }
    };

    const handleReportSigned = async (studentId: number) => {
        try {
            await db.addReportSignature(studentId);
            setReportSignatures(await db.getReportSignatures());
            addNotification('تم تسجيل توقيع التقرير بنجاح.', 'success');
        } catch (error) {
            console.error('Failed to log report signature:', error);
            addNotification('فشل تسجيل توقيع التقرير.', 'error');
        }
    };
    
    const handleSaveSettings = async (info: InstitutionInfo) => {
        try {
            await db.saveInstitutionInfo(info);
            setInstitutionInfo(info);
            addNotification('تم حفظ الإعدادات بنجاح.', 'success');
        } catch(e) {
            addNotification('فشل حفظ الإعدادات.', 'error');
        }
    };
    
    const handleExportData = async () => {
        try {
            const jsonString = await db.exportDatabase();
            const blob = new Blob([jsonString], { type: 'application/json' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = `backup-${new Date().toISOString().split('T')[0]}.json`;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
            addNotification('تم تصدير النسخة الاحتياطية بنجاح.', 'success');
        } catch (error) {
            addNotification('فشل تصدير البيانات.', 'error');
        }
    };

    const handleImportData = async (file: File) => {
         if (window.confirm('هل أنت متأكد من استيراد هذه النسخة الاحتياطية؟ سيتم استبدال جميع البيانات الحالية.')) {
            try {
                const text = await file.text();
                await db.importDatabase(text);
                await loadAllData();
                addNotification('تم استيراد النسخة الاحتياطية بنجاح.', 'success');
            } catch (error: any) {
                addNotification(`فشل استيراد البيانات: ${error.message}`, 'error');
            }
        }
    };

    const handleResetData = async () => {
        try {
            await db.resetDatabase();
            await loadAllData();
            addNotification('تمت إعادة تعيين قاعدة البيانات بنجاح.', 'success');
        } catch (error) {
            addNotification('فشل إعادة تعيين قاعدة البيانات.', 'error');
        }
    };

    const renderContent = () => {
        if (isLoading) {
            return <div className="text-center p-10">جاري تحميل البيانات...</div>;
        }
        
        switch (activeTab) {
            case 'لوحة القيادة':
                return <DashboardView
                    students={students}
                    attendanceHistory={attendanceHistory}
                    behaviorIncidents={behaviorIncidents}
                />;
            case 'إدارة التلاميذ':
                return <StudentsView 
                            students={students}
                            onSelectStudent={setSelectedStudentForDetails}
                            onImportStudents={handleImportStudents}
                            onEditStudent={setEditingStudent}
                            onDeleteStudent={handleDeleteStudent}
                            onAddStudent={handleAddStudent}
                            onShowQrCode={setQrCodeStudent}
                        />;
            case 'ضبط الغياب':
                return <AttendanceView 
                            students={students}
                            attendanceHistory={attendanceHistory}
                            onSaveAttendance={handleSaveAttendance}
                            onSendAbsenceNotifications={handleSendAbsenceNotifications}
                        />;
            case 'إدارة السلوك':
                return <BehaviorView 
                            students={students}
                            behaviorIncidents={behaviorIncidents}
                            onSaveIncident={() => Promise.resolve()} // Not used, batch save is used
                            onSaveMultipleIncidents={handleSaveMultipleIncidents}
                            onSendNotification={() => {}} // TODO
                            onViewReport={setReportViewUrl}
                        />;
            case 'سجل الرسائل النصية':
                return <MessageLogView log={messageLog} students={students} />;
            case 'تقارير أولياء الأمور':
                return <ParentReportView 
                            students={students}
                            attendanceHistory={attendanceHistory}
                            behaviorIncidents={behaviorIncidents}
                            institutionInfo={institutionInfo}
                            onReportGenerated={handleReportGenerated}
                            onReportSigned={handleReportSigned}
                        />;
            case 'التقارير':
                return <ReportsView 
                            students={students}
                            attendanceHistory={attendanceHistory}
                            behaviorIncidents={behaviorIncidents}
                            reportHistory={reportHistory}
                            reportSignatures={reportSignatures}
                        />;
            case 'الإعدادات':
                return <SettingsView 
                            institutionInfo={institutionInfo}
                            onSave={handleSaveSettings}
                            onExport={handleExportData}
                            onImport={handleImportData}
                            onReset={handleResetData}
                        />;
            default:
                return null;
        }
    };

    return (
        <div className="bg-slate-50 min-h-screen">
            <Header institutionName={institutionInfo.name} institutionLogoUrl={institutionInfo.logoUrl} />
            <main className="container mx-auto p-4">
                <TopNavBar activeTab={activeTab} setActiveTab={setActiveTab} />
                {renderContent()}
            </main>
            
            {/* --- Modals --- */}
            {selectedStudentForDetails && (
                <StudentDetailModal 
                    student={selectedStudentForDetails}
                    attendance={attendanceHistory.filter(a => a.studentId === selectedStudentForDetails.id)}
                    behavior={behaviorIncidents.filter(b => b.studentId === selectedStudentForDetails.id)}
                    signatures={reportSignatures.filter(s => s.studentId === selectedStudentForDetails.id)}
                    onClose={() => setSelectedStudentForDetails(null)}
                    onViewReport={setReportViewUrl}
                />
            )}

            {editingStudent && (
                <EditStudentModal 
                    student={editingStudent}
                    onSave={handleUpdateStudent}
                    onCancel={() => setEditingStudent(null)}
                />
            )}
            
            {qrCodeStudent && (
                <QrCodeModal 
                    student={qrCodeStudent} 
                    onClose={() => setQrCodeStudent(null)}
                />
            )}

            {reportViewUrl && (
                <ImageViewerModal
                    imageUrl={reportViewUrl}
                    onClose={() => setReportViewUrl(null)}
                />
            )}

            <NotificationContainer notifications={notifications} onClose={removeNotification} />
        </div>
    );
};

export default App;