
import { GoogleGenAI } from "@google/genai";
import type { Student, AttendanceRecord, BehaviorIncident } from '../types';

if (!process.env.API_KEY) {
    console.warn("API_KEY environment variable is not set. AI features will not work.");
}

const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });

export async function analyzeStudentData(
    student: Student, 
    attendanceRecords: AttendanceRecord[], 
    behaviorIncidents: BehaviorIncident[]
): Promise<string> {
    
    if (!process.env.API_KEY) {
        return Promise.resolve("ميزة التحليل بالذكاء الاصطناعي معطلة. يرجى إعداد مفتاح API الخاص بك.");
    }
    
    const attendanceText = attendanceRecords.length > 0 
        ? attendanceRecords.map(r => `- ${r.date}: ${r.status}`).join('\n')
        : "لا يوجد سجلات حضور.";

    const behaviorText = behaviorIncidents.length > 0
        ? behaviorIncidents.map(i => `- ${i.date}: ${i.incident} (الإجراء المتخذ: ${i.actionTaken})`).join('\n')
        : "لا يوجد سجلات سلوك.";

    const prompt = `
أنت مساعد متخصص في تحليل بيانات الطلاب للأساتذة في المغرب. قمت بتزويدك ببيانات طالب، بما في ذلك سجل الحضور وسجل السلوك. قم بتحليل هذه البيانات وقدم ملخصًا شاملاً.

يجب أن يتضمن الملخص:
1.  نظرة عامة على نمط حضور الطالب (على سبيل المثال: منتظم، متغيب بشكل متكرر، متأخر بشكل متكرر).
2.  ملخص للقضايا السلوكية الرئيسية المسجلة.
3.  تحديد أي ارتباطات بين الحضور والسلوك (إن وجدت).
4.  تقديم توصيات واضحة وعملية للأساتذة أو الإدارة لدعم الطالب وتحسين وضعه.

بيانات الطالب:
الاسم: ${student.firstName} ${student.lastName}
الصف: ${student.class}
رقم الطالب: ${student.code}

سجل الحضور:
${attendanceText}

سجل السلوك:
${behaviorText}

يرجى تقديم التحليل باللغة العربية بتنسيق Markdown واضح ومنظم.
`;

    try {
        const response = await ai.models.generateContent({
            model: 'gemini-2.5-flash',
            contents: prompt,
        });
        return response.text;
    } catch (error) {
        console.error("Error calling Gemini API:", error);
        return "حدث خطأ أثناء الاتصال بخدمة الذكاء الاصطناعي. يرجى المحاولة مرة أخرى لاحقًا.";
    }
}


export async function generateParentReportAnalysis(
    student: Student, 
    attendanceRecords: AttendanceRecord[], 
    behaviorIncidents: BehaviorIncident[]
): Promise<string> {
    
    if (!process.env.API_KEY) {
        return Promise.resolve("ميزة التحليل بالذكاء الاصطناعي معطلة.");
    }
    
    const attendanceText = attendanceRecords.length > 0 
        ? attendanceRecords.filter(r => r.status === 'متغيب').map(r => `- ${r.date}: متغيب ${r.isJustified ? `(مبرر: ${r.reason})` : '(غير مبرر)'}`).join('\n')
        : "لا يوجد غيابات مسجلة في هذه الفترة.";

    const behaviorText = behaviorIncidents.length > 0
        ? behaviorIncidents.map(i => `- ${i.date}: ${i.incident} (الإجراء: ${i.actionTaken})`).join('\n')
        : "لا يوجد سلوكيات مسجلة في هذه الفترة.";

    const prompt = `
أنت مساعد تربوي متخصص في كتابة تقارير لأولياء الأمور في المغرب. بناءً على بيانات الحضور والسلوك التالية للتلميذ(ة)، قم بصياغة تقرير موجز وواضح.

يجب أن يكون التقرير:
1. مكتوبًا بلغة بسيطة ومحترمة وموجهة لولي الأمر.
2. يبدأ بملخص عام عن أداء التلميذ(ة) خلال الفترة المحددة.
3. يوضح أي ملاحظات إيجابية أو سلبية بخصوص الحضور والسلوك.
4. يقدم نصائح بسيطة وعملية لولي الأمر لمساعدة ابنه/ابنته على التحسن.
5. يتجنب المصطلحات التربوية المعقدة.

بيانات التلميذ(ة):
الاسم: ${student.firstName} ${student.lastName}
القسم: ${student.class}

سجل الحضور في الفترة المحددة:
${attendanceText}

سجل السلوك في الفترة المحددة:
${behaviorText}

يرجى تقديم التحليل باللغة العربية بتنسيق Markdown.
`;

    try {
        const response = await ai.models.generateContent({
            model: 'gemini-2.5-flash',
            contents: prompt,
        });
        return response.text;
    } catch (error) {
        console.error("Error calling Gemini API for parent report:", error);
        return "حدث خطأ أثناء إنشاء التحليل. يرجى المحاولة مرة أخرى.";
    }
}

export async function generateDashboardAnalysis(
    dailyAbsences: (AttendanceRecord & { student: Student })[],
    dailyIncidents: (BehaviorIncident & { student: Student })[]
): Promise<string> {
    if (!process.env.API_KEY) {
        return Promise.resolve("ميزة التحليل بالذكاء الاصطناعي معطلة.");
    }

    const absenceText = dailyAbsences.length > 0
        ? dailyAbsences.map(r => `- التلميذ(ة) ${r.student.firstName} ${r.student.lastName} (القسم: ${r.student.class}): متغيب لمدة ${r.hours} ساعات.`).join('\n')
        : "لا يوجد غيابات مسجلة اليوم.";

    const incidentText = dailyIncidents.length > 0
        ? dailyIncidents.map(i => `- التلميذ(ة) ${i.student.firstName} ${i.student.lastName} (القسم: ${i.student.class}): ${i.incident} (الإجراء: ${i.actionTaken}).`).join('\n')
        : "لا توجد مخالفات مسجلة اليوم.";

    const prompt = `
أنت مساعد ذكي لمدير مؤسسة تعليمية في المغرب. مهمتك هي تحليل البيانات اليومية للغيابات والمخالفات وتقديم ملخص تحليلي للمدير لمساعدته على اتخاذ قرارات مستنيرة.

البيانات اليومية هي كالتالي:

**ملخص الغيابات:**
${absenceText}

**ملخص المخالفات السلوكية:**
${incidentText}

**المطلوب:**
بناءً على البيانات أعلاه، قم بتقديم تحليل احترافي وموجز باللغة العربية. يجب أن يتضمن التحليل النقاط التالية:
1.  **نظرة عامة:** ملخص سريع لأبرز الأحداث اليوم. هل كان يوماً هادئاً أم مليئاً بالأحداث؟
2.  **تحديد الأنماط:** هل هناك قسم معين يبرز بكثرة الغيابات أو المخالفات؟ هل هناك تلاميذ تكررت أسماؤهم في السجلات؟
3.  **حالات تستدعي الانتباه:** أشر إلى أي مخالفات خطيرة (مثل العنف) أو حالات غياب متعددة لنفس التلميذ تستوجب تدخلاً فورياً.
4.  **توصيات مقترحة:** قدم توصيات عملية للمدير، مثل (التحدث مع أستاذ قسم معين، استدعاء ولي أمر تلميذ، مراجعة حالة قسم معين).

يجب أن يكون التحليل على شكل نقاط واضحة باستخدام تنسيق Markdown.
`;

    try {
        const response = await ai.models.generateContent({
            model: 'gemini-2.5-flash',
            contents: prompt,
        });
        return response.text;
    } catch (error) {
        console.error("Error calling Gemini API for dashboard analysis:", error);
        return "حدث خطأ أثناء إنشاء التحليل. يرجى المحاولة مرة أخرى.";
    }
}
