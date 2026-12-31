import type { DocumentViewErrorCode } from './document'
import type { UploadErrorCode } from './file'

export type Locale = 'ar' | 'en'
export type Theme = 'light' | 'dark'
export type MessageState = 'processing' | 'error'

export interface UiCopy {
  appName: string
  settings: string
  language: string
  appearance: string
  arabic: string
  english: string
  lightMode: string
  darkMode: string
  dragInstruction: string
  chooseFile: string
  urlInputLabel: string
  urlPlaceholder: string
  loadFromUrl: string
  replaceFile: string
  clearFile: string
  documentLayout: string
  resizePanels: string
  fileSizeLabel: string
  fileReady: string
  stackedLayout: string
  splitLayout: string
  supportedFormat: string
  maximumSize: string
  emptyHeading: string
  emptyDescription: string
  validatingStatus: string
  readingStatus: string
  downloadingStatus: string
  documentConverting: string
  loadingDetail: string
  fileErrorTitle: string
  fileErrors: Record<UploadErrorCode, string>
  documentErrorTitle: string
  documentConversionWarning: string
  trackChangesWarning: string
  documentErrors: Record<DocumentViewErrorCode, string>
}

export const uiCopy: Record<Locale, UiCopy> = {
  ar: {
    appName: 'Arabic Word Viewer',
    settings: 'الإعدادات',
    language: 'اللغة',
    appearance: 'المظهر',
    arabic: 'العربية',
    english: 'English',
    lightMode: 'الوضع الفاتح',
    darkMode: 'الوضع الداكن',
    dragInstruction: 'اسحب ملف Word وأفلته هنا',
    chooseFile: 'أو اختر ملفاً من جهازك',
    urlInputLabel: 'رابط المستند',
    urlPlaceholder: 'https://example.com/document.docx',
    loadFromUrl: 'فتح من رابط',
    replaceFile: 'استبدال الملف',
    clearFile: 'إزالة الملف',
    documentLayout: 'طريقة عرض المستند',
    resizePanels: 'تغيير عرض لوحتي المستند والرفع',
    fileSizeLabel: 'الحجم',
    fileReady: 'تمت قراءة الملف بنجاح.',
    stackedLayout: 'عرض عمودي',
    splitLayout: 'عرض جانبي',
    supportedFormat: 'DOCX',
    maximumSize: 'الحد الأقصى: {maxSize}',
    emptyHeading: 'سيظهر مستندك هنا',
    emptyDescription: 'ارفع ملف Word لعرض محتواه وتنسيقه.',
    validatingStatus: 'جارٍ التحقق من الملف',
    readingStatus: 'جارٍ قراءة الملف',
    downloadingStatus: 'جارٍ تنزيل المستند',
    documentConverting: 'جارٍ تجهيز المستند للعرض',
    loadingDetail: 'يرجى الانتظار قليلاً.',
    fileErrorTitle: 'تعذر فتح الملف',
    fileErrors: {
      'unsupported-extension': 'نوع الملف غير مدعوم. اختر مستند Word بصيغة DOCX.',
      'too-large': 'يتجاوز حجم الملف الحد الأقصى وهو {maxSize}.',
      'empty-file': 'الملف فارغ. اختر مستنداً يحتوي على محتوى.',
      'invalid-signature': 'الملف المحدد ليس مستند DOCX صالحاً.',
      'read-failure': 'تعذرت قراءة الملف. حاول مرة أخرى.',
      unexpected: 'حدث خطأ غير متوقع أثناء فتح الملف.',
      'invalid-url': 'رابط المستند غير صالح. أدخل رابطاً بصيغة HTTP أو HTTPS.',
      'unsupported-protocol': 'بروتوكول الرابط غير مدعوم. استخدم روابط HTTP أو HTTPS فقط.',
      'blocked-host': 'لا يمكن فتح مستند من عنوان محلي أو تابع لشبكة خاصة.',
      'unsafe-redirect': 'تعذر إكمال التنزيل لأن الرابط يعيد التوجيه إلى وجهة غير آمنة.',
      'redirect-blocked': 'تم حظر إعادة التوجيه لأسباب أمنية.',
      'too-many-redirects': 'تعذر إكمال التنزيل بسبب إعادة توجيه متكررة أو كثيرة.',
      'download-failed': 'تعذر تنزيل المستند من الرابط. تحقق من الاتصال أو الرابط.',
      'http-error': 'تعذر الوصول إلى المستند. استجاب الخادم بخطأ.',
    },
    documentErrorTitle: 'تعذر عرض المستند',
    documentConversionWarning: 'تم عرض المحتوى المتاح، وقد حُذفت بعض تفاصيل المستند أو الجداول غير المدعومة.',
    trackChangesWarning: 'يتضمن المستند تعديلات متتبعة، وقد لا يظهر بعض محتوى المراجعات غير المدعومة بالكامل.',
    documentErrors: {
      'conversion-failed': 'تعذر تحويل المستند. تأكد من أن ملف DOCX غير تالف.',
      'empty-content': 'لا يحتوي المستند على محتوى قابل للعرض.',
      unexpected: 'حدث خطأ غير متوقع أثناء عرض المستند.',
    },
  },
  en: {
    appName: 'Arabic Word Viewer',
    settings: 'Settings',
    language: 'Language',
    appearance: 'Appearance',
    arabic: 'العربية',
    english: 'English',
    lightMode: 'Light Mode',
    darkMode: 'Dark Mode',
    dragInstruction: 'Drag and drop a Word document here',
    chooseFile: 'or choose a file',
    urlInputLabel: 'Document URL',
    urlPlaceholder: 'https://example.com/document.docx',
    loadFromUrl: 'Load from URL',
    replaceFile: 'Replace file',
    clearFile: 'Remove file',
    documentLayout: 'Document Layout',
    resizePanels: 'Resize document and upload panels',
    fileSizeLabel: 'Size',
    fileReady: 'File read successfully.',
    stackedLayout: 'Stacked Layout',
    splitLayout: 'Split View',
    supportedFormat: 'DOCX',
    maximumSize: 'Maximum size: {maxSize}',
    emptyHeading: 'Your document will appear here',
    emptyDescription: 'Upload a Word document to view its contents and formatting.',
    validatingStatus: 'Validating file',
    readingStatus: 'Reading file',
    downloadingStatus: 'Downloading document',
    documentConverting: 'Preparing document for viewing',
    loadingDetail: 'Please wait a moment.',
    fileErrorTitle: 'Could not open the file',
    fileErrors: {
      'unsupported-extension': 'Unsupported file type. Choose a Word document in DOCX format.',
      'too-large': 'The file exceeds the maximum size of {maxSize}.',
      'empty-file': 'The file is empty. Choose a document with content.',
      'invalid-signature': 'The selected file is not a valid DOCX document.',
      'read-failure': 'Could not read the file. Please try again.',
      unexpected: 'An unexpected error occurred while opening the file.',
      'invalid-url': 'The document URL is invalid. Enter an HTTP or HTTPS URL.',
      'unsupported-protocol': 'The URL protocol is not supported. Use HTTP or HTTPS only.',
      'blocked-host': 'Documents from local or private network addresses are not allowed.',
      'unsafe-redirect': 'The download could not continue because the URL redirects to an unsafe destination.',
      'redirect-blocked': 'The redirect was blocked for security reasons.',
      'too-many-redirects': 'The download could not complete due to repeated or excessive redirects.',
      'download-failed': 'Could not download the document from the URL. Check the connection or URL.',
      'http-error': 'Could not access the document. The server returned an error response.',
    },
    documentErrorTitle: 'Could not display the document',
    documentConversionWarning: 'Available content is shown; some unsupported document or table details were omitted.',
    trackChangesWarning: 'This document contains tracked changes; some unsupported revision content may not be fully shown.',
    documentErrors: {
      'conversion-failed': 'Could not convert the document. The DOCX file may be corrupted.',
      'empty-content': 'The document does not contain any displayable content.',
      unexpected: 'An unexpected error occurred while displaying the document.',
    },
  },
}
