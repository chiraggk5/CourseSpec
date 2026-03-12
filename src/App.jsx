import React, { useState, useEffect, useMemo, useCallback } from 'react';
import './App.css';
//import msruasLogo from './assets/msruas_logo.png';
import logo from './assets/logo1.png';
import msruasLogo from './assets/ramaiah-university-of-applied-science-logo.png';

// ==========================================
// 1. MICROSOFT 365 CONFIGURATION
// ==========================================
const MSAL_CONFIG = {
  auth: {
    clientId: "c4e24997-2d1d-468d-a975-548ca8019c56",
    authority: "https://login.microsoftonline.com/common",
    redirectUri: window.location.origin,
  },
  cache: { cacheLocation: "sessionStorage", storeAuthStateInCookie: false }
};
// Mail.Send added for Outlook integration
const LOGIN_REQUEST = { scopes: ["User.Read", "Files.ReadWrite", "Mail.Send"] };
let msalInstance = null;

const HOD_EMAILS = ["23etcs002030@msruas.ac.in", "chiraggk8@gmail.com","giridhar066@outlook.com"];
const determineUserRole = (account) => {
  if (!account?.username) return 'FACULTY';
  return HOD_EMAILS.map(e => e.toLowerCase()).includes(account.username.toLowerCase()) ? 'HOD' : 'FACULTY';
};

// ==========================================
// 2. BTECH BATCH & SEMESTER HELPERS
// ==========================================

// Generate BTech batch options (4-year programs): e.g. "BTech_2021-2025"
const generateBTechBatches = () => {
  const batches = [];
  const currentYear = new Date().getFullYear();
  // Generate batches from 2013 intake up to current year intake
  for (let startYear = currentYear; startYear >= 2013; startYear--) {
    const endYear = startYear + 4;
    batches.push(`BTech_${startYear}-${endYear}`);
  }
  return batches;
};
const BTECH_BATCHES = generateBTechBatches();

// For display: "BTech 2021–2025 (Year 1)" etc.
const getBatchDisplayLabel = (batch) => {
  if (!batch) return batch;
  // e.g. "BTech_2021-2025" → "BTech 2021–2025"
  return batch.replace('BTech_', 'BTech ').replace('-', '–');
};

// Derive which academic year within the program a semester belongs to
// Sem 1-2 → Year 1, Sem 3-4 → Year 2, Sem 5-6 → Year 3, Sem 7-8 → Year 4
const getSemesterYear = (sem) => Math.ceil(parseInt(sem) / 2);

// Given a batch like "BTech_2021-2025" and a semester, compute the calendar academic year
// e.g. batch 2021-2025, sem 3 → Year 2 → "2022-23"
const getCalendarYearForSemester = (batch, sem) => {
  if (!batch || !sem) return '';
  const match = batch.match(/BTech_(\d{4})-(\d{4})/);
  if (!match) return '';
  const startYear = parseInt(match[1]);
  const yearInProgram = getSemesterYear(sem); // 1-4
  const calStart = startYear + yearInProgram - 1;
  return `${calStart}-${String(calStart + 1).slice(2)}`;
};

const getCurrentBatch = () => {
  const y = new Date().getFullYear();
  // Default to the most recent intake whose Year 1 has already started
  return `BTech_${y}-${y + 4}`;
};

const SEMESTERS = ['1', '2', '3', '4', '5', '6', '7', '8'];
const SEMESTER_LABELS = {
  '1': 'Sem I (Year 1)',   '2': 'Sem II (Year 1)',
  '3': 'Sem III (Year 2)', '4': 'Sem IV (Year 2)',
  '5': 'Sem V (Year 3)',   '6': 'Sem VI (Year 3)',
  '7': 'Sem VII (Year 4)', '8': 'Sem VIII (Year 4)'
};
const SEMESTER_LABELS_SHORT = { '1': 'Sem I', '2': 'Sem II', '3': 'Sem III', '4': 'Sem IV', '5': 'Sem V', '6': 'Sem VI', '7': 'Sem VII', '8': 'Sem VIII' };

// Group semesters by program year for UI display
const SEMESTER_YEAR_GROUPS = [
  { year: 1, label: 'Year 1', semesters: ['1', '2'] },
  { year: 2, label: 'Year 2', semesters: ['3', '4'] },
  { year: 3, label: 'Year 3', semesters: ['5', '6'] },
  { year: 4, label: 'Year 4', semesters: ['7', '8'] },
];

// ==========================================
// 3. SVG ICON LIBRARY
// ==========================================
const icons = {
  fileText: ["M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z", "M14 2v6h6", "M16 13H8", "M16 17H8", "M10 9H8"],
  settings: ["M12 20h9", "M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"],
  bookOpen: ["M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z", "M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"],
  target: ["M22 12h-4", "M6 12H2", "M12 2v4", "M12 18v4", "M4.93 4.93l2.83 2.83", "M16.24 16.24l2.83 2.83", "M19.07 4.93l-2.83 2.83", "M7.76 16.24l-2.83 2.83"],
  checkCircle: ["M22 11.08V12a10 10 0 1 1-5.93-9.14", "M22 4 12 14.01l-3-3"],
  plus: ["M12 5v14", "M5 12h14"],
  trash: ["M3 6h18", "M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6", "M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"],
  list: ["M8 6h13", "M8 12h13", "M8 18h13", "M3 6h.01", "M3 12h.01", "M3 18h.01"],
  activity: "M22 12h-4l-3 9L9 3l-3 9H2",
  grid: ["M3 3h7v7H3z", "M14 3h7v7h-7z", "M14 14h7v7h-7z", "M3 14h7v7H3z"],
  download: ["M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4", "M7 10l5 5 5-5", "M12 15V3"],
  logout: ["M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4", "M16 17l5-5-5-5", "M21 12H9"],
  eye: ["M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z", "M12 9a3 3 0 1 0 0 6 3 3 0 0 0 0-6z"],
  edit: ["M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7", "M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"],
  arrowLeft: ["M19 12H5", "M12 19l-7-7 7-7"],
  cloud: "M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9Z",
  message: "M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z",
  search: ["M11 17.25a6.25 6.25 0 1 1 0-12.5 6.25 6.25 0 0 1 0 12.5z", "M16 16l3.5 3.5"],
  chevronDown: "M6 9l6 6 6-6",
  chevronRight: "M9 18l6-6-6-6",
  calendar: ["M8 2v4", "M16 2v4", "M3 10h18", "M3 6a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V6z"],
  user: ["M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2", "M12 11a4 4 0 1 0 0-8 4 4 0 0 0 0 8z"],
  clock: ["M12 22c5.523 0 10-4.477 10-10S17.523 2 12 2 2 6.477 2 12s4.477 10 10 10z", "M12 6v6l4 2"],
  tag: ["M20.59 13.41l-7.17 7.17a2 2 0 0 1-2.83 0L2 12V2h10l8.59 8.59a2 2 0 0 1 0 2.82z", "M7 7h.01"],
  mail: ["M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z", "M22 6l-10 7L2 6"],
  paperclip: "M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48",
  send: ["M22 2L11 13", "M22 2L15 22 11 13 2 9l20-7z"],
  x: ["M18 6L6 18", "M6 6l12 12"],
  folder: ["M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"],
  info: ["M12 22c5.523 0 10-4.477 10-10S17.523 2 12 2 2 6.477 2 12s4.477 10 10 10z", "M12 8h.01", "M11 12h1v4h1"],
};

const Ic = React.memo(({ name, size = 16, className = '' }) => {
  const d = icons[name];
  if (!d) return null;
  if (Array.isArray(d)) return (
    <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round" className={className}>
      {d.map((p, i) => <path key={i} d={p} />)}
    </svg>
  );
  return (
    <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round" className={className}>
      <path d={d} />
    </svg>
  );
});

const IconMicrosoft = ({ size = 24 }) => (
  <svg width={size} height={size} viewBox="0 0 24 24">
    <rect x="1" y="1" width="10" height="10" fill="#F25022"/>
    <rect x="13" y="1" width="10" height="10" fill="#7FBA00"/>
    <rect x="1" y="13" width="10" height="10" fill="#00A4EF"/>
    <rect x="13" y="13" width="10" height="10" fill="#FFB900"/>
  </svg>
);

// ==========================================
// 4. CONSTANTS & EMPTY STATE
// ==========================================
const PO_COLS = ['PO1','PO2','PO3','PO4','PO5','PO6','PO7','PO8','PO9','PO10','PO11','PO12'];
const PSO_COLS = ['PSO1','PSO2','PSO3'];
const ACHIEVING_SKILLS = [
  { key: 'knowledge', label: '1. Knowledge' }, { key: 'understanding', label: '2. Understanding' },
  { key: 'criticalSkills', label: '3. Critical Skills' }, { key: 'analyticalSkills', label: '4. Analytical Skills' },
  { key: 'problemSolving', label: '5. Problem Solving Skills' }, { key: 'practicalSkills', label: '6. Practical Skills' },
  { key: 'groupWork', label: '7. Group Work' }, { key: 'selfLearning', label: '8. Self-Learning' },
  { key: 'writtenComm', label: '9. Written Communication Skills' }, { key: 'verbalComm', label: '10. Verbal Communication Skills' },
  { key: 'presentation', label: '11. Presentation Skills' }, { key: 'behavioral', label: '12. Behavioral Skills' },
  { key: 'infoManagement', label: '13. Information Management' }, { key: 'personalManagement', label: '14. Personal Management' },
  { key: 'leadership', label: '15. Leadership Skills' }
];

const STATUS_CONFIG = {
  'Draft':          { color: 'bg-slate-100 text-slate-600 border-slate-200', dot: 'bg-slate-400', bar: 'bg-slate-300', label: 'Draft' },
  'Submitted':      { color: 'bg-indigo-50 text-indigo-700 border-indigo-200', dot: 'bg-indigo-400', bar: 'bg-indigo-400', label: 'Submitted' },
  'Needs Revision': { color: 'bg-amber-50 text-amber-700 border-amber-200', dot: 'bg-amber-400', bar: 'bg-amber-400', label: 'Needs Revision' },
  'Approved':       { color: 'bg-emerald-50 text-emerald-700 border-emerald-200', dot: 'bg-emerald-500', bar: 'bg-emerald-500', label: 'Approved' }
};

const emptyFormState = {
  metadata: { originalAuthor: '', createdDate: '', lastModifiedBy: '', lastModifiedDate: '', batch: getCurrentBatch(), semester: '1' },
  basicInfo: { courseTitle: '', courseCode: '', courseType: '', department: '', faculty: '' },
  summary: '',
  credits: { numberOfCredits: '', creditStructure: '', totalHours: '', weeksInSemester: '', departmentResponsible: '', totalCourseMarks: '', passCriterion: '', attendanceRequirement: '' },
  outcomes: [{ id: 'co1', text: '' },{ id: 'co2', text: '' },{ id: 'co3', text: '' },{ id: 'co4', text: '' },{ id: 'co5', text: '' }],
  units: [{ id: 'u1', title: '', content: '' }],
  coPoMapping: {}, assessmentMapping: {}, achievingCos: {},
  teachingMethods: { faceToFace:'', demoVideos:'', demoModels:'', demoComputer:'', numeracySolving:'', pracCourseLab:'', pracCompLab:'', pracWorkshop:'', pracClinical:'', pracHospital:'', pracStudio:'', othersCaseStudy:'', othersGuest:'', othersIndustry:'', othersBrainstorming:'', othersGroup:'', othersInnovations:'', termTestsExams:'' },
  assessmentDetails: {
    para1: "The details of the components and subcomponents of course assessment are presented in the Programme Specifications document pertaining to the B. Tech. Programme. The procedure to determine the final course marks is also presented in the Programme Specifications document.",
    para2: "The evaluation questions are set to measure the attainment of the COs. In either component (CE or SEE) or subcomponent of CE (SC1, SC2, SC3 or SC4), COs are assessed as illustrated in the following Table.",
    para3: "The Course Leader assigned to the course, in consultation with the Head of the Department, shall provide the focus of course outcomes in each component assessed in the above template at the beginning of the semester.",
    para4: "Course reassessment policies are also presented in the Academic Regulations document."
  },
  resources: { essential: [], recommended: [], magazines: [], websites: [], electronic: [] },
  revisionComments: ''
};

// ==========================================
// 5. MICROSOFT GRAPH API SERVICES
// ==========================================
const getGraphToken = async () => {
  if (!msalInstance) throw new Error("MSAL not initialized");
  const account = msalInstance.getAllAccounts()[0];
  if (!account) throw new Error("No active account!");
  try {
    const r = await msalInstance.acquireTokenSilent({ ...LOGIN_REQUEST, account });
    return r.accessToken;
  } catch {
    const r = await msalInstance.acquireTokenPopup(LOGIN_REQUEST);
    return r.accessToken;
  }
};

// ==========================================
// 5a. OUTLOOK EMAIL SERVICE
// ==========================================
const OutlookService = {
  async sendMail({ token, to, cc, subject, bodyHtml, attachmentBlob, attachmentName }) {
    const message = {
      subject,
      body: { contentType: 'HTML', content: bodyHtml },
      toRecipients: to.filter(Boolean).map(addr => ({ emailAddress: { address: addr.trim() } })),
    };

    const validCc = (cc || []).filter(Boolean);
    if (validCc.length > 0) {
      message.ccRecipients = validCc.map(addr => ({ emailAddress: { address: addr.trim() } }));
    }

    if (attachmentBlob) {
      const base64 = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onloadend = () => {
          const base64data = reader.result.split(',')[1];
          resolve(base64data);
        };
        reader.onerror = reject;
        reader.readAsDataURL(attachmentBlob);
      });

      message.attachments = [{
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: attachmentName || 'CourseSpecification.docx',
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        contentBytes: base64
      }];
    }

    const res = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ message, saveToSentItems: true })
    });

    if (res.status === 202 || res.ok) return true;
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.error?.message || 'Failed to send email via Outlook.');
  }
};

// ==========================================
// 5b. MICROSOFT GRAPH FILE SERVICE (Nested Folders)
// ==========================================
const MSGraphService = {
  sharedFolderCache: null,

  async getTargetFolder(token) {
    if (this.sharedFolderCache) return this.sharedFolderCache;
    try {
      const r = await fetch("https://graph.microsoft.com/v1.0/me/drive/root:/Course_Specifications", { headers: { Authorization: `Bearer ${token}` } });
      if (r.ok) { const d = await r.json(); this.sharedFolderCache = { driveId: d.parentReference.driveId, folderId: d.id }; return this.sharedFolderCache; }
    } catch {/* Ignore and fallback to sharedWithMe search */}
    const r = await fetch("https://graph.microsoft.com/v1.0/me/drive/sharedWithMe", { headers: { Authorization: `Bearer ${token}` } });
    if (r.ok) {
      const d = await r.json();
      const sf = d.value.find(i => i.name === "Course_Specifications");
      if (sf?.remoteItem) { this.sharedFolderCache = { driveId: sf.remoteItem.parentReference.driveId, folderId: sf.remoteItem.id }; return this.sharedFolderCache; }
    }
    throw new Error("Folder 'Course_Specifications' not found. Ensure it has been shared with your account.");
  },

  async ensureFolder(token, driveId, parentId, folderName) {
    const checkRes = await fetch(
      `https://graph.microsoft.com/v1.0/drives/${driveId}/items/${parentId}:/${encodeURIComponent(folderName)}`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (checkRes.ok) { const d = await checkRes.json(); return d.id; }

    const createRes = await fetch(
      `https://graph.microsoft.com/v1.0/drives/${driveId}/items/${parentId}/children`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
        body: JSON.stringify({ name: folderName, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' })
      }
    );
    if (!createRes.ok && createRes.status !== 409) throw new Error(`Could not create folder: ${folderName}`);
    if (createRes.status === 409) {
      const retry = await fetch(`https://graph.microsoft.com/v1.0/drives/${driveId}/items/${parentId}:/${encodeURIComponent(folderName)}`, { headers: { Authorization: `Bearer ${token}` } });
      if (retry.ok) { const d = await retry.json(); return d.id; }
    }
    const d = await createRes.json();
    return d.id;
  },

  async listChildren(token, driveId, folderId) {
    const r = await fetch(`https://graph.microsoft.com/v1.0/drives/${driveId}/items/${folderId}/children`, { headers: { Authorization: `Bearer ${token}` } });
    if (!r.ok) return [];
    const d = await r.json();
    return d.value || [];
  },

  async getSpecificationContent(fileId) {
    try {
      const token = await getGraphToken();
      const target = await this.getTargetFolder(token);
      const r = await fetch(`https://graph.microsoft.com/v1.0/drives/${target.driveId}/items/${fileId}/content`, { headers: { Authorization: `Bearer ${token}` } });
      return await r.json();
    } catch (e) { console.error(e); return null; }
  },

  async fetchAllSpecifications() {
    try {
      const token = await getGraphToken();
      const target = await this.getTargetFolder(token);
      const rootChildren = await this.listChildren(token, target.driveId, target.folderId);

      const fileEntries = [];

      await Promise.all(rootChildren.map(async (child) => {
        if (child.folder) {
          const folderName = child.name;
          if (folderName === 'Approved_Docs') return;
          const semChildren = await this.listChildren(token, target.driveId, child.id);
          await Promise.all(semChildren.map(async (semChild) => {
            if (semChild.folder) {
              const semNum = semChild.name.replace('Semester_', '');
              const semFiles = await this.listChildren(token, target.driveId, semChild.id);
              for (const f of semFiles) {
                if (f.name.endsWith('.json')) fileEntries.push({ fileItem: f, folderBatch: folderName, semester: semNum });
              }
            } else if (semChild.name.endsWith('.json')) {
              fileEntries.push({ fileItem: semChild, folderBatch: folderName, semester: '1' });
            }
          }));
        } else if (child.name.endsWith('.json')) {
          fileEntries.push({ fileItem: child, folderBatch: null, semester: null });
        }
      }));

      const docs = await Promise.all(fileEntries.map(async ({ fileItem: f, folderBatch, semester: folderSem }) => {
        const content = await this.getSpecificationContent(f.id);
        const meta = content?.metadata || {};
        // Support both old `academicYear` field and new `batch` field for backward compatibility
        const batch = meta.batch || (meta.academicYear ? `BTech_${meta.academicYear}` : null) || folderBatch || getCurrentBatch();
        const semester = meta.semester || folderSem || '1';
        return {
          id: f.id,
          name: content?.basicInfo?.courseCode || f.name.replace('.json', ''),
          courseTitle: content?.basicInfo?.courseTitle || 'Untitled Course',
          originalAuthor: meta.originalAuthor || content?.author || f.createdBy?.user?.displayName || 'Unknown',
          lastModifiedBy: meta.lastModifiedBy || meta.originalAuthor || content?.author || 'Unknown',
          lastModifiedDate: meta.lastModifiedDate || new Date(f.lastModifiedDateTime).toISOString(),
          createdDate: meta.createdDate || new Date(f.createdDateTime || f.lastModifiedDateTime).toISOString(),
          batch,
          // Derived calendar year for display
          academicYear: getCalendarYearForSemester(batch, semester),
          semester,
          status: content?.status || 'Draft',
          data: content
        };
      }));
      return docs;
    } catch (e) { console.error(e); throw e; }
  },

  async saveSpecification(courseCode, formData, newStatus, accountName, isNewDocument, previousMeta = null) {
    try {
      const token = await getGraphToken();
      const target = await this.getTargetFolder(token);
      const safeCode = (courseCode || `Draft_${Date.now()}`).replace(/[^a-zA-Z0-9]/g, '_');
      const now = new Date().toISOString();

      const existingMeta = formData.metadata || {};
      const batch = existingMeta.batch || getCurrentBatch();
      const semester = existingMeta.semester || '1';
      const semFolderName = `Semester_${semester}`;
      // Use batch name as top-level folder (e.g. "BTech_2021-2025")
      const batchFolderName = batch;

      const updatedMetadata = {
        originalAuthor: isNewDocument ? accountName : (existingMeta.originalAuthor || accountName),
        createdDate: isNewDocument ? now : (existingMeta.createdDate || now),
        lastModifiedBy: accountName,
        lastModifiedDate: now,
        batch,
        semester,
      };

      if (!isNewDocument && previousMeta) {
        const prevBatch = previousMeta.batch || previousMeta.academicYear || getCurrentBatch();
        const prevSem = previousMeta.semester || '1';
        if (prevBatch !== batch || prevSem !== semester) {
          const prevSemFolderName = `Semester_${prevSem}`;
          const oldBatchFolderId = await this.ensureFolder(token, target.driveId, target.folderId, prevBatch);
          const oldSemFolderId = await this.ensureFolder(token, target.driveId, oldBatchFolderId, prevSemFolderName);
          const files = await this.listChildren(token, target.driveId, oldSemFolderId);
          const file = files.find(f => f.name === `${safeCode}.json`);
          if (file) {
            await fetch(`https://graph.microsoft.com/v1.0/drives/${target.driveId}/items/${file.id}`, {
              method: 'DELETE',
              headers: { Authorization: `Bearer ${token}` }
            });
          }
        }
      }

      const batchFolderId = await this.ensureFolder(token, target.driveId, target.folderId, batchFolderName);
      const semFolderId = await this.ensureFolder(token, target.driveId, batchFolderId, semFolderName);

      const payload = { ...formData, metadata: updatedMetadata, status: newStatus };
      const url = `https://graph.microsoft.com/v1.0/drives/${target.driveId}/items/${semFolderId}:/${safeCode}.json:/content`;
      const r = await fetch(url, { method: 'PUT', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
      if (!r.ok) throw new Error("Access Denied: Could not save to repository.");
      return true;
    } catch (e) { console.error(e); throw e; }
  },

  async uploadDocxBlob(courseCode, formData, blob) {
    try {
      const token = await getGraphToken();
      const target = await this.getTargetFolder(token);
      const safeCode = (courseCode || `Draft_${Date.now()}`).replace(/[^a-zA-Z0-9]/g, '_');
      const meta = formData?.metadata || {};
      const batch = meta.batch || getCurrentBatch();
      const sem = meta.semester || '1';

      const approvedRootId = await this.ensureFolder(token, target.driveId, target.folderId, 'Approved_Docs');
      const batchFolderId = await this.ensureFolder(token, target.driveId, approvedRootId, batch);
      const semFolderId = await this.ensureFolder(token, target.driveId, batchFolderId, `Semester_${sem}`);

      const url = `https://graph.microsoft.com/v1.0/drives/${target.driveId}/items/${semFolderId}:/${safeCode}_Approved.docx:/content`;
      const r = await fetch(url, { method: 'PUT', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }, body: blob });
      if (!r.ok) throw new Error("Failed to upload Word Document.");
      return true;
    } catch (e) { console.error(e); throw e; }
  }
};

// ==========================================
// 6. DOCUMENT GENERATION ENGINE
// ==========================================
const getTeachingTotals = (tm) => {
  const p = (v) => parseInt(v) || 0;
  const demo = p(tm?.demoVideos)+p(tm?.demoModels)+p(tm?.demoComputer);
  const num = p(tm?.numeracySolving);
  const prac = p(tm?.pracCourseLab)+p(tm?.pracCompLab)+p(tm?.pracWorkshop)+p(tm?.pracClinical)+p(tm?.pracHospital)+p(tm?.pracStudio);
  const others = p(tm?.othersCaseStudy)+p(tm?.othersGuest)+p(tm?.othersIndustry)+p(tm?.othersBrainstorming)+p(tm?.othersGroup)+p(tm?.othersInnovations);
  const faceToFace = p(tm?.faceToFace);
  const termTests = p(tm?.termTestsExams);
  return { demo, num, prac, others, faceToFace, termTests, total: demo+num+prac+others+faceToFace+termTests };
};

const generateDocumentContent = (d) => {
  return `
    
    <h1 class="header-title" style="color:#111;">M S Ramaiah University of Applied Sciences</h1>
    <h2 class="header-subtitle" style="color:#111;">Course Specifications: ${d.basicInfo?.courseTitle || 'Untitled Course'}</h2>
    <table><tr><td width="25%" class="bold bg-gray">Course Title</td><td width="25%">${d.basicInfo?.courseTitle||''}</td><td width="25%" class="bold bg-gray">Course Code</td><td width="25%">${d.basicInfo?.courseCode||''}</td></tr><tr><td class="bold bg-gray">Course Type</td><td>${d.basicInfo?.courseType||''}</td><td class="bold bg-gray">Department</td><td>${d.basicInfo?.department||''}</td></tr><tr><td class="bold bg-gray">Faculty</td><td colspan="3">${d.basicInfo?.faculty||''}</td></tr></table>
    <h3>1. Course Summary</h3><div class="section-text"><p>${d.summary||''}</p></div>
    <h3>2. Course Size and Credits</h3>
    <table><tr><td width="25%" class="bold bg-gray">Number of Credits</td><td width="25%">${d.credits?.numberOfCredits||''}</td><td width="25%" class="bold bg-gray">Credit Structure (L:T:P)</td><td width="25%">${d.credits?.creditStructure||''}</td></tr><tr><td class="bold bg-gray">Total Hours of Interaction</td><td>${d.credits?.totalHours||''}</td><td class="bold bg-gray">Weeks in a Semester</td><td>${d.credits?.weeksInSemester||''}</td></tr><tr><td class="bold bg-gray">Department Responsible</td><td colspan="3">${d.credits?.departmentResponsible||''}</td></tr><tr><td class="bold bg-gray">Total Course Marks</td><td>${d.credits?.totalCourseMarks||''}</td><td class="bold bg-gray">Pass Criterion</td><td>${d.credits?.passCriterion||''}</td></tr><tr><td class="bold bg-gray">Attendance Requirement</td><td colspan="3">${d.credits?.attendanceRequirement||''}</td></tr></table>
    <h3>3. Course Outcomes (COs)</h3>
    <div class="section-text"><p>After the successful completion of this course, the student will be able to:</p><ul style="list-style-type:none;padding-left:0;">${d.outcomes?.map((co,i)=>`<li><span class="bold">CO-${i+1}.</span> ${co.text}</li>`).join('')||''}</ul></div>
    <h3>4. Course Contents</h3>
    <div class="section-text">${d.units?.map((u,i)=>`<p><span class="bold">Unit ${i+1} (${u.title||'Untitled'}):</span> ${u.content||''}</p>`).join('')||''}</div>
    <h3>5. CO-PO Mapping</h3>
    <table><tr><th rowspan="2" class="center" width="8%">COs</th><th colspan="12" class="center">Programme Outcomes (POs)</th><th colspan="3" class="center">PSOs</th></tr><tr>${PO_COLS.map(po=>`<th class="center">${po.replace('PO','PO-')}</th>`).join('')}${PSO_COLS.map(p=>`<th class="center">${p.replace('PSO','PSO-')}</th>`).join('')}</tr>${d.outcomes?.map((co,i)=>`<tr><td class="center bold bg-gray">CO-${i+1}</td>${PO_COLS.map(po=>`<td class="center">${d.coPoMapping?.[co.id]?.[po]||''}</td>`).join('')}${PSO_COLS.map(p=>`<td class="center">${d.coPoMapping?.[co.id]?.[p]||''}</td>`).join('')}</tr>`).join('')||''}<tr><td colspan="16" class="center" style="font-size:9pt;"><i>3: Very Strong, 2: Strong, 1: Moderate Contribution</i></td></tr></table>
    <h3>7. Course Assessment and Reassessment</h3>
    <div class="section-text"><p>${d.assessmentDetails?.para1||''}</p><p>${d.assessmentDetails?.para2||''}</p></div>
    <table><tr><th colspan="4" class="center">Focus of COs on each Component or Subcomponent of Evaluation</th></tr><tr><th width="25%"></th><th colspan="2" class="center">Component 1: CE (50% Weightage)</th><th width="25%" class="center">Component 2: SEE (50% Weightage)</th></tr><tr><th class="bold right-align">Subcomponent Type ►</th><th class="center">Term Tests</th><th class="center">Assignments</th><th rowspan="2" class="center align-middle">100 Marks</th></tr><tr><th class="bold right-align">Maximum Marks ►</th><th class="center">50</th><th class="center">50</th></tr>${d.outcomes?.map((co,i)=>`<tr><td class="center bold bg-gray">CO-${i+1}</td><td class="center">${d.assessmentMapping?.[co.id]?.termTests?'X':''}</td><td class="center">${d.assessmentMapping?.[co.id]?.assignments?'X':''}</td><td class="center">${d.assessmentMapping?.[co.id]?.see?'X':''}</td></tr>`).join('')||''}</table>
    <div class="section-text"><p>${d.assessmentDetails?.para3||''}</p><p>${d.assessmentDetails?.para4||''}</p></div>
    <h3>8. Achieving Course Learning Outcomes</h3>
    <table><tr><th width="10%" class="center">S.No</th><th width="45%">Curriculum and Capabilities Skills</th><th width="45%">How imparted during the course</th></tr>${ACHIEVING_SKILLS.map((s,i)=>`<tr><td class="center">${i+1}</td><td class="bold">${s.label.replace(/^\d+\.\s*/,'')}</td><td>${d.achievingCos?.[s.key]||'--'}</td></tr>`).join('')}</table>
    <h3>9. Course Resources</h3>
    <div class="section-text">
      <p class="bold">a. Essential Reading</p><ol>${d.resources?.essential?.length?d.resources.essential.map(r=>`<li>${r.text}</li>`).join(''):'<li>None</li>'}</ol>
      <p class="bold" style="margin-top:12px;">b. Recommended Reading</p><ol>${d.resources?.recommended?.length?d.resources.recommended.map(r=>`<li>${r.text}</li>`).join(''):'<li>None</li>'}</ol>
      <p class="bold" style="margin-top:12px;">c. Magazines and Journals</p><ol>${d.resources?.magazines?.length?d.resources.magazines.map(r=>`<li>${r.text}</li>`).join(''):'<li>None</li>'}</ol>
      <p class="bold" style="margin-top:12px;">d. Websites</p><ol>${d.resources?.websites?.length?d.resources.websites.map(r=>`<li>${r.text}</li>`).join(''):'<li>None</li>'}</ol>
      <p class="bold" style="margin-top:12px;">e. Other Electronic Resources</p><ol>${d.resources?.electronic?.length?d.resources.electronic.map(r=>`<li>${r.text}</li>`).join(''):'<li>None</li>'}</ol>
    </div>`;
};

const DOCUMENT_CSS = `
  body{font-family:'Times New Roman',Times,serif;font-size:11pt;color:#111;line-height:1.4;margin:0;padding:0}
  .header-title{text-align:center;font-size:14pt;font-weight:bold;margin-bottom:5px;text-transform:uppercase;color:#111;}
  .header-subtitle{text-align:center;font-size:12pt;margin-bottom:25px;font-weight:bold;color:#111;}
  h3{font-size:11.5pt;font-weight:bold;margin-top:25px;margin-bottom:12px;color:#111;}
  table{border-collapse:collapse;width:100%;margin-bottom:20px;table-layout:fixed}
  th,td{border:1px solid #000;padding:5px 6px;text-align:left;vertical-align:top;word-wrap:break-word;font-size:10pt}
  th{font-weight:bold}.center{text-align:center}.right-align{text-align:right}.align-middle{vertical-align:middle}
  .bold{font-weight:bold}.bg-gray{background-color:#f2f2f2}.section-text{padding:0 5px;margin-bottom:10px}
  ul,ol{margin-top:6px;margin-bottom:6px;padding-left:24px}li{margin-bottom:4px}`;

const DocxEngine = {
  async generateBlob(d) {
    // Defensive: Ensure arrays are valid
    d.outcomes = Array.isArray(d.outcomes) ? d.outcomes : [];
    d.units = Array.isArray(d.units) ? d.units : [];
    d.resources = d.resources || { essential: [], recommended: [], magazines: [], websites: [], electronic: [] };
    Object.keys(d.resources).forEach(key => {
      if (!Array.isArray(d.resources[key])) d.resources[key] = [];
    });

    const loadDocxJS = async () => {
      if (window.docx) return window.docx;
      const loadScript = (src) => new Promise((res, rej) => {
        const s = document.createElement('script'); s.src = src;
        s.onload = () => window.docx ? res(window.docx) : rej(new Error("docx missing"));
        s.onerror = rej; document.head.appendChild(s);
      });
      try { return await loadScript("https://cdn.jsdelivr.net/npm/docx@7.8.2/build/index.js"); }
      catch { return await loadScript("https://unpkg.com/docx@7.8.2/build/index.js"); }
    };
    const docx = await loadDocxJS();
    const cell = (text, opts={}) => {
      const o = { children:[new docx.Paragraph({ children:[new docx.TextRun({text:String(text||""),bold:opts.bold,size:20})], alignment:opts.align==='center'?docx.AlignmentType.CENTER:opts.align==='right'?docx.AlignmentType.RIGHT:docx.AlignmentType.LEFT })], margins:{top:80,bottom:80,left:80,right:80}, verticalAlign:opts.vAlign==='middle'?docx.VerticalAlign.CENTER:docx.VerticalAlign.TOP };
      if(opts.colSpan) o.columnSpan=opts.colSpan; if(opts.rowSpan) o.rowSpan=opts.rowSpan; if(opts.bg) o.shading={fill:opts.bg}; if(opts.width) o.width={size:opts.width,type:docx.WidthType.PERCENTAGE};
      return new docx.TableCell(o);
    };
    const heading = (text,lvl) => new docx.Paragraph({ children:[new docx.TextRun({text,bold:true,size:lvl===docx.HeadingLevel.HEADING_1?28:lvl===docx.HeadingLevel.HEADING_2?24:22,color:"000000"})], heading:lvl, alignment:lvl===docx.HeadingLevel.HEADING_1||lvl===docx.HeadingLevel.HEADING_2?docx.AlignmentType.CENTER:docx.AlignmentType.LEFT, spacing:{before:240,after:120} });
    const p = (text) => new docx.Paragraph({children:[new docx.TextRun({text:text||"",size:22,color:"000000"})],spacing:{after:120}});
    const t = getTeachingTotals(d.teachingMethods);
    const tOpts = {width:{size:100,type:docx.WidthType.PERCENTAGE}};
    const coParas = [new docx.Paragraph({text:"After the successful completion of this course, the student will be able to:",spacing:{after:120}})];
    d.outcomes?.forEach((co)=>coParas.push(new docx.Paragraph({children:[new docx.TextRun({text:`CO-${co.id}. `,bold:true,size:22}),new docx.TextRun({text:co.text||'',size:22})],spacing:{after:80}})));
    const unitParas = d.units?.map((u,i)=>new docx.Paragraph({children:[new docx.TextRun({text:`Unit ${i+1} (${u.title||'Untitled'}): `,bold:true,size:22}),new docx.TextRun({text:u.content||'',size:22})],spacing:{after:120}}))||[];
    const coPoRows=[];
    coPoRows.push(new docx.TableRow({children:[cell("COs",{rowSpan:2,bold:true,align:'center',width:10}),cell("Programme Outcomes (POs)",{colSpan:12,bold:true,align:'center',width:75}),cell("PSOs",{colSpan:3,bold:true,align:'center',width:15})]}));
    coPoRows.push(new docx.TableRow({children:[...PO_COLS.map(po=>cell(po.replace('PO','PO-'),{bold:true,align:'center'})),...PSO_COLS.map(p=>cell(p.replace('PSO','PSO-'),{bold:true,align:'center'}))]}));
    d.outcomes?.forEach((co,i)=>coPoRows.push(new docx.TableRow({children:[cell(`CO-${i+1}`,{bold:true,align:'center',bg:"F2F2F2"}),...PO_COLS.map(po=>cell(d.coPoMapping?.[co.id]?.[po]||'',{align:'center'})),...PSO_COLS.map(p=>cell(d.coPoMapping?.[co.id]?.[p]||'',{align:'center'}))]})));
    coPoRows.push(new docx.TableRow({children:[cell("3: Very Strong Contribution, 2: Strong Contribution, 1: Moderate Contribution",{colSpan:16,align:'center'})]}));
    const teachingRows=[new docx.TableRow({children:[cell("Teaching and Learning Methods",{bold:true,width:65}),cell("Duration in hours",{bold:true,align:'center',width:20}),cell("Total Duration in Hours",{bold:true,align:'center',width:15})]}),new docx.TableRow({children:[cell("Face to Face Lectures",{bold:true,colSpan:2}),cell(String(t.faceToFace),{align:'center'})]}),new docx.TableRow({children:[cell("Demonstrations",{bold:true,colSpan:2}),cell(String(t.demo),{rowSpan:4,align:'center',vAlign:'middle'})]}),new docx.TableRow({children:[cell("1. Demonstration using Videos"),cell(d.teachingMethods?.demoVideos||'00',{align:'center'})]}),new docx.TableRow({children:[cell("2. Demonstration using Physical Models / Systems"),cell(d.teachingMethods?.demoModels||'00',{align:'center'})]}),new docx.TableRow({children:[cell("3. Demonstration on a Computer"),cell(d.teachingMethods?.demoComputer||'00',{align:'center'})]}),new docx.TableRow({children:[cell("Numeracy",{bold:true,colSpan:2}),cell(String(t.num),{rowSpan:2,align:'center',vAlign:'middle'})]}),new docx.TableRow({children:[cell("1. Solving Numerical Problems"),cell(d.teachingMethods?.numeracySolving||'00',{align:'center'})]}),new docx.TableRow({children:[cell("Practical Work",{bold:true,colSpan:2}),cell(String(t.prac),{rowSpan:7,align:'center',vAlign:'middle'})]}),new docx.TableRow({children:[cell("1. Course Laboratory"),cell(d.teachingMethods?.pracCourseLab||'00',{align:'center'})]}),new docx.TableRow({children:[cell("2. Computer Laboratory"),cell(d.teachingMethods?.pracCompLab||'00',{align:'center'})]}),new docx.TableRow({children:[cell("3. Engineering Workshop / Course/Workshop / Kitchen"),cell(d.teachingMethods?.pracWorkshop||'00',{align:'center'})]}),new docx.TableRow({children:[cell("4. Clinical Laboratory"),cell(d.teachingMethods?.pracClinical||'00',{align:'center'})]}),new docx.TableRow({children:[cell("5. Hospital"),cell(d.teachingMethods?.pracHospital||'00',{align:'center'})]}),new docx.TableRow({children:[cell("6. Model Studio"),cell(d.teachingMethods?.pracStudio||'00',{align:'center'})]}),new docx.TableRow({children:[cell("Others",{bold:true,colSpan:2}),cell(String(t.others),{rowSpan:7,align:'center',vAlign:'middle'})]}),new docx.TableRow({children:[cell("1. Case Study Presentation"),cell(d.teachingMethods?.othersCaseStudy||'00',{align:'center'})]}),new docx.TableRow({children:[cell("2. Guest Lecture"),cell(d.teachingMethods?.othersGuest||'00',{align:'center'})]}),new docx.TableRow({children:[cell("3. Industry / Field Visit"),cell(d.teachingMethods?.othersIndustry||'00',{align:'center'})]}),new docx.TableRow({children:[cell("4. Brain Storming Sessions"),cell(d.teachingMethods?.othersBrainstorming||'00',{align:'center'})]}),new docx.TableRow({children:[cell("5. Group Discussions"),cell(d.teachingMethods?.othersGroup||'00',{align:'center'})]}),new docx.TableRow({children:[cell("6. Discussing Possible Innovations"),cell(d.teachingMethods?.othersInnovations||'00',{align:'center'})]}),new docx.TableRow({children:[cell("Term Tests, Laboratory Examination/Written Examination, Presentations",{bold:true,colSpan:2}),cell(String(t.termTests),{align:'center'})]}),new docx.TableRow({children:[cell("Total Duration in Hours:",{bold:true,align:'right',colSpan:2}),cell(String(t.total),{bold:true,align:'center'})]})];
    
    // BUG FIX: Spread operator `...` added here to prevent nested array injection into table rows
    const assessmentRows=[
      new docx.TableRow({children:[cell("Focus of COs on each Component or Subcomponent of Evaluation",{colSpan:4,bold:true,align:'center'})]}),
      new docx.TableRow({children:[cell("",{width:25}),cell("Component 1: CE (50% Weightage)",{colSpan:2,bold:true,align:'center',width:50}),cell("Component 2: SEE (50% Weightage)",{bold:true,align:'center',width:25})]}),
      new docx.TableRow({children:[cell("Subcomponent Type ►",{bold:true,align:'right'}),cell("Term Tests",{bold:true,align:'center'}),cell("Assignments",{bold:true,align:'center'}),cell("100 Marks",{rowSpan:2,bold:true,align:'center',vAlign:'middle'})]}),
      new docx.TableRow({children:[cell("Maximum Marks ►",{bold:true,align:'right'}),cell("50",{bold:true,align:'center'}),cell("50",{bold:true,align:'center'})]}),
      ...(d.outcomes || []).map((co,i)=>new docx.TableRow({children:[cell(`CO-${i+1}`,{bold:true,align:'center',bg:"F2F2F2"}),cell(d.assessmentMapping?.[co.id]?.termTests?'X':'',{align:'center'}),cell(d.assessmentMapping?.[co.id]?.assignments?'X':'',{align:'center'}),cell(d.assessmentMapping?.[co.id]?.see?'X':'',{align:'center'})]}))
    ];
    
    const achievingRows=[new docx.TableRow({children:[cell("S. No",{bold:true,align:'center',width:10}),cell("Curriculum and Capabilities Skills",{bold:true,width:45}),cell("How imparted during the course",{bold:true,width:45})]}),...ACHIEVING_SKILLS.map((s,i)=>new docx.TableRow({children:[cell(String(i+1),{align:'center'}),cell(s.label.replace(/^\d+\.\s*/,''),{bold:true}),cell(d.achievingCos?.[s.key]||'--')]}))];
    const renderList=(items)=>!items||items.length===0?[new docx.Paragraph({text:"None",bullet:{level:0}})] :items.map(item=>new docx.Paragraph({text:item.text,bullet:{level:0}}));
    const doc = new docx.Document({creator:"Course Spec Portal",sections:[{properties:{},children:[heading("M S Ramaiah University of Applied Sciences",docx.HeadingLevel.HEADING_1),heading(`Course Specifications: ${d.basicInfo?.courseTitle||'Untitled Course'}`,docx.HeadingLevel.HEADING_2),new docx.Table({...tOpts,rows:[new docx.TableRow({children:[cell("Course Title",{bold:true,bg:"F2F2F2",width:25}),cell(d.basicInfo?.courseTitle,{width:25}),cell("Course Code",{bold:true,bg:"F2F2F2",width:25}),cell(d.basicInfo?.courseCode,{width:25})]}),new docx.TableRow({children:[cell("Course Type",{bold:true,bg:"F2F2F2"}),cell(d.basicInfo?.courseType),cell("Department",{bold:true,bg:"F2F2F2"}),cell(d.basicInfo?.department)]}),new docx.TableRow({children:[cell("Faculty",{bold:true,bg:"F2F2F2"}),cell(d.basicInfo?.faculty,{colSpan:3})]})]}),heading("1. Course Summary",docx.HeadingLevel.HEADING_3),p(d.summary),heading("2. Course Size and Credits",docx.HeadingLevel.HEADING_3),new docx.Table({...tOpts,rows:[new docx.TableRow({children:[cell("Number of Credits",{bold:true,bg:"F2F2F2",width:25}),cell(d.credits?.numberOfCredits,{width:25}),cell("Credit Structure (L:T:P)",{bold:true,bg:"F2F2F2",width:25}),cell(d.credits?.creditStructure,{width:25})]}),new docx.TableRow({children:[cell("Total Hours of Interaction",{bold:true,bg:"F2F2F2"}),cell(d.credits?.totalHours),cell("Weeks in a Semester",{bold:true,bg:"F2F2F2"}),cell(d.credits?.weeksInSemester)]}),new docx.TableRow({children:[cell("Department Responsible",{bold:true,bg:"F2F2F2"}),cell(d.credits?.departmentResponsible,{colSpan:3})]}),new docx.TableRow({children:[cell("Total Course Marks",{bold:true,bg:"F2F2F2"}),cell(d.credits?.totalCourseMarks),cell("Pass Criterion",{bold:true,bg:"F2F2F2"}),cell(d.credits?.passCriterion)]}),new docx.TableRow({children:[cell("Attendance Requirement",{bold:true,bg:"F2F2F2"}),cell(d.credits?.attendanceRequirement,{colSpan:3})]})]}),heading("3. Course Outcomes (COs)",docx.HeadingLevel.HEADING_3),...coParas,heading("4. Course Contents",docx.HeadingLevel.HEADING_3),...unitParas,heading("5. CO-PO Mapping",docx.HeadingLevel.HEADING_3),new docx.Table({...tOpts,rows:coPoRows}),heading("6. Course Teaching and Learning Methods",docx.HeadingLevel.HEADING_3),new docx.Table({...tOpts,rows:teachingRows}),heading("7. Course Assessment and Reassessment",docx.HeadingLevel.HEADING_3),p(d.assessmentDetails?.para1),p(d.assessmentDetails?.para2),new docx.Table({...tOpts,rows:assessmentRows}),new docx.Paragraph({text:""}),p(d.assessmentDetails?.para3),p(d.assessmentDetails?.para4),heading("8. Achieving Course Learning Outcomes",docx.HeadingLevel.HEADING_3),new docx.Table({...tOpts,rows:achievingRows}),heading("9. Course Resources",docx.HeadingLevel.HEADING_3),new docx.Paragraph({children:[new docx.TextRun({text:"a. Essential Reading",bold:true,size:22})],spacing:{before:120,after:60}}),...renderList(d.resources?.essential),new docx.Paragraph({children:[new docx.TextRun({text:"b. Recommended Reading",bold:true,size:22})],spacing:{before:120,after:60}}),...renderList(d.resources?.recommended),new docx.Paragraph({children:[new docx.TextRun({text:"c. Magazines and Journals",bold:true,size:22})],spacing:{before:120,after:60}}),...renderList(d.resources?.magazines),new docx.Paragraph({children:[new docx.TextRun({text:"d. Websites",bold:true,size:22})],spacing:{before:120,after:60}}),...renderList(d.resources?.electronic)]}]});
    return await docx.Packer.toBlob(doc);
  },

  async download(d, showToast) {
    try {
      const blob = await this.generateBlob(d);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a'); a.href=url; a.download=`${d.basicInfo?.courseCode||'Course'}_Specifications.docx`;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      setTimeout(()=>URL.revokeObjectURL(url),100);
      if(showToast) showToast("Document exported successfully!","success");
    } catch(e) {
      console.error(e);
      const html=`<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'><head><meta charset='utf-8'><style>${DOCUMENT_CSS}</style></head><body>${generateDocumentContent(d)}</body></html>`;
      const b=new Blob(['\ufeff',html],{type:'application/msword'});
      const url=URL.createObjectURL(b); const a=document.createElement('a'); a.href=url; a.download=`${d.basicInfo?.courseCode||'Course'}_Specifications.doc`;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      if(showToast) showToast("Exported as fallback .doc format.","info");
    }
  }
};

// ==========================================
// 7. TOAST COMPONENT
// ==========================================
const ToastMessage = React.memo(({ toast }) => {
  if (!toast) return null;
  const cfg = {
    success: { cls: 'toast-success', icon: '✓', iconCls: 'text-emerald-600' },
    error:   { cls: 'toast-error',   icon: '✕', iconCls: 'text-red-600' },
    info:    { cls: 'toast-info',    icon: 'ℹ', iconCls: 'text-sky-600' },
    loading: { cls: 'toast-info',    icon: null, iconCls: '' }
  };
  const c = cfg[toast.type] || cfg.info;
  return (
    <div className={`fixed bottom-6 right-4 left-4 md:left-auto md:right-6 md:max-w-sm px-4 py-3 rounded-xl font-medium flex items-center gap-3 z-[200] text-sm shadow-lg ${c.cls}`} style={{fontFamily:'DM Sans,sans-serif'}}>
      {toast.type==='loading'
        ? <div className="w-4 h-4 border-2 border-current/30 border-t-current rounded-full animate-spin shrink-0"/>
        : <span className={`text-base font-bold shrink-0 ${c.iconCls}`}>{c.icon}</span>
      }
      <span>{toast.msg}</span>
    </div>
  );
});

// ==========================================
// 8. EMAIL MODAL (Outlook Integration)
// ==========================================
const EmailModal = ({ docData, docMeta, onClose, showToast }) => {
  const [to, setTo] = useState('');
  const [cc, setCc] = useState('');
  const [subject, setSubject] = useState(`Course Specification: ${docData?.basicInfo?.courseCode || ''} — ${docData?.basicInfo?.courseTitle || ''}`);
  const [body, setBody] = useState(
    `Dear Recipient,\n\nPlease find attached the course specification document for:\n\n` +
    `Course: ${docData?.basicInfo?.courseTitle || ''} (${docData?.basicInfo?.courseCode || ''})\n` +
    `Academic Year: ${getBatchDisplayLabel(docMeta?.batch||docMeta?.academicYear||'')} · ${SEMESTER_LABELS_SHORT[docMeta?.semester] || ''}\n` +
    `Status: ${docMeta?.status || ''}\n\n` +
    `This document has been generated from the MSRUAS Course Specification Portal.\n\nRegards`
  );
  const [attachDoc, setAttachDoc] = useState(true);
  const [isSending, setIsSending] = useState(false);

  const handleSend = async () => {
    const toList = to.split(/[,;]/).map(s=>s.trim()).filter(Boolean);
    if (toList.length === 0) { showToast("Please enter at least one recipient email.", "error"); return; }

    setIsSending(true);
    try {
      showToast("Authenticating...", "loading");
      const token = await getGraphToken();

      let blob = null;
      let fileName = null;
      if (attachDoc) {
        showToast("Generating DOCX attachment...", "loading");
        blob = await DocxEngine.generateBlob(docData);
        fileName = `${docData?.basicInfo?.courseCode || 'Course'}_Specifications.docx`;
      }

      showToast("Sending email...", "loading");
      const ccList = cc.split(/[,;]/).map(s=>s.trim()).filter(Boolean);
      const htmlBody = body.replace(/\n/g, '<br>');

      await OutlookService.sendMail({ token, to: toList, cc: ccList, subject, bodyHtml: htmlBody, attachmentBlob: blob, attachmentName: fileName });
      showToast("Email sent successfully via Outlook!", "success");
      onClose();
    } catch(e) {
      console.error(e);
      showToast(e.message || "Failed to send email. Check permissions.", "error");
    } finally {
      setIsSending(false);
    }
  };

  const inputCls = "w-full px-3 py-2 border border-slate-200 rounded-lg focus:ring-2 focus:ring-cyan-500 focus:border-transparent outline-none text-sm bg-white transition";

  return (
    <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-[150] p-4 backdrop-blur-sm" onClick={e=>e.target===e.currentTarget&&onClose()}>
      <div className="bg-white rounded-2xl w-full max-w-xl shadow-2xl flex flex-col overflow-hidden max-h-[90vh]">
        <div className="flex items-center justify-between px-5 py-4 border-b border-slate-100">
          <div className="flex items-center gap-3">
            <div className="bg-indigo-50 p-2 rounded-lg border border-indigo-100">
              <Ic name="mail" size={18} className="text-indigo-600"/>
            </div>
            <div>
              <h3 className="font-bold text-slate-900 text-base leading-tight">Send via Outlook</h3>
              <p className="text-xs text-slate-400">{docData?.basicInfo?.courseCode} · {getBatchDisplayLabel(docMeta?.batch||docMeta?.academicYear)}</p>
            </div>
          </div>
          <button onClick={onClose} className="p-2 text-slate-400 hover:text-slate-600 hover:bg-slate-100 rounded-lg transition"><Ic name="x" size={16}/></button>
        </div>

        <div className="overflow-y-auto flex-1 px-5 py-4 space-y-3">
          <div>
            <label className="block text-sm font-bold text-slate-900 mb-1.5">To <span className="text-red-400">*</span> <span className="normal-case font-normal text-slate-400">(separate multiple with commas)</span></label>
            <input type="text" className={inputCls} placeholder="faculty@msruas.ac.in, hod@msruas.ac.in" value={to} onChange={e=>setTo(e.target.value)} />
          </div>
          <div>
            <label className="block text-sm font-bold text-slate-900 mb-1.5">CC <span className="normal-case font-normal text-slate-400">(optional)</span></label>
            <input type="text" className={inputCls} placeholder="dean@msruas.ac.in" value={cc} onChange={e=>setCc(e.target.value)} />
          </div>
          <div>
            <label className="block text-sm font-bold text-slate-900 mb-1.5">Subject</label>
            <input type="text" className={inputCls} value={subject} onChange={e=>setSubject(e.target.value)} />
          </div>
          <div>
            <label className="block text-sm font-bold text-slate-900 mb-1.5">Message Body</label>
            <textarea className={`${inputCls} resize-y`} rows="6" value={body} onChange={e=>setBody(e.target.value)} />
          </div>

          <div className={`flex items-center gap-3 p-3 rounded-xl border cursor-pointer transition ${attachDoc?'bg-indigo-50 border-indigo-200':'bg-slate-50 border-slate-200'}`} onClick={()=>setAttachDoc(p=>!p)}>
            <div className={`w-4 h-4 rounded border-2 flex items-center justify-center shrink-0 transition ${attachDoc?'bg-indigo-600 border-indigo-600':'border-slate-300 bg-white'}`}>
              {attachDoc && <svg width="10" height="8" viewBox="0 0 10 8" fill="none"><path d="M1 4L3.5 6.5L9 1" stroke="white" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/></svg>}
            </div>
            <Ic name="paperclip" size={15} className={attachDoc?'text-indigo-600':'text-slate-400'}/>
            <div>
              <p className={`text-xs font-semibold ${attachDoc?'text-indigo-800':'text-slate-600'}`}>Attach Word Document (.docx)</p>
              <p className="text-xs text-slate-400">{docData?.basicInfo?.courseCode}_Specifications.docx</p>
            </div>
          </div>

          <div className="flex items-start gap-2 p-3 bg-slate-50 rounded-lg border border-slate-100">
            <Ic name="info" size={14} className="text-slate-400 mt-0.5 shrink-0"/>
            <p className="text-xs text-slate-500">Email will be sent from your signed-in Microsoft account and saved in your Sent Items folder.</p>
          </div>
        </div>

        <div className="px-5 py-4 border-t border-slate-100 flex justify-end gap-3 bg-slate-50/60">
          <button onClick={onClose} className="px-4 py-2 text-slate-600 hover:bg-slate-100 font-medium rounded-lg transition text-sm border border-slate-200 bg-white">Cancel</button>
          <button onClick={handleSend} disabled={isSending} className="px-5 py-2 bg-cyan-600 hover:bg-cyan-700 text-white rounded-lg font-bold transition text-sm flex items-center gap-2 disabled:opacity-50 shadow-sm">
            {isSending ? <div className="w-3.5 h-3.5 border-2 border-white/40 border-t-white rounded-full animate-spin"/> : <Ic name="send" size={14}/>}
            {isSending ? 'Sending...' : 'Send Email'}
          </button>
        </div>
      </div>
    </div>
  );
};

// ==========================================
// 9. DOCUMENT VIEWER
// ==========================================
const DocumentViewer = ({ docMeta, docData, onBack, onEdit, canEdit, showToast, role, onStatusChange }) => {
  const [isExporting, setIsExporting] = useState(false);
  const [showRevisionModal, setShowRevisionModal] = useState(false);
  const [revisionInput, setRevisionInput] = useState('');
  const [showEmailModal, setShowEmailModal] = useState(false);

  const handleExport = async () => {
    setIsExporting(true); showToast("Generating Word Document...", "loading");
    await DocxEngine.download(docData, showToast); setIsExporting(false);
  };

  const handleHODAction = async (status) => {
    const updated = { ...docData };
    if (status === 'Needs Revision') updated.revisionComments = revisionInput;
    await onStatusChange(updated, status);
  };

  const meta = docData?.metadata || {};
  const fmt = (iso) => { if(!iso) return '—'; try { return new Date(iso).toLocaleString('en-GB',{day:'2-digit',month:'short',year:'numeric',hour:'2-digit',minute:'2-digit'}); } catch { return iso; }};
  const documentContent = useMemo(() => generateDocumentContent(docData), [docData]);

  return (
    <div className="app-shell dashboard-shell min-h-screen flex flex-col">
      <div className="app-topbar text-white px-4 md:px-6 py-3 flex flex-col sm:flex-row items-start sm:items-center justify-between sticky top-0 z-20 gap-3 sm:gap-0"
           style={{borderBottom:'1px solid rgba(255,255,255,0.08)'}}>
        <div className="flex items-center gap-3 w-full sm:w-auto">
          <button onClick={onBack} style={{padding:'7px',background:'rgba(255,255,255,0.07)',border:'1px solid rgba(255,255,255,0.12)',borderRadius:'8px',cursor:'pointer',display:'flex',transition:'background 0.12s'}}
            onMouseEnter={e=>e.currentTarget.style.background='rgba(255,255,255,0.15)'}
            onMouseLeave={e=>e.currentTarget.style.background='rgba(255,255,255,0.07)'}>
            <Ic name="arrowLeft" size={17} className="text-white"/>
          </button>
          <div className="min-w-0">
            <h2 style={{fontWeight:800,fontSize:'1rem',color:'#fff',margin:0,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',fontFamily:'DM Sans,sans-serif'}}>{docData?.basicInfo?.courseTitle || 'Untitled Document'}</h2>
            <p style={{fontSize:'0.75rem',color:'rgba(255,255,255,0.6)',margin:0,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{docData?.basicInfo?.courseCode} · {getBatchDisplayLabel(docMeta?.batch||docMeta?.academicYear)} · {SEMESTER_LABELS_SHORT[docMeta?.semester]||`Sem ${docMeta?.semester}`} (Year {getSemesterYear(docMeta?.semester||'1')})</p>
          </div>
        </div>
        <div className="flex flex-wrap gap-2 w-full sm:w-auto">
          {role === 'HOD' && docMeta?.status !== 'Approved' && (<>
            <button onClick={()=>setShowRevisionModal(true)} style={{flex:'1 0 auto',background:'#f59e0b',color:'#fff',border:'none',borderRadius:'8px',padding:'7px 14px',fontSize:'0.75rem',fontWeight:700,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',gap:'6px',fontFamily:'DM Sans,sans-serif',transition:'filter 0.12s'}}
              onMouseEnter={e=>e.currentTarget.style.filter='brightness(1.1)'}
              onMouseLeave={e=>e.currentTarget.style.filter='none'}>
              <Ic name="edit" size={13}/> Request Revision
            </button>
            <button onClick={()=>handleHODAction('Approved')} style={{flex:'1 0 auto',background:'#10b981',color:'#fff',border:'none',borderRadius:'8px',padding:'7px 14px',fontSize:'0.75rem',fontWeight:700,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',gap:'6px',fontFamily:'DM Sans,sans-serif',transition:'filter 0.12s'}}
              onMouseEnter={e=>e.currentTarget.style.filter='brightness(1.1)'}
              onMouseLeave={e=>e.currentTarget.style.filter='none'}>
              <Ic name="checkCircle" size={13}/> Approve
            </button>
          </>)}
          {canEdit && <button onClick={onEdit} style={{flex:'1 0 auto',background:'rgba(255,255,255,0.1)',color:'#fff',border:'1px solid rgba(255,255,255,0.15)',borderRadius:'8px',padding:'7px 14px',fontSize:'0.75rem',fontWeight:600,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',gap:'6px',fontFamily:'DM Sans,sans-serif'}}><Ic name="edit" size={13}/> Edit</button>}
          <button onClick={()=>setShowEmailModal(true)} style={{flex:'1 0 auto',background:'#0ea5e9',color:'#fff',border:'none',borderRadius:'8px',padding:'7px 14px',fontSize:'0.75rem',fontWeight:700,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',gap:'6px',fontFamily:'DM Sans,sans-serif',boxShadow:'0 2px 8px rgba(14,165,233,0.3)'}}>
            <Ic name="mail" size={13}/> Email
          </button>
          <button onClick={handleExport} disabled={isExporting} style={{flex:'1 0 auto',background:'rgba(255,255,255,0.08)',color:'#fff',border:'1px solid rgba(255,255,255,0.15)',borderRadius:'8px',padding:'7px 14px',fontSize:'0.75rem',fontWeight:600,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',gap:'6px',fontFamily:'DM Sans,sans-serif',opacity:isExporting?0.5:1}}>
            <Ic name="download" size={13}/> {isExporting?'Generating...':'Export'}
          </button>
        </div>
      </div>

      {showRevisionModal && (
        <div className="fixed inset-0 flex items-center justify-center z-[100] p-4" style={{background:'rgba(15,25,35,0.55)',backdropFilter:'blur(4px)'}}>
          <div style={{background:'#fff',borderRadius:'16px',padding:'28px',width:'100%',maxWidth:'500px',boxShadow:'0 20px 60px rgba(0,0,0,0.18)',fontFamily:'DM Sans,sans-serif'}}>
            <h3 style={{fontSize:'1.0625rem',fontWeight:700,color:'#0f172a',margin:'0 0 4px',display:'flex',alignItems:'center',gap:'10px'}}>
              <span style={{color:'#f59e0b'}}><Ic name="message" size={20}/></span> Request Revision
            </h3>
            <p style={{fontSize:'0.875rem',color:'#475569',margin:'0 0 16px'}}>Provide specific feedback for the faculty member.</p>
            <textarea style={{width:'100%',padding:'12px',border:'1.5px solid #e2e8f0',borderRadius:'10px',outline:'none',resize:'vertical',fontSize:'0.875rem',color:'#0f172a',background:'#f8fafc',fontFamily:'DM Sans,sans-serif',lineHeight:1.6,boxSizing:'border-box'}} rows="5" placeholder="e.g., Please update the CO-PO mapping for CO-3..."
              value={revisionInput} onChange={e=>setRevisionInput(e.target.value)}
              onFocus={e=>{e.target.style.borderColor='#0ea5e9';e.target.style.boxShadow='0 0 0 3px rgba(14,165,233,0.12)'}}
              onBlur={e=>{e.target.style.borderColor='#e2e8f0';e.target.style.boxShadow='none'}}/>
            <div style={{display:'flex',justifyContent:'flex-end',gap:'10px',marginTop:'16px'}}>
              <button onClick={()=>setShowRevisionModal(false)} style={{padding:'9px 18px',color:'#334155',background:'#f8fafc',border:'1px solid #e2e8f0',borderRadius:'9px',fontWeight:600,fontSize:'0.875rem',cursor:'pointer',fontFamily:'DM Sans,sans-serif'}}>Cancel</button>
              <button onClick={()=>{handleHODAction('Needs Revision');setShowRevisionModal(false);}} style={{padding:'9px 18px',background:'#f59e0b',color:'#fff',border:'none',borderRadius:'9px',fontWeight:700,fontSize:'0.875rem',cursor:'pointer',display:'flex',alignItems:'center',gap:'7px',fontFamily:'DM Sans,sans-serif',boxShadow:'0 2px 8px rgba(245,158,11,0.3)'}}>
                <Ic name="send" size={14}/> Send Request
              </button>
            </div>
          </div>
        </div>
      )}

      {showEmailModal && <EmailModal docData={docData} docMeta={docMeta} onClose={()=>setShowEmailModal(false)} showToast={showToast}/>}

      <div style={{background:'#fff',borderBottom:'1px solid #e2e8f0',padding:'8px 32px',display:'flex',flexWrap:'wrap',gap:'4px 20px',fontFamily:'DM Sans,sans-serif',fontSize:'0.8125rem',color:'#334155'}}>
        <span style={{display:'inline-flex',alignItems:'center',gap:'5px'}}><Ic name="user" size={11} style={{color:'#64748b'}}/> <strong style={{color:'#0f172a',fontWeight:600}}>Created by:</strong>&nbsp;{meta.originalAuthor||docMeta?.originalAuthor||'—'}</span>
        <span style={{display:'inline-flex',alignItems:'center',gap:'5px'}}><Ic name="clock" size={11} style={{color:'#64748b'}}/> <strong style={{color:'#0f172a',fontWeight:600}}>Created:</strong>&nbsp;{fmt(meta.createdDate||docMeta?.createdDate)}</span>
        <span style={{display:'inline-flex',alignItems:'center',gap:'5px'}}><Ic name="edit" size={11} style={{color:'#64748b'}}/> <strong style={{color:'#0f172a',fontWeight:600}}>Modified by:</strong>&nbsp;{meta.lastModifiedBy||'—'}</span>
        <span style={{display:'inline-flex',alignItems:'center',gap:'5px'}}><Ic name="clock" size={11} style={{color:'#64748b'}}/> <strong style={{color:'#0f172a',fontWeight:600}}>Modified:</strong>&nbsp;{fmt(meta.lastModifiedDate||docMeta?.lastModifiedDate)}</span>
        <span style={{display:'inline-flex',alignItems:'center',gap:'5px'}}><Ic name="folder" size={11} style={{color:'#64748b'}}/> <strong style={{color:'#0f172a',fontWeight:600}}>Location:</strong>&nbsp;{getBatchDisplayLabel(meta.batch||docMeta?.batch||meta.academicYear||docMeta?.academicYear)} / Semester_{meta.semester||docMeta?.semester}</span>
      </div>

      <div className="flex-1 overflow-auto p-4 sm:p-8 flex flex-col items-center pb-20 viewer-doc-bg" style={{background:'#e8eef4'}}>
        <div className="bg-white shadow-xl w-full max-w-[850px] overflow-x-auto relative rounded-sm">
          <div className="fixed inset-0 flex justify-center items-center pointer-events-none overflow-hidden z-0">
            <img src={logo} alt="" className="w-[80%] max-w-[100px] opacity-[0.05] object-contain"/>
          </div>
          {docData?.revisionComments && docMeta?.status === 'Needs Revision' && (
            <div className="bg-amber-50 border-b border-amber-200 p-4 relative z-10">
              <div className="flex items-start gap-3"><Ic name="message" size={18} className="text-amber-600 mt-0.5 shrink-0"/>
                <div><p className="text-amber-800 font-bold text-sm">Revision Requested by HOD</p><p className="text-amber-700 text-sm mt-1 whitespace-pre-wrap">{docData.revisionComments}</p></div>
              </div>
            </div>
          )}
          <div className="p-8 sm:p-16 pt-10 relative z-10 min-w-[600px]">
            <style>{DOCUMENT_CSS}</style>
            <div dangerouslySetInnerHTML={{ __html: documentContent }}/>
          </div>
        </div>
      </div>
    </div>
  );
};

// ==========================================
// 10. COURSE FORM EDITOR
// ==========================================
const SectionTitle = React.memo(({icon,num,title}) => (
  <div style={{display:'flex',alignItems:'center',gap:'12px',borderBottom:'2px solid #e2e8f0',paddingBottom:'14px',marginBottom:'20px'}}>
    <span style={{background:'#eef2ff',border:'1px solid #c7d2fe',borderRadius:'10px',padding:'8px',display:'inline-flex',color:'#4338ca',flexShrink:0}}>
      <Ic name={icon} size={17}/>
    </span>
    <h2 style={{fontSize:'1rem',fontWeight:800,color:'#0f172a',margin:0,fontFamily:'DM Sans,sans-serif',letterSpacing:'-0.01em',display:'flex',alignItems:'baseline',gap:'8px'}}>
      {num&&<span style={{color:'#6366f1',fontWeight:700,fontSize:'0.9375rem'}}>{num}</span>}
      {title}
    </h2>
  </div>
));

const CourseForm = ({ initialData, currentStatus, role, onSave, onCancel }) => {
  const [formData, setFormData] = useState(() => {
    const d = initialData ? JSON.parse(JSON.stringify(initialData)) : JSON.parse(JSON.stringify(emptyFormState));
    if (!d.assessmentDetails) d.assessmentDetails = emptyFormState.assessmentDetails;
    if (!d.metadata) d.metadata = { ...emptyFormState.metadata };
    return d;
  });
  const [isSaving, setIsSaving] = useState(false);

  const hN = (cat,f,v) => setFormData(p=>({...p,[cat]:{...p[cat],[f]:v}}));
  const hT = (f,v) => setFormData(p=>({...p,[f]:v}));
  const addItem = (cat) => setFormData(p=>({...p,[cat]:[...p[cat],{id:`item_${Date.now()}`,text:''}]}));
  const removeItem = (cat,id) => setFormData(p=>({...p,[cat]:p[cat].filter(i=>i.id!==id)}));
  const hDynamic = (cat,id,v) => setFormData(p=>({...p,[cat]:p[cat].map(i=>i.id===id?{...i,text:v}:i)}));
  const addUnit = () => setFormData(p=>({...p,units:[...p.units,{id:Date.now(),title:'',content:''}]}));
  const updateUnit = (id,f,v) => setFormData(p=>({...p,units:p.units.map(u=>u.id===id?{...u,[f]:v}:u)}));
  const removeUnit = (id) => setFormData(p=>({...p,units:p.units.filter(u=>u.id!==id)}));
  const hCoPo = (coId,col,v) => setFormData(p=>({...p,coPoMapping:{...p.coPoMapping,[coId]:{...(p.coPoMapping[coId]||{}),[col]:v}}}));
  const hAssess = (coId,type,checked) => setFormData(p=>({...p,assessmentMapping:{...p.assessmentMapping,[coId]:{...(p.assessmentMapping[coId]||{}),[type]:checked}}}));
  const addRes = (t) => setFormData(p=>({...p,resources:{...p.resources,[t]:[...p.resources[t],{id:Date.now(),text:''}]}}));
  const updRes = (t,id,v) => setFormData(p=>({...p,resources:{...p.resources,[t]:p.resources[t].map(r=>r.id===id?{...r,text:v}:r)}}));
  const remRes = (t,id) => setFormData(p=>({...p,resources:{...p.resources,[t]:p.resources[t].filter(r=>r.id!==id)}}));
  const handleSubmit = async (newStatus) => { setIsSaving(true); await onSave({...formData}, newStatus); setIsSaving(false); };
  const totals = useMemo(() => getTeachingTotals(formData.teachingMethods), [formData.teachingMethods]);

  const ic = "w-full px-3 py-2.5 border border-slate-200 rounded-lg focus:ring-2 focus:ring-sky-400 focus:border-transparent outline-none text-base bg-white transition text-slate-900 placeholder-slate-400 font-normal";

  return (
    <div style={{background:'#fff',boxShadow:'0 4px 24px rgba(0,0,0,0.07)',borderRadius:'16px',overflow:'hidden',marginTop:'8px',marginBottom:'64px',maxWidth:'980px',marginLeft:'auto',marginRight:'auto',border:'1px solid #e2e8f0',fontFamily:'DM Sans,sans-serif'}}>
      <div style={{background:'#fff',borderBottom:'1px solid #e2e8f0',padding:'14px 20px',display:'flex',flexWrap:'wrap',justifyContent:'space-between',alignItems:'center',gap:'12px',position:'sticky',top:0,zIndex:30,boxShadow:'0 2px 8px rgba(0,0,0,0.05)'}}>
        <div style={{display:'flex',alignItems:'center',gap:'12px'}}>
          <button onClick={onCancel} style={{padding:'7px',background:'#f8fafc',border:'1px solid #e2e8f0',borderRadius:'10px',cursor:'pointer',display:'flex',transition:'background 0.12s'}}
            onMouseEnter={e=>e.currentTarget.style.background='#f1f5f9'}
            onMouseLeave={e=>e.currentTarget.style.background='#f8fafc'}>
            <Ic name="arrowLeft" size={15} style={{color:'#475569'}}/>
          </button>
          <div>
            <h2 style={{fontSize:'1.125rem',fontWeight:800,color:'#0f172a',margin:0,letterSpacing:'-0.02em'}}>Course Specification Editor</h2>
            <p style={{fontSize:'0.75rem',color:'#94a3b8',margin:'2px 0 0',display:'flex',alignItems:'center',gap:'4px'}}>
              <Ic name="folder" size={11}/> {getBatchDisplayLabel(formData.metadata?.batch || getCurrentBatch())} / Semester_{formData.metadata.semester}
            </p>
          </div>
        </div>
        <div style={{display:'flex',gap:'8px',flexWrap:'wrap'}}>
          {role === 'FACULTY' && (<>
            <button onClick={()=>handleSubmit('Draft')} disabled={isSaving}
              style={{padding:'9px 16px',background:'#f8fafc',color:'#334155',borderRadius:'10px',fontSize:'0.875rem',fontWeight:600,cursor:'pointer',border:'1px solid #e2e8f0',transition:'background 0.12s',opacity:isSaving?0.5:1,fontFamily:'DM Sans,sans-serif'}}
              onMouseEnter={e=>e.currentTarget.style.background='#f1f5f9'}
              onMouseLeave={e=>e.currentTarget.style.background='#f8fafc'}>
              Save Draft
            </button>
            <button onClick={()=>handleSubmit('Submitted')} disabled={isSaving}
              style={{padding:'9px 16px',background:'#0ea5e9',color:'#fff',borderRadius:'10px',fontSize:'0.875rem',fontWeight:700,cursor:'pointer',border:'none',display:'flex',alignItems:'center',gap:'6px',boxShadow:'0 2px 8px rgba(14,165,233,0.25)',transition:'background 0.12s',opacity:isSaving?0.5:1,fontFamily:'DM Sans,sans-serif'}}
              onMouseEnter={e=>e.currentTarget.style.background='#0284c7'}
              onMouseLeave={e=>e.currentTarget.style.background='#0ea5e9'}>
              <Ic name="cloud" size={14}/> Submit for Review
            </button>
          </>)}
          {role === 'HOD' && (
            <button onClick={()=>handleSubmit(currentStatus)} disabled={isSaving}
              style={{padding:'9px 16px',background:'#0ea5e9',color:'#fff',borderRadius:'10px',fontSize:'0.875rem',fontWeight:700,cursor:'pointer',border:'none',display:'flex',alignItems:'center',gap:'6px',boxShadow:'0 2px 8px rgba(14,165,233,0.25)',opacity:isSaving?0.5:1,fontFamily:'DM Sans,sans-serif'}}>
              <Ic name="cloud" size={14}/> Save Changes
            </button>
          )}
        </div>
      </div>

      {formData.revisionComments && (
        <div className={`mx-5 mt-5 p-4 rounded-xl border ${currentStatus==='Needs Revision'?'bg-amber-50 border-amber-200':'bg-slate-50 border-slate-200'}`}>
          <div className="flex items-start gap-3">
            <Ic name="message" size={16} className={`${currentStatus==='Needs Revision'?'text-amber-500':'text-slate-400'} mt-0.5`}/>
            <div>
              <p style={{fontWeight:700,fontSize:'0.875rem',color:currentStatus==='Needs Revision'?'#92400e':'#1e293b'}}>{currentStatus==='Needs Revision'?'Revision Requested by HOD':'Previous Review Comments'}</p>
              <p style={{fontSize:'0.875rem',marginTop:'4px',whiteSpace:'pre-wrap',color:currentStatus==='Needs Revision'?'#b45309':'#334155'}}>{formData.revisionComments}</p>
            </div>
          </div>
        </div>
      )}

      <div className="p-5 sm:p-8 space-y-10">
        <section>
          <SectionTitle icon="tag" num="" title="Academic Context"/>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 bg-slate-50 p-4 rounded-xl border border-slate-200">
            <div>
              <label className="block text-sm font-bold text-slate-900 mb-1.5">BTech Batch (Program) <span className="text-red-400">*</span></label>
              <select className={ic} value={formData.metadata.batch || getCurrentBatch()} onChange={e=>hN('metadata','batch',e.target.value)}>
                {BTECH_BATCHES.map(b=><option key={b} value={b}>{getBatchDisplayLabel(b)}</option>)}
              </select>
              <p className="text-xs text-slate-400 mt-1">Select the 4-year BTech intake batch this course belongs to.</p>
            </div>
            <div>
              <label className="block text-sm font-bold text-slate-900 mb-1.5">Semester <span className="text-red-400">*</span></label>
              <select className={ic} value={formData.metadata.semester} onChange={e=>hN('metadata','semester',e.target.value)}>
                {SEMESTER_YEAR_GROUPS.map(group => (
                  <optgroup key={group.year} label={`── ${group.label} ──`}>
                    {group.semesters.map(s => (
                      <option key={s} value={s}>{SEMESTER_LABELS_SHORT[s]}</option>
                    ))}
                  </optgroup>
                ))}
              </select>
              <p className="text-xs text-slate-400 mt-1">
                Program Year: <strong>Year {getSemesterYear(formData.metadata.semester)}</strong>
                {' · '}Calendar Year: <strong>{getCalendarYearForSemester(formData.metadata.batch || getCurrentBatch(), formData.metadata.semester)}</strong>
              </p>
            </div>
          </div>
          <p className="text-sm text-slate-600 mt-2 flex items-center gap-1.5">
            <Ic name="folder" size={12}/>
            File will be saved to:{' '}
            <span className="font-mono bg-slate-100 px-1.5 py-0.5 rounded text-slate-800 font-semibold">
              {formData.metadata.batch || getCurrentBatch()}/Semester_{formData.metadata.semester}/
            </span>
          </p>
        </section>

        <section>
          <SectionTitle icon="settings" num="" title="Course Identification"/>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4 bg-slate-50 p-4 rounded-xl border border-slate-200">
            <div><label className="block text-sm font-bold text-slate-900 mb-1.5">Course Title <span className="text-red-400">*</span></label><input type="text" className={ic} placeholder="e.g., Data Structures" value={formData.basicInfo.courseTitle} onChange={e=>hN('basicInfo','courseTitle',e.target.value)}/></div>
            <div><label className="block text-sm font-bold text-slate-900 mb-1.5">Course Code <span className="text-red-400">*</span></label><input type="text" className={`${ic} font-mono uppercase`} placeholder="e.g., CSD201A" value={formData.basicInfo.courseCode} onChange={e=>hN('basicInfo','courseCode',e.target.value.toUpperCase())}/></div>
            <div><label className="block text-sm font-bold text-slate-900 mb-1.5">Course Type</label><input type="text" className={ic} placeholder="e.g., Core Theory" value={formData.basicInfo.courseType} onChange={e=>hN('basicInfo','courseType',e.target.value)}/></div>
            <div className="lg:col-span-2"><label className="block text-sm font-bold text-slate-900 mb-1.5">Department</label><input type="text" className={ic} placeholder="e.g., Computer Science" value={formData.basicInfo.department} onChange={e=>hN('basicInfo','department',e.target.value)}/></div>
            <div><label className="block text-sm font-bold text-slate-900 mb-1.5">Faculty</label><input type="text" className={ic} placeholder="e.g., Eng. & Tech." value={formData.basicInfo.faculty} onChange={e=>hN('basicInfo','faculty',e.target.value)}/></div>
          </div>
        </section>

        <section>
          <SectionTitle icon="bookOpen" num="1." title="Course Summary"/>
          <textarea rows="4" className={`${ic} resize-y`} placeholder="Enter an academic summary of the course..." value={formData.summary} onChange={e=>hT('summary',e.target.value)}/>
        </section>

        <section>
          <SectionTitle icon="target" num="2." title="Course Size and Credits"/>
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 bg-slate-50 p-4 rounded-xl border border-slate-200">
            {[{label:'Credits',key:'numberOfCredits',ph:'03'},{label:'Structure (L:T:P)',key:'creditStructure',ph:'3:0:0'},{label:'Total Hours',key:'totalHours',ph:'45'},{label:'Weeks/Sem',key:'weeksInSemester',ph:'15'},{label:'Dept Responsible',key:'departmentResponsible',ph:'CSE',span:2},{label:'Total Marks',key:'totalCourseMarks',ph:'100'},{label:'Pass Criterion',key:'passCriterion',ph:'As per Reg.'},{label:'Attendance Req.',key:'attendanceRequirement',ph:'As per Reg.',span:2}].map(f=>(
              <div key={f.key} className={f.span?`col-span-${f.span}`:''}>
                <label className="block text-sm font-bold text-slate-900 mb-1">{f.label}</label>
                <input type="text" className={ic} placeholder={f.ph} value={formData.credits[f.key]} onChange={e=>hN('credits',f.key,e.target.value)}/>
              </div>
            ))}
          </div>
        </section>

        <section>
          <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',borderBottom:'2px solid #e2e8f0',paddingBottom:'14px',marginBottom:'20px'}}>
            <div style={{display:'flex',alignItems:'center',gap:'12px'}}>
              <span style={{background:'#eef2ff',border:'1px solid #c7d2fe',borderRadius:'10px',padding:'8px',display:'inline-flex',color:'#4338ca',flexShrink:0}}><Ic name="checkCircle" size={17}/></span>
              <h2 style={{fontSize:'1rem',fontWeight:800,color:'#0f172a',margin:0,fontFamily:'DM Sans,sans-serif',letterSpacing:'-0.01em',display:'flex',alignItems:'baseline',gap:'8px'}}>
                <span style={{color:'#6366f1',fontWeight:700,fontSize:'0.9375rem'}}>3.</span>Course Outcomes (COs)
              </h2>
            </div>
            <button onClick={()=>addItem('outcomes')} style={{fontSize:'0.875rem',background:'#fff',border:'1.5px solid #c7d2fe',color:'#4338ca',fontWeight:700,padding:'6px 14px',borderRadius:'8px',display:'flex',alignItems:'center',gap:'5px',cursor:'pointer',fontFamily:'DM Sans,sans-serif'}}><Ic name="plus" size={13}/> Add CO</button>
          </div>
          <div className="space-y-2">
            {formData.outcomes.map((co,i)=>(
              <div key={co.id} className="flex gap-2 items-center group">
                <span style={{fontWeight:800,color:"#4338ca",width:"52px",textAlign:"right",fontSize:"0.9rem",flexShrink:0,fontFamily:"\"DM Mono\",monospace"}}>CO-{i+1}.</span>
                <input type="text" className={`${ic} flex-1`} placeholder="e.g., Apply data structures to solve real-world problems..." value={co.text} onChange={e=>hDynamic('outcomes',co.id,e.target.value)}/>
                <button onClick={()=>removeItem('outcomes',co.id)} className="p-1.5 text-slate-300 hover:text-red-500 rounded-lg hover:bg-red-50 opacity-0 group-hover:opacity-100 transition shrink-0"><Ic name="trash" size={14}/></button>
              </div>
            ))}
          </div>
        </section>

        <section>
          <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',borderBottom:'2px solid #e2e8f0',paddingBottom:'14px',marginBottom:'20px'}}>
            <div style={{display:'flex',alignItems:'center',gap:'12px'}}>
              <span style={{background:'#eef2ff',border:'1px solid #c7d2fe',borderRadius:'10px',padding:'8px',display:'inline-flex',color:'#4338ca',flexShrink:0}}><Ic name="list" size={17}/></span>
              <h2 style={{fontSize:'1rem',fontWeight:800,color:'#0f172a',margin:0,fontFamily:'DM Sans,sans-serif',letterSpacing:'-0.01em',display:'flex',alignItems:'baseline',gap:'8px'}}>
                <span style={{color:'#6366f1',fontWeight:700,fontSize:'0.9375rem'}}>4.</span>Course Contents
              </h2>
            </div>
            <button onClick={addUnit} style={{fontSize:'0.875rem',background:'#fff',border:'1.5px solid #c7d2fe',color:'#4338ca',fontWeight:700,padding:'6px 14px',borderRadius:'8px',display:'flex',alignItems:'center',gap:'5px',cursor:'pointer',fontFamily:'DM Sans,sans-serif'}}><Ic name="plus" size={13}/> Add Unit</button>
          </div>
          <div className="space-y-3">
            {formData.units.map((unit,i)=>(
              <div key={unit.id} className="bg-slate-50 border border-slate-200 rounded-xl p-4 relative group">
                <button onClick={()=>removeUnit(unit.id)} className="absolute top-3 right-3 text-slate-300 hover:text-red-500 bg-white border border-slate-200 p-1 rounded-lg opacity-0 group-hover:opacity-100 transition"><Ic name="trash" size={13}/></button>
                <div className="mb-3 pr-8"><label className="block text-sm font-bold text-slate-900 mb-1">Unit {i+1} Title</label><input type="text" className={ic} placeholder="e.g., Stacks and Queues" value={unit.title} onChange={e=>updateUnit(unit.id,'title',e.target.value)}/></div>
                <div><label className="block text-sm font-bold text-slate-900 mb-1">Topics Covered</label><textarea rows="2" className={`${ic} resize-y`} placeholder="List the contents of this unit..." value={unit.content} onChange={e=>updateUnit(unit.id,'content',e.target.value)}/></div>
              </div>
            ))}
          </div>
        </section>

        <section>
          <SectionTitle icon="grid" num="5." title="CO-PO Mapping"/>
          <p className="text-xs text-slate-400 mb-2 sm:hidden">↔ Swipe to view full table</p>
          <div className="overflow-x-auto border border-slate-200 rounded-xl w-full bg-white">
            <table className="min-w-full text-sm w-max sm:w-full">
              <thead className="bg-slate-50">
                <tr>
                  <th rowSpan="2" className="px-3 py-2.5 text-left text-sm font-bold text-slate-900 border-r border-b border-slate-200 w-14 sticky left-0 bg-slate-50 z-10">COs</th>
                  <th colSpan="12" className="px-3 py-2.5 text-center text-xs font-bold text-slate-600 border-r border-b border-slate-200">Programme Outcomes (POs)</th>
                  <th colSpan="3" className="px-3 py-2.5 text-center text-xs font-bold text-slate-600 border-b border-slate-200">PSOs</th>
                </tr>
                <tr>
                  {PO_COLS.map(po=><th key={po} className="px-1 py-1.5 text-center text-xs font-bold text-slate-800 border-r border-b border-slate-200 w-8">{po.replace('PO','PO-')}</th>)}
                  {PSO_COLS.map(p=><th key={p} className="px-1 py-1.5 text-center text-xs font-bold text-slate-800 border-b border-slate-200 w-8">{p.replace('PSO','PSO-')}</th>)}
                </tr>
              </thead>
              <tbody className="bg-white divide-y divide-slate-100">
                {formData.outcomes.map((co,i)=>(
                  <tr key={co.id} className="hover:bg-slate-50">
                    <td className="px-3 py-1.5 text-xs font-bold text-indigo-700 border-r border-slate-200 bg-slate-50 sticky left-0 z-10">CO-{i+1}</td>
                    {[...PO_COLS,...PSO_COLS].map(col=>(
                      <td key={col} className="p-0.5 border-r border-slate-100 text-center">
                        <input type="text" maxLength="1" className="w-full text-center p-1 rounded focus:ring-1 focus:ring-cyan-500 outline-none text-xs font-bold text-slate-700 bg-transparent hover:bg-slate-50 transition border border-transparent hover:border-slate-200 focus:border-cyan-400 focus:bg-white" value={(formData.coPoMapping[co.id]||{})[col]||''} onChange={e=>hCoPo(co.id,col,e.target.value)}/>
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <p className="text-xs text-slate-400 mt-2 text-center">3: Very Strong · 2: Strong · 1: Moderate Contribution</p>
        </section>

        <section>
          <SectionTitle icon="activity" num="6." title="Teaching and Learning Methods"/>
          <div className="border border-slate-200 rounded-xl overflow-x-auto bg-white">
            <table className="min-w-full text-sm w-max sm:w-full">
              <thead className="bg-slate-50">
                <tr>
                  <th className="px-4 py-3 text-left text-sm font-bold text-slate-900 uppercase border-r border-slate-200 w-[55%]">Method</th>
                  <th className="px-4 py-3 text-center text-sm font-bold text-slate-900 uppercase border-r border-slate-200 w-[22%]">Hours</th>
                  <th className="px-4 py-3 text-center text-sm font-bold text-slate-900 uppercase w-[23%]">Group Total</th>
                </tr>
              </thead>
              <tbody className="bg-white divide-y divide-slate-100">
                {[
                  {label:'Face to Face Lectures',key:'faceToFace',bold:true,isIndividual:true,totalKey:'faceToFace'},
                  {label:'Demonstrations',bold:true,isGroup:true,total:totals.demo,rowSpan:4},
                  {label:'1. Demonstration using Videos',key:'demoVideos',indent:true},
                  {label:'2. Demonstration using Physical Models / Systems',key:'demoModels',indent:true},
                  {label:'3. Demonstration on a Computer',key:'demoComputer',indent:true},
                  {label:'Numeracy',bold:true,isGroup:true,total:totals.num,rowSpan:2},
                  {label:'1. Solving Numerical Problems',key:'numeracySolving',indent:true},
                  {label:'Practical Work',bold:true,isGroup:true,total:totals.prac,rowSpan:7},
                  {label:'1. Course Laboratory',key:'pracCourseLab',indent:true},
                  {label:'2. Computer Laboratory',key:'pracCompLab',indent:true},
                  {label:'3. Engineering Workshop / Kitchen',key:'pracWorkshop',indent:true},
                  {label:'4. Clinical Laboratory',key:'pracClinical',indent:true},
                  {label:'5. Hospital',key:'pracHospital',indent:true},
                  {label:'6. Model Studio',key:'pracStudio',indent:true},
                  {label:'Others',bold:true,isGroup:true,total:totals.others,rowSpan:7},
                  {label:'1. Case Study Presentation',key:'othersCaseStudy',indent:true},
                  {label:'2. Guest Lecture',key:'othersGuest',indent:true},
                  {label:'3. Industry / Field Visit',key:'othersIndustry',indent:true},
                  {label:'4. Brain Storming Sessions',key:'othersBrainstorming',indent:true},
                  {label:'5. Group Discussions',key:'othersGroup',indent:true},
                  {label:'6. Discussing Possible Innovations',key:'othersInnovations',indent:true},
                  {label:'Term Tests, Examinations, Presentations',key:'termTestsExams',bold:true,isIndividual:true,totalKey:'termTests'},
                ].map((row,idx)=>row.isGroup?(
                  <tr key={idx} className="bg-slate-50">
                    <td colSpan="2" className="px-4 py-3 font-bold text-slate-900 text-base border-r border-slate-200">{row.label}</td>
                    <td rowSpan={row.rowSpan} className="text-center align-middle font-black text-slate-900 text-xl">{row.total}</td>
                  </tr>
                ):(
                  <tr key={idx} className="hover:bg-slate-50/60">
                    <td className={`border-r border-slate-200 ${row.indent?'pl-8 pr-4 text-slate-700 text-sm font-medium':'px-4 font-semibold text-slate-700'} py-2`}>{row.label}</td>
                    <td className="px-4 py-1.5 text-center border-r border-slate-200">
                      <input type="number" min="0" className="w-16 text-center px-2 py-1.5 border border-slate-200 rounded-lg focus:ring-2 focus:ring-cyan-500 focus:border-transparent outline-none text-sm bg-white text-slate-800" value={row.key?formData.teachingMethods[row.key]:''} onChange={e=>row.key&&hN('teachingMethods',row.key,e.target.value)}/>
                    </td>
                    {row.isIndividual&&<td className="text-center font-bold text-slate-700 bg-slate-50">{totals[row.totalKey]||0}</td>}
                  </tr>
                ))}
                <tr className="bg-slate-100 border-t-2 border-slate-300">
                  <td colSpan="2" className="px-4 py-3 text-right font-bold text-slate-900 uppercase text-xs tracking-wider border-r border-slate-200">Total Duration in Hours</td>
                  <td className="text-center font-black text-slate-900 text-2xl py-3">{totals.total}</td>
                </tr>
              </tbody>
            </table>
          </div>
        </section>

        <section>
          <SectionTitle icon="target" num="7." title="Assessment and Reassessment"/>
          <div className="space-y-3 mb-5">
            <textarea className={`${ic} resize-y`} rows="3" value={formData.assessmentDetails?.para1} onChange={e=>hN('assessmentDetails','para1',e.target.value)}/>
            <textarea className={`${ic} resize-y`} rows="3" value={formData.assessmentDetails?.para2} onChange={e=>hN('assessmentDetails','para2',e.target.value)}/>
          </div>
          <div className="overflow-x-auto border border-slate-200 rounded-xl bg-white">
            <table className="min-w-full text-sm w-max sm:w-full">
              <thead className="bg-slate-50">
                <tr><th colSpan="4" className="px-4 py-3 text-center font-bold text-slate-700 border-b border-slate-200">Focus of COs on each Component / Subcomponent</th></tr>
                <tr>
                  <th className="w-1/4 px-4 py-2 border-r border-b border-slate-200"></th>
                  <th colSpan="2" className="px-4 py-2 text-center font-bold text-slate-900 border-r border-b border-slate-200 text-xs">CE (50%)</th>
                  <th className="px-4 py-2 text-center font-bold text-slate-900 border-b border-slate-200 text-xs">SEE (50%)</th>
                </tr>
                <tr>
                  <th className="px-4 py-2 text-right text-xs font-semibold text-slate-700 border-r border-b border-slate-200">Type →</th>
                  <th className="px-4 py-2 text-center text-sm font-bold text-slate-800 border-r border-b border-slate-200">Term Tests</th>
                  <th className="px-4 py-2 text-center text-sm font-bold text-slate-800 border-r border-b border-slate-200">Assignments</th>
                  <th rowSpan="2" className="px-4 py-2 text-center text-xs font-bold text-slate-600 border-b border-slate-200 align-middle">100 Marks</th>
                </tr>
                <tr>
                  <th className="px-4 py-2 text-right text-xs font-semibold text-slate-700 border-r border-b border-slate-200">Max Marks →</th>
                  <th className="px-4 py-2 text-center text-sm font-bold text-slate-800 border-r border-b border-slate-200">50</th>
                  <th className="px-4 py-2 text-center text-sm font-bold text-slate-800 border-r border-b border-slate-200">50</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {formData.outcomes.map((co,i)=>(
                  <tr key={co.id} className="hover:bg-slate-50">
                    <td className="px-4 py-2.5 text-center font-bold text-indigo-700 border-r border-slate-200 bg-slate-50 text-base">CO-{i+1}</td>
                    <td className="px-4 py-2.5 text-center border-r border-slate-200"><input type="checkbox" className="w-4 h-4 rounded accent-indigo-600 cursor-pointer" checked={formData.assessmentMapping[co.id]?.termTests||false} onChange={e=>hAssess(co.id,'termTests',e.target.checked)}/></td>
                    <td className="px-4 py-2.5 text-center border-r border-slate-200"><input type="checkbox" className="w-4 h-4 rounded accent-indigo-600 cursor-pointer" checked={formData.assessmentMapping[co.id]?.assignments||false} onChange={e=>hAssess(co.id,'assignments',e.target.checked)}/></td>
                    <td className="px-4 py-2.5 text-center"><input type="checkbox" className="w-4 h-4 rounded accent-indigo-600 cursor-pointer" checked={formData.assessmentMapping[co.id]?.see||false} onChange={e=>hAssess(co.id,'see',e.target.checked)}/></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="space-y-3 mt-5">
            <textarea className={`${ic} resize-y`} rows="2" value={formData.assessmentDetails?.para3} onChange={e=>hN('assessmentDetails','para3',e.target.value)}/>
            <textarea className={`${ic} resize-y`} rows="2" value={formData.assessmentDetails?.para4} onChange={e=>hN('assessmentDetails','para4',e.target.value)}/>
          </div>
        </section>

        <section>
          <SectionTitle icon="activity" num="8." title="Achieving Course Learning Outcomes"/>
          <div className="border border-slate-200 rounded-xl overflow-x-auto bg-white">
            <table className="min-w-full text-sm w-max sm:w-full">
              <thead className="bg-slate-50"><tr>
                <th className="px-4 py-3 text-left text-sm font-bold text-slate-900 uppercase border-r border-slate-200 w-1/3">Skill</th>
                <th className="px-4 py-3 text-left text-sm font-bold text-slate-900 uppercase">How imparted during the course</th>
              </tr></thead>
              <tbody className="divide-y divide-slate-100 bg-white">
                {ACHIEVING_SKILLS.map(skill=>(
                  <tr key={skill.key} className="hover:bg-slate-50">
                    <td className="px-4 py-3 font-semibold text-slate-900 border-r border-slate-200 text-sm">{skill.label}</td>
                    <td className="px-2 py-1"><input type="text" className="w-full px-2 py-2 text-base border border-transparent hover:border-slate-200 focus:border-indigo-400 rounded-lg outline-none transition bg-transparent hover:bg-white focus:bg-white focus:ring-1 focus:ring-indigo-300 text-slate-800 placeholder-slate-400" placeholder="e.g., Classroom lectures, tutorials..." value={formData.achievingCos[skill.key]||''} onChange={e=>hN('achievingCos',skill.key,e.target.value)}/></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>

        <section>
          <SectionTitle icon="bookOpen" num="9." title="Course Resources"/>
          <div className="space-y-4">
            {[{key:'essential',label:'a. Essential Reading'},{key:'recommended',label:'b. Recommended Reading'},{key:'magazines',label:'c. Magazines and Journals'},{key:'websites',label:'d. Websites'},{key:'electronic',label:'e. Other Electronic Resources'}].map(cat=>(
              <div key={cat.key} className="bg-slate-50 p-4 rounded-xl border border-slate-200">
                <div className="flex justify-between items-center mb-3">
                  <label className="text-base font-bold text-slate-900">{cat.label}</label>
                  <button onClick={()=>addRes(cat.key)} className="text-xs bg-white border border-slate-200 text-slate-600 font-semibold px-2.5 py-1.5 rounded-lg flex items-center gap-1 hover:bg-slate-100 transition shadow-sm"><Ic name="plus" size={13}/> Add</button>
                </div>
                <div className="space-y-2">
                  {formData.resources[cat.key].length===0&&<p className="text-xs text-slate-400 italic ml-1">No resources added yet.</p>}
                  {formData.resources[cat.key].map((item,idx)=>(
                    <div key={item.id} className="flex gap-2 items-center group bg-white p-1 rounded-lg border border-slate-200">
                      <span className="text-slate-400 text-xs font-mono w-6 text-center shrink-0">{idx+1}.</span>
                      <input type="text" className="flex-1 px-2 py-1.5 text-xs border-none focus:ring-0 outline-none bg-transparent text-slate-700 placeholder-slate-400" placeholder="Enter resource details..." value={item.text} onChange={e=>updRes(cat.key,item.id,e.target.value)}/>
                      <button onClick={()=>remRes(cat.key,item.id)} className="p-1.5 text-slate-300 hover:text-red-500 rounded-lg hover:bg-red-50 opacity-0 group-hover:opacity-100 transition shrink-0"><Ic name="trash" size={13}/></button>
                    </div>
                  ))}
                </div>
              </div>
            ))}
          </div>
        </section>
      </div>
    </div>
  );
};

// ==========================================
// 11. SHARED UTILITIES & DASHBOARD ROW
// ==========================================
const fmtDate = (iso) => { if(!iso) return '—'; try{ return new Date(iso).toLocaleDateString('en-GB',{day:'2-digit',month:'short',year:'numeric'}); } catch{return iso;}};

const DocRow = React.memo(({ doc, idx, border=true, role, onView, onEdit }) => {
  const cfg = STATUS_CONFIG[doc.status]||STATUS_CONFIG['Draft'];
  const rowCanEdit = role==='HOD'||(role==='FACULTY'&&(doc.status==='Draft'||doc.status==='Needs Revision'));

  const statusStyle = {
    'Draft':          {background:'#f1f5f9',color:'#475569',border:'1px solid #cbd5e1'},
    'Submitted':      {background:'#eef2ff',color:'#4338ca',border:'1px solid #c7d2fe'},
    'Needs Revision': {background:'#fffbeb',color:'#b45309',border:'1px solid #fcd34d'},
    'Approved':       {background:'#ecfdf5',color:'#065f46',border:'1px solid #6ee7b7'},
  };
  const barStyle = {
    'Draft':'#94a3b8','Submitted':'#6366f1','Needs Revision':'#f59e0b','Approved':'#10b981'
  };
  const ss = statusStyle[doc.status]||statusStyle['Draft'];
  const bar = barStyle[doc.status]||'#94a3b8';

  return (
    <div className="doc-row-item"
      style={{
        padding:'12px 20px',
        borderTop: border&&idx!==0?'1px solid #f1f5f9':'none',
        transition:'background 0.1s',
        fontFamily:'DM Sans,sans-serif'
      }}
      onMouseEnter={e=>e.currentTarget.style.background='#f0f9ff'}
      onMouseLeave={e=>e.currentTarget.style.background='transparent'}>
      {/* Single responsive layout using CSS grid */}
      <div style={{display:'grid',gridTemplateColumns:'3fr 2fr 2fr 2fr 1.2fr 1.8fr',gap:'12px',alignItems:'center'}}>
        {/* Course */}
        <div style={{display:'flex',alignItems:'center',gap:'12px',minWidth:0}}>
          <span style={{width:'3px',height:'36px',borderRadius:'2px',background:bar,flexShrink:0,display:'inline-block'}}/>
          <div style={{minWidth:0}}>
            <p style={{fontWeight:800,color:'#0f172a',fontSize:'1rem',margin:'0 0 2px',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',fontFamily:'"DM Mono",monospace'}}>{doc.name}</p>
            <p style={{fontSize:'0.75rem',color:'#475569',margin:0,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{doc.courseTitle}</p>
          </div>
        </div>
        {/* Batch / Semester */}
        <div>
          <p style={{fontSize:'0.8125rem',fontWeight:700,color:'#1e293b',margin:'0 0 2px'}}>{getBatchDisplayLabel(doc.batch||doc.academicYear||getCurrentBatch())}</p>
          <p style={{fontSize:'0.72rem',color:'#64748b',margin:0}}>{SEMESTER_LABELS_SHORT[doc.semester||'1']} · Year {getSemesterYear(doc.semester||'1')} · {doc.academicYear||getCalendarYearForSemester(doc.batch,doc.semester)}</p>
        </div>
        {/* Author */}
        <div>
          <p style={{fontSize:'0.875rem',fontWeight:500,color:'#1e293b',margin:'0 0 2px',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{doc.originalAuthor||'—'}</p>
          <p style={{fontSize:'0.6875rem',color:'#64748b',margin:0}}>{fmtDate(doc.createdDate)}</p>
        </div>
        {/* Modified */}
        <div>
          <p style={{fontSize:'0.875rem',color:'#334155',margin:'0 0 2px'}}>{fmtDate(doc.lastModifiedDate)}</p>
          <p style={{fontSize:'0.6875rem',color:'#64748b',margin:0,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{doc.lastModifiedBy!==doc.originalAuthor?doc.lastModifiedBy:''}</p>
        </div>
        {/* Status */}
        <div>
          <span style={{...ss,display:'inline-flex',alignItems:'center',gap:'5px',padding:'3px 9px',borderRadius:'6px',fontSize:'0.6875rem',fontWeight:700}}>
            <span style={{width:'5px',height:'5px',borderRadius:'50%',background:bar,display:'inline-block'}}/>
            {cfg.label}
          </span>
        </div>
        {/* Actions */}
        <div style={{display:'flex',gap:'6px',justifyContent:'flex-end'}}>
          <button onClick={()=>onView(doc)} className="row-action-view">
            <Ic name="eye" size={12}/> View
          </button>
          {rowCanEdit&&<button onClick={()=>onEdit(doc)} className="row-action-edit">
            <Ic name="edit" size={12}/> Edit
          </button>}
        </div>
      </div>
    </div>
  );
});

// ==========================================
// 12. MAIN DASHBOARD APPLICATION
// ==========================================
export default function DashboardApp() {
  const [isRepoLoading, setIsRepoLoading] = useState(false);
  const [view, setView] = useState(()=>{ const h=window.location.hash.replace('#','').toUpperCase(); return ['LOGIN','DASHBOARD','FORM','VIEWER'].includes(h)?h:'LOGIN'; });
  const [role, setRole] = useState(null);
  const [account, setAccount] = useState(null);
  const [isMsalReady, setIsMsalReady] = useState(false);
  const [documents, setDocuments] = useState([]);
  const [selectedDocMeta, setSelectedDocMeta] = useState(null);
  const [selectedDocData, setSelectedDocData] = useState(null);
  const [isNewDocument, setIsNewDocument] = useState(false);
  const [toast, setToast] = useState(null);

  const [filterBatch, setFilterBatch] = useState('all');
  const [filterSemester, setFilterSemester] = useState('all');
  const [activeTab, setActiveTab] = useState('all');
  const [searchTerm, setSearchTerm] = useState('');
  const [expandedGroups, setExpandedGroups] = useState({ Draft: true, Submitted: true, 'Needs Revision': true, Approved: false });

  const navigate = useCallback((v)=>{ setView(v); window.location.hash=v; },[]);
  const showToast = useCallback((msg,type='info')=>{ setToast({msg,type}); if(type!=='loading') setTimeout(()=>setToast(null),4000); },[]);

  useEffect(()=>{ const h=()=>{ const hash=window.location.hash.replace('#','').toUpperCase(); setView(['LOGIN','DASHBOARD','FORM','VIEWER'].includes(hash)?hash:'DASHBOARD'); }; window.addEventListener('popstate',h); return()=>window.removeEventListener('popstate',h); },[]);

  const refreshDocuments = useCallback(async(silent=false)=>{
    setIsRepoLoading(true);
    if(!silent) showToast("Syncing with OneDrive...","loading");
    try {
      if(MSAL_CONFIG.auth.clientId!=="YOUR_MS_CLIENT_ID_HERE"){ const files=await MSGraphService.fetchAllSpecifications(); setDocuments(files); }
      if(!silent) setToast(null);
    } catch(err){ if(!silent) showToast(err.message||"Failed to fetch files.","error"); else console.error("Silent sync failed:",err); }
    setIsRepoLoading(false);
  },[showToast]);

  useEffect(()=>{
    const loadMsal=()=>new Promise((res,rej)=>{ if(window.msal) return res(); const s=document.createElement('script'); s.src="https://alcdn.msauth.net/browser/2.37.1/js/msal-browser.min.js"; s.async=true; s.onload=res; s.onerror=rej; document.head.appendChild(s); });
    loadMsal().then(()=>{ msalInstance=new window.msal.PublicClientApplication(MSAL_CONFIG); const a=msalInstance.getAllAccounts()[0]; if(a){setAccount(a);setRole(determineUserRole(a));navigate('DASHBOARD');refreshDocuments();} setIsMsalReady(true); }).catch(()=>showToast("Identity service blocked or offline.","error"));
  },[navigate,refreshDocuments,showToast]);

  useEffect(()=>{ let id; if(account&&view==='DASHBOARD') id=setInterval(()=>refreshDocuments(true),60000); return()=>{if(id) clearInterval(id);}; },[account,view,refreshDocuments]);

  const handleLogin = async()=>{ if(!isMsalReady) return; try{ const r=await msalInstance.loginPopup(LOGIN_REQUEST); msalInstance.setActiveAccount(r.account); setAccount(r.account); setRole(determineUserRole(r.account)); navigate('DASHBOARD'); showToast(`Welcome, ${r.account.name}!`,"success"); refreshDocuments(); } catch(e){ console.error(e); showToast("Login canceled or failed.","error"); }};
  const handleLogout = ()=>{ sessionStorage.clear(); setAccount(null); setRole(null); window.history.replaceState(null,'','#LOGIN'); setView('LOGIN'); showToast("Signed out successfully.","info"); };

  const openNewForm = ()=>{ setIsNewDocument(true); setSelectedDocMeta({status:'Draft',originalAuthor:account?.name}); setSelectedDocData(null); navigate('FORM'); };

  const openDocumentViewer = useCallback(async(docMeta)=>{
    showToast("Opening document...","loading");
    try{ let data=emptyFormState; if(MSAL_CONFIG.auth.clientId!=="YOUR_MS_CLIENT_ID_HERE"){ data=await MSGraphService.getSpecificationContent(docMeta.id); } else { data=docMeta.data||emptyFormState; } setSelectedDocMeta(docMeta); setSelectedDocData(data||emptyFormState); setIsNewDocument(false); setToast(null); navigate('VIEWER'); } catch{ showToast("Could not load document.","error"); }
  },[showToast, navigate]);

  const openEditForm = useCallback(async(docMeta)=>{
    showToast("Loading editor...","loading");
    try{
      let data=emptyFormState;
      if(MSAL_CONFIG.auth.clientId!=="YOUR_MS_CLIENT_ID_HERE"){
        data=await MSGraphService.getSpecificationContent(docMeta.id);
      } else {
        data=docMeta.data||emptyFormState;
      }
      setSelectedDocMeta(docMeta);
      setSelectedDocData(data||emptyFormState);
      setIsNewDocument(false);
      setToast(null); // Fix: Clear loading toast before rendering form!
      navigate('FORM');
    } catch{
      showToast("Could not load document for editing.","error");
    }
  },[showToast, navigate]);

  const saveDocument = async(formData,newStatus)=>{
    formData.outcomes = Array.isArray(formData.outcomes) ? formData.outcomes : [];
    formData.units = Array.isArray(formData.units) ? formData.units : [];
    formData.resources = formData.resources || { essential: [], recommended: [], magazines: [], websites: [], electronic: [] };
    Object.keys(formData.resources).forEach(key => {
      if (!Array.isArray(formData.resources[key])) formData.resources[key] = [];
    });

    const code=formData.basicInfo.courseCode;
    if(!code){ showToast("Course Code is mandatory to save.","error"); return; }
    showToast("Saving...","loading");
    const docIsNew=isNewDocument;
    try{
      if(MSAL_CONFIG.auth.clientId!=="YOUR_MS_CLIENT_ID_HERE"){
        await MSGraphService.saveSpecification(
          code,
          formData,
          newStatus,
          account.name,
          docIsNew,
          isNewDocument ? null : selectedDocMeta 
        );
        if(newStatus==='Approved'){ showToast("Generating Official Word Document...","loading"); const blob=await DocxEngine.generateBlob(formData); showToast("Uploading to OneDrive...","loading"); await MSGraphService.uploadDocxBlob(code,formData,blob); }
        await refreshDocuments(); showToast(`Saved · Status: ${newStatus}`,"success");
      } else {
        const now=new Date().toISOString();
        const docBatch = formData.metadata?.batch || getCurrentBatch();
        const docSem = formData.metadata?.semester || '1';
        const newDoc={ id:selectedDocMeta?.id||Date.now(), name:code, courseTitle:formData.basicInfo.courseTitle, originalAuthor:docIsNew?account.name:(selectedDocMeta?.originalAuthor||account.name), lastModifiedBy:account.name, lastModifiedDate:now, createdDate:docIsNew?now:(selectedDocMeta?.createdDate||now), batch:docBatch, academicYear:getCalendarYearForSemester(docBatch,docSem), semester:docSem, status:newStatus, data:{...formData,metadata:{...formData.metadata,lastModifiedBy:account.name,lastModifiedDate:now}} };
        setDocuments(prev=>[newDoc,...prev.filter(d=>d.id!==newDoc.id)]);
        showToast("Saved locally (Preview Mode).","success");
      }
      setIsNewDocument(false); navigate('DASHBOARD');
    } catch(error){ showToast(error.message||"Failed to save. Please try again.","error"); }
  };

  const availableBatches = useMemo(()=>[...new Set(documents.map(d=>d.batch||getCurrentBatch()))].sort((a,b)=>b.localeCompare(a)),[documents]);

  const filteredDocuments = useMemo(()=>{
    let docs=[...documents];
    if(filterBatch!=='all') docs=docs.filter(d=>(d.batch||getCurrentBatch())===filterBatch);
    if(filterSemester!=='all') docs=docs.filter(d=>String(d.semester||'1')===filterSemester);
    if(searchTerm){ const q=searchTerm.toLowerCase(); docs=docs.filter(d=>(d.name||'').toLowerCase().includes(q)||(d.courseTitle||'').toLowerCase().includes(q)||(d.originalAuthor||'').toLowerCase().includes(q)||(d.status||'').toLowerCase().includes(q)); }
    if(activeTab!=='all') docs=docs.filter(d=>d.status===activeTab);
    docs.sort((a,b)=>{ const bc=(b.batch||'').localeCompare(a.batch||''); return bc!==0?bc:parseInt(b.semester||0)-parseInt(a.semester||0); });
    return docs;
  },[documents,filterBatch,filterSemester,searchTerm,activeTab]);

  const statusGroups = useMemo(()=>['Needs Revision','Submitted','Draft','Approved'].map(status=>({ status, docs:filteredDocuments.filter(d=>d.status===status), count:filteredDocuments.filter(d=>d.status===status).length })).filter(g=>g.count>0),[filteredDocuments]);

  const tabCounts = useMemo(()=>({ all:documents.length, Draft:documents.filter(d=>d.status==='Draft').length, Submitted:documents.filter(d=>d.status==='Submitted').length, 'Needs Revision':documents.filter(d=>d.status==='Needs Revision').length, Approved:documents.filter(d=>d.status==='Approved').length }),[documents]);


  if(!isMsalReady) return (
    <div className="min-h-screen flex items-center justify-center bg-slate-50">
      <div className="text-center"><div className="w-8 h-8 border-2 border-slate-200 border-t-slate-500 rounded-full animate-spin mx-auto mb-3"/><p className="text-sm text-slate-400">Initializing Identity Services...</p></div>
    </div>
  );

  if(!account||view==='LOGIN') return (
    <div className="login-shell min-h-screen flex items-center justify-center p-6">
      <ToastMessage toast={toast}/>
      <div className="max-w-sm w-full relative z-10">
        <div className="text-center mb-8">
          <div style={{display:'inline-flex',alignItems:'center',justifyContent:'center',background:'rgba(255,255,255,0.08)',backdropFilter:'blur(12px)',border:'1px solid rgba(255,255,255,0.14)',borderRadius:'16px',padding:'16px 24px',marginBottom:'28px'}}>
            <img src={msruasLogo} alt="MSRUAS" style={{height:'52px',width:'auto',objectFit:'contain'}}/>
          </div>
          <h1 className='force-white' style={{color:'#ffffff !important',fontSize:'1.5rem',fontWeight:700,letterSpacing:'-0.02em',margin:'0 0 6px',fontFamily:'DM Sans,sans-serif'}}>Course Spec Portal</h1>
          <p style={{color:'rgba(255,255,255,0.5)',fontSize:'0.875rem',margin:0}}>M S Ramaiah University of Applied Sciences</p>
        </div>
        <div className="login-card" style={{padding:'32px',textAlign:'center'}}>
          <div style={{display:'inline-flex',background:'rgba(255,255,255,0.08)',borderRadius:'14px',padding:'14px',marginBottom:'20px'}}>
            <IconMicrosoft size={44}/>
          </div>
          <h2 className='force-white' style={{color: '#ffffff !important',fontWeight:700,fontSize:'1.125rem',margin:'0 0 8px',fontFamily:'DM Sans,sans-serif'}}>Sign In Required</h2>
          <p style={{color:'rgba(255,255,255,0.5)',fontSize:'0.875rem',marginBottom:'24px',lineHeight:1.6}}>Connect with your university Microsoft account to access the course specifications repository.</p>
          <button onClick={handleLogin} style={{width:'100%',background:'#0ea5e9',color:'#fff',border:'none',borderRadius:'10px',padding:'12px 20px',fontWeight:700,fontSize:'0.9rem',cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',gap:'10px',fontFamily:'DM Sans,sans-serif',boxShadow:'0 4px 16px rgba(14,165,233,0.35)',transition:'all 0.15s'}}
            onMouseEnter={e=>e.currentTarget.style.background='#0284c7'}
            onMouseLeave={e=>e.currentTarget.style.background='#0ea5e9'}>
            <IconMicrosoft size={18}/> Connect via Microsoft 365
          </button>
        </div>
        <p style={{textAlign:'center',color:'rgba(255,255,255,0.25)',fontSize:'0.75rem',marginTop:'20px'}}>Secured by Microsoft Identity Platform</p>
      </div>
    </div>
  );

  const canFacultyEdit = role==='FACULTY'&&(!selectedDocMeta?.status||selectedDocMeta.status==='Draft'||selectedDocMeta.status==='Needs Revision');
  const canEdit = canFacultyEdit||role==='HOD';

  if(view==='VIEWER') return (<><ToastMessage toast={toast}/><DocumentViewer docMeta={selectedDocMeta} docData={selectedDocData} onBack={()=>navigate('DASHBOARD')} onEdit={()=>navigate('FORM')} canEdit={canEdit} role={role} showToast={showToast} onStatusChange={(data,status)=>saveDocument(data,status)}/></>);

  return (
    <div className="app-shell dashboard-shell min-h-screen">
      <ToastMessage toast={toast}/>

      <header className="app-topbar px-4 sm:px-6 flex items-center justify-between sticky top-0 z-20 h-14" style={{borderBottom:'1px solid rgba(255,255,255,0.07)'}}>
        <div className="flex items-center gap-3">
          <div className="logo-bg">
            <img src={msruasLogo} alt="MSRUAS" style={{height:'28px',width:'auto',objectFit:'contain',display:'block'}}/>
          </div>
          <div className="hidden sm:block" style={{borderLeft:'1px solid rgba(255,255,255,0.1)',paddingLeft:'12px'}}>
            <p style={{color:'#fff',fontSize:'0.875rem',fontWeight:700,letterSpacing:'-0.01em',lineHeight:1,margin:'0 0 3px',fontFamily:'DM Sans,sans-serif'}}>Course Spec Portal</p>
            <p className={role==='HOD'?'role-badge-hod':'role-badge-faculty'} style={{margin:0}}>
              {role==='HOD'?'◆ HOD Workspace':'◇ Faculty Workspace'}
            </p>
          </div>
        </div>
        <div className="flex items-center gap-3">
          <div className="hidden sm:block text-right">
            <p style={{color:'#fff',fontSize:'0.875rem',fontWeight:600,lineHeight:1,margin:'0 0 3px',fontFamily:'DM Sans,sans-serif'}}>{account?.name}</p>
            <p className={role==='HOD'?'role-badge-hod':'role-badge-faculty'} style={{margin:0}}>{role}</p>
          </div>
          <button onClick={handleLogout} title="Sign Out"
            style={{padding:'7px',background:'rgba(255,255,255,0.06)',border:'1px solid rgba(255,255,255,0.12)',borderRadius:'8px',cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',transition:'background 0.15s'}}
            onMouseEnter={e=>e.currentTarget.style.background='rgba(239,68,68,0.18)'}
            onMouseLeave={e=>e.currentTarget.style.background='rgba(255,255,255,0.06)'}>
            <Ic name="logout" size={16} className="text-red-300"/>
          </button>
        </div>
      </header>
      <main className="max-w-6xl mx-auto px-4 sm:px-6 py-6 sm:py-8" style={{background:'#f8fafc'}}>
        {view==='FORM'&&<CourseForm initialData={selectedDocData} currentStatus={selectedDocMeta?.status||'Draft'} role={role} onSave={saveDocument} onCancel={()=>navigate('DASHBOARD')} isNewDocument={isNewDocument}/>}

        {view==='DASHBOARD'&&(
          <div style={{animation:'fadeSlideIn 0.2s ease both'}}>
            <div style={{display:'flex',flexWrap:'wrap',alignItems:'flex-start',justifyContent:'space-between',gap:'16px',marginBottom:'24px'}}>
              <div>
                <h2 style={{fontSize:'1.5rem',fontWeight:800,color:'#0f172a',letterSpacing:'-0.03em',margin:'0 0 5px',fontFamily:'DM Sans,sans-serif'}}>Department Repository</h2>
                <p style={{fontSize:'0.8125rem',color:'#64748b',margin:0,display:'flex',alignItems:'center',gap:'6px',fontFamily:'DM Sans,sans-serif'}}>
                  <Ic name="folder" size={13} style={{color:'#94a3b8'}}/>
                  {documents.length} specification{documents.length!==1?'s':''} across {availableBatches.length} BTech batch{availableBatches.length!==1?'es':''}
                </p>
              </div>
              {role==='FACULTY'&&(
                <button onClick={openNewForm} style={{background:'#0ea5e9',color:'#fff',border:'none',borderRadius:'10px',padding:'10px 18px',fontWeight:700,fontSize:'0.875rem',cursor:'pointer',display:'flex',alignItems:'center',gap:'7px',fontFamily:'DM Sans,sans-serif',boxShadow:'0 2px 8px rgba(14,165,233,0.28)',whiteSpace:'nowrap',transition:'all 0.15s'}}
                  onMouseEnter={e=>e.currentTarget.style.background='#0284c7'}
                  onMouseLeave={e=>e.currentTarget.style.background='#0ea5e9'}>
                  <Ic name="plus" size={15}/> New Specification
                </button>
              )}
            </div>

            <div style={{background:'#fff',border:'1px solid #e2e8f0',borderRadius:'16px',padding:'16px',boxShadow:'0 1px 4px rgba(0,0,0,0.06)',marginBottom:'16px'}}>
              <div style={{display:'flex',flexWrap:'wrap',gap:'10px',marginBottom:'12px'}}>
                <div style={{position:'relative',flex:'1',minWidth:'200px'}}>
                  <div style={{position:'absolute',left:'12px',top:'50%',transform:'translateY(-50%)',pointerEvents:'none',color:'#94a3b8'}}><Ic name="search" size={14}/></div>
                  <input type="text" placeholder="Search by code, title, author..." style={{width:'100%',paddingLeft:'36px',paddingRight:'12px',paddingTop:'9px',paddingBottom:'9px',border:'1.5px solid #e2e8f0',borderRadius:'10px',fontSize:'0.875rem',outline:'none',background:'#f8fafc',color:'#0f172a',fontFamily:'DM Sans,sans-serif',transition:'border 0.15s',boxSizing:'border-box'}} value={searchTerm} onChange={e=>setSearchTerm(e.target.value)}
                    onFocus={e=>{e.target.style.borderColor='#0ea5e9';e.target.style.background='#fff';e.target.style.boxShadow='0 0 0 3px rgba(14,165,233,0.12)'}}
                    onBlur={e=>{e.target.style.borderColor='#e2e8f0';e.target.style.background='#f8fafc';e.target.style.boxShadow='none'}}/>
                </div>
                <div style={{display:'flex',gap:'8px',flexWrap:'wrap'}}>
                  <div style={{position:'relative'}}>
                    <select style={{appearance:'none',paddingLeft:'10px',paddingRight:'28px',paddingTop:'9px',paddingBottom:'9px',border:'1.5px solid #e2e8f0',borderRadius:'10px',fontSize:'0.8125rem',outline:'none',background:'#fff',cursor:'pointer',color:'#334155',fontWeight:600,fontFamily:'DM Sans,sans-serif'}} value={filterBatch} onChange={e=>setFilterBatch(e.target.value)}>
                      <option value="all">All Batches</option>
                      {availableBatches.map(b=><option key={b} value={b}>{getBatchDisplayLabel(b)}</option>)}
                    </select>
                    <div style={{position:'absolute',right:'8px',top:'50%',transform:'translateY(-50%)',pointerEvents:'none',color:'#94a3b8'}}><Ic name="chevronDown" size={13}/></div>
                  </div>
                  <div style={{position:'relative'}}>
                    <select style={{appearance:'none',paddingLeft:'10px',paddingRight:'28px',paddingTop:'9px',paddingBottom:'9px',border:'1.5px solid #e2e8f0',borderRadius:'10px',fontSize:'0.8125rem',outline:'none',background:'#fff',cursor:'pointer',color:'#334155',fontWeight:600,fontFamily:'DM Sans,sans-serif'}} value={filterSemester} onChange={e=>setFilterSemester(e.target.value)}>
                      <option value="all">All Semesters</option>
                      {SEMESTER_YEAR_GROUPS.map(group=>(
                        <optgroup key={group.year} label={`── ${group.label} ──`}>
                          {group.semesters.map(s=><option key={s} value={s}>{SEMESTER_LABELS_SHORT[s]}</option>)}
                        </optgroup>
                      ))}
                    </select>
                    <div style={{position:'absolute',right:'8px',top:'50%',transform:'translateY(-50%)',pointerEvents:'none',color:'#94a3b8'}}><Ic name="chevronDown" size={13}/></div>
                  </div>
                </div>
              </div>

              <div style={{display:'flex',gap:'6px',overflowX:'auto',paddingBottom:'2px'}}>
                {[{key:'all',label:'All',count:tabCounts.all},{key:'Needs Revision',label:'Needs Revision',count:tabCounts['Needs Revision']},{key:'Submitted',label:'Submitted',count:tabCounts.Submitted},{key:'Draft',label:'Draft',count:tabCounts.Draft},{key:'Approved',label:'Approved',count:tabCounts.Approved}].map(tab=>(
                  <button key={tab.key} onClick={()=>setActiveTab(tab.key)}
                    style={{
                      display:'inline-flex',alignItems:'center',gap:'5px',padding:'5px 12px',borderRadius:'8px',fontSize:'0.875rem',fontWeight:600,whiteSpace:'nowrap',transition:'all 0.14s',fontFamily:'DM Sans,sans-serif',cursor:'pointer',
                      background: activeTab===tab.key ? '#0f1923' : 'transparent',
                      color: activeTab===tab.key ? '#fff' : '#64748b',
                      border: activeTab===tab.key ? '1.5px solid #0f1923' : '1.5px solid transparent',
                      boxShadow: activeTab===tab.key ? '0 2px 8px rgba(15,25,35,0.2)' : 'none'
                    }}>
                    {tab.label}
                    <span style={{
                      fontSize:'0.6875rem',fontWeight:700,borderRadius:'6px',padding:'1px 6px',
                      background: activeTab===tab.key ? 'rgba(255,255,255,0.18)' : '#f1f5f9',
                      color: activeTab===tab.key ? '#fff' : '#94a3b8'
                    }}>{tab.count}</span>
                  </button>
                ))}
              </div>
            </div>

            {filteredDocuments.length===0&&(
              isRepoLoading ? (
                <div style={{background:'#fff',border:'1px solid #e2e8f0',borderRadius:'16px',padding:'60px 20px',textAlign:'center',boxShadow:'0 1px 4px rgba(0,0,0,0.05)'}}>
                  <img src={logo} alt="Loading" style={{height:'60px',width:'auto',margin:'0 auto 20px',display:'block',opacity:0.15}}/>
                  <p style={{fontSize:'1rem',fontWeight:700,color:'#334155',marginBottom:'16px',fontFamily:'DM Sans,sans-serif'}}>Loading specifications...</p>
                  <div style={{width:'32px',height:'32px',border:'2.5px solid #e2e8f0',borderTopColor:'#0ea5e9',borderRadius:'50%',animation:'spin 0.7s linear infinite',margin:'0 auto'}}/>
                </div>
              ) : (
                <div style={{background:'#fff',border:'1px solid #e2e8f0',borderRadius:'16px',padding:'60px 20px',textAlign:'center',boxShadow:'0 1px 4px rgba(0,0,0,0.05)'}}>
                  <div style={{width:'52px',height:'52px',background:'#f1f5f9',borderRadius:'14px',display:'flex',alignItems:'center',justifyContent:'center',margin:'0 auto 16px'}}>
                    <Ic name="fileText" size={22} style={{color:'#94a3b8'}}/>
                  </div>
                  <h3 style={{fontSize:'0.9375rem',fontWeight:700,color:'#334155',margin:'0 0 6px',fontFamily:'DM Sans,sans-serif'}}>No documents found</h3>
                  <p style={{color:'#94a3b8',fontSize:'0.875rem',margin:0}}>{searchTerm?'Try adjusting your search or filters.':role==='FACULTY'?'Create your first course specification to get started.':'No specifications have been submitted yet.'}</p>
                  {!searchTerm&&role==='FACULTY'&&<button onClick={openNewForm} style={{marginTop:'20px',color:'#0ea5e9',fontSize:'0.875rem',fontWeight:700,background:'none',border:'none',cursor:'pointer',textDecoration:'underline',fontFamily:'DM Sans,sans-serif'}}>Create your first spec →</button>}
                </div>
              )
            )}

            {filteredDocuments.length>0&&(
              <div className="hidden md:grid grid-cols-12 gap-3 px-5 py-2" style={{fontSize:'0.75rem',fontWeight:700,textTransform:'uppercase',letterSpacing:'0.05em',color:'#64748b'}}>
                <div className="col-span-3">Course</div>
                <div className="col-span-2">Batch / Semester</div>
                <div className="col-span-2">Created By</div>
                <div className="col-span-2">Last Modified</div>
                <div className="col-span-1">Status</div>
                <div className="col-span-2" style={{textAlign:'right'}}>Actions</div>
              </div>
            )}

            {filteredDocuments.length>0&&activeTab==='all'&&(
              <div style={{display:'flex',flexDirection:'column',gap:'12px'}}>
                {statusGroups.map(group=>{
                  const cfg=STATUS_CONFIG[group.status]||STATUS_CONFIG['Draft'];
                  const isExpanded=expandedGroups[group.status];
                  const dotColors = {'Draft':'#94a3b8','Submitted':'#6366f1','Needs Revision':'#f59e0b','Approved':'#10b981'};
                  const bgColors  = {'Draft':'#f8fafc','Submitted':'#eef2ff','Needs Revision':'#fffbeb','Approved':'#ecfdf5'};
                  const dot = dotColors[group.status]||'#94a3b8';
                  const bg  = bgColors[group.status]||'#f8fafc';
                  return (
                    <div key={group.status} style={{background:'#fff',border:'1px solid #e2e8f0',borderRadius:'14px',overflow:'hidden',boxShadow:'0 1px 4px rgba(0,0,0,0.05)'}}>
                      <button style={{width:'100%',display:'flex',alignItems:'center',justifyContent:'space-between',padding:'11px 20px',background:bg,border:'none',cursor:'pointer',transition:'filter 0.12s',fontFamily:'DM Sans,sans-serif'}}
                        onClick={()=>setExpandedGroups(p=>({...p,[group.status]:!p[group.status]}))}>
                        <div style={{display:'flex',alignItems:'center',gap:'10px'}}>
                          <span style={{width:'8px',height:'8px',borderRadius:'50%',background:dot,flexShrink:0,display:'inline-block'}}/>
                          <span style={{fontWeight:800,color:'#0f172a',fontSize:'1rem'}}>{cfg.label}</span>
                          <span style={{fontSize:'0.75rem',fontWeight:700,padding:'2px 8px',borderRadius:'6px',background:'rgba(0,0,0,0.07)',color:'#334155'}}>{group.count}</span>
                        </div>
                        <Ic name={isExpanded?'chevronDown':'chevronRight'} size={15} style={{color:'#94a3b8'}}/>
                      </button>
                      {isExpanded&&<div style={{borderTop:'1px solid #e2e8f0'}}>{group.docs.map((doc,idx)=><DocRow key={doc.id} doc={doc} idx={idx} role={role} onView={openDocumentViewer} onEdit={openEditForm}/>)}</div>}
                    </div>
                  );
                })}
              </div>
            )}

            {filteredDocuments.length>0&&activeTab!=='all'&&(
              <div style={{background:'#fff',border:'1px solid #e2e8f0',borderRadius:'14px',overflow:'hidden',boxShadow:'0 1px 4px rgba(0,0,0,0.05)'}}>
                {filteredDocuments.map((doc,idx)=><DocRow key={doc.id} doc={doc} idx={idx} role={role} onView={openDocumentViewer} onEdit={openEditForm}/>)}
              </div>
            )}

            {documents.length>0&&(
              <div style={{background:'#fff',border:'1px solid #e2e8f0',borderRadius:'12px',padding:'10px 20px',display:'flex',flexWrap:'wrap',gap:'10px 20px',boxShadow:'0 1px 3px rgba(0,0,0,0.04)',alignItems:'center',fontFamily:'DM Sans,sans-serif'}}>
                {Object.entries(tabCounts).filter(([k])=>k!=='all').map(([status,count])=>{
                  const dots = {'Draft':'#94a3b8','Submitted':'#6366f1','Needs Revision':'#f59e0b','Approved':'#10b981'};
                  return (<div key={status} style={{display:'flex',alignItems:'center',gap:'7px'}}>
                    <span style={{width:'6px',height:'6px',borderRadius:'50%',background:dots[status]||'#94a3b8',display:'inline-block'}}/>
                    <span style={{fontSize:'0.75rem',color:'#64748b'}}>{status}:</span>
                    <span style={{fontSize:'0.75rem',fontWeight:700,color:'#334155'}}>{count}</span>
                  </div>);
                })}
                <div style={{marginLeft:'auto',fontSize:'0.75rem',color:'#94a3b8'}}>Total: {documents.length} specifications</div>
              </div>
            )}
          </div>
        )}
      </main>
    </div>
  );
}