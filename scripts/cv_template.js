/* ============================================================
   ATS-FRIENDLY CV TEMPLATE (docx-js)  —  v2
   ============================================================
   HOW TO USE
   Edit only the DATA block below. Leave everything under
   "RENDER LOGIC" alone: that is the fixed formatting that keeps
   every CV consistent, readable and safe for ATS parsers.

   All names, companies, schools and contact details in DATA are
   FICTIONAL PLACEHOLDERS. Replace every one of them with the
   candidate's real details before building.

   Layout (one column, no tables, no text boxes, no header/footer):
     NAME
     Location | Phone | Email | LinkedIn
     Work-authorisation line (optional)
     SUMMARY / SKILLS / WORK EXPERIENCE / EDUCATION /
     PROJECTS (optional) / INTERESTS (optional)

   Each job is two lines, then bullets:
     Line 1: Job Title ........................ Mon YYYY - Mon YYYY
     Line 2: Employer, Location
   Putting "Title — Employer <tab> Dates" on one line stops some
   parsers (e.g. Workday "Autofill with Resume") splitting the
   title from the employer, so keep them on separate lines.

   DATA RULES (learned from real ATS autofill tests)
   - `company`: the plain employer name only. No brackets, no "/",
     no descriptor. For self-employment use "Self-Employed".
     If the reader needs to know what a company does, say it in a
     bullet.
   - `title`: avoid brackets (some parsers cut the title at the
     first bracket) and never use "/" ("Sales and Data Analyst",
     not "Sales/Data Analyst").
   - Always give each job a `location` ("City, Country").
   - Don't end a job's bullets with a line naming another job
     title ("promoted to Account Manager" as the last bullet was
     read as a new job). Put promotions earlier in the bullets or
     give each title its own entry.
   - Personal projects go in `projects`, never in `experience`.
   - The renderer cleans non-breaking spaces, zero-width
     characters, ">"/"<" and date dashes automatically.

   Usage:  npm install docx   (if not already installed)
           node cv_template.js [output.docx]

   Other-language CVs: set DATA.headings, e.g. Spanish:
   { summary: "Perfil", skills: "Competencias",
     experience: "Experiencia profesional", projects: "Proyectos",
     education: "Formación y certificaciones", interests: "Intereses" }
   ============================================================ */

/* ==================== DATA (edit per CV) ==================== */

const DATA = {
  name: "Alex Example",
  contact: {
    // Delete any field you don't want shown.
    phone: "+00 000 000 000",
    email: "alex.example@example.com",
    linkedin: "linkedin.com/in/alex-example",
    location: "City, Country",
  },
  // e.g. "Eligible to work in the EU without sponsorship". Set to null to omit.
  workStatus: "Right to work statement (optional)",

  headings: null, // null = English defaults (see header for a Spanish example)

  summary:
    "Placeholder summary: 2 to 4 lines naming the target role, years of " +
    "relevant experience, 2-3 of the job description's required tools or " +
    "skills the candidate genuinely has, and one headline quantified achievement.",

  // Rendered as a single " | "-separated line under SKILLS.
  skills: [
    "Account Management", "Pipeline Management", "CRM (Salesforce, HubSpot)",
    "Needs Analysis", "Stakeholder Management", "Customer Satisfaction (CSAT)",
  ],

  experience: [
    {
      title: "Account Manager",
      company: "Example Company Ltd",
      location: "City, Country",
      dates: "Mar 2021 – Present",
      bullets: [
        "Start each bullet with a strong verb and, where true, a number: e.g. Grew a portfolio of 40 accounts by 25% year on year.",
        "Mirror the job description's exact wording where it genuinely matches the candidate's experience.",
      ],
    },
    {
      title: "Sales Executive",
      company: "Sample Industries",
      location: "City, Country",
      dates: "Jan 2018 – Feb 2021",
      bullets: [
        "Owned the full sales cycle from first call to contract and handover.",
        "Exceeded annual target in each full year in role.",
      ],
    },
  ],

  // Optional. Set to null to omit. Never put projects inside `experience`.
  // Rendered after EDUCATION as plain bullets; don't put years in the text.
  // Example: [{ title: "Home lab", bullets: ["Built and run a self-hosted media server on Linux."] }]
  projects: null,

  education: [
    { title: "BA (Hons) Example Subject", institution: "Example University", location: "City, Country",
      dates: "2017", details: null },
    { title: "Example Professional Certificate", institution: "Example Training Provider",
      dates: "Jun 2024", details: "Optional one-line detail, e.g. modules or grade" },
  ],

  // Optional. Set to null to omit (most tailored CVs should omit it).
  interests: null,
};

/* ==================== RENDER LOGIC (do not edit per CV) ====================
   - Calibri 11pt body, navy section headings with a thin rule underneath.
   - Each job: line 1 = job title + right-aligned dates (tab stop, not a table);
     line 2 = employer, location (own line, so ATS parsers find the employer).
   - PROJECTS come after EDUCATION as plain bullets with no dates (a dated line
     right after the last job was read as part of that job by Workday).
   - Text is cleaned: non-breaking spaces -> normal spaces, en/em dashes in
     dates -> "-", ">"/"<" spelled out, skills joined with " | ".
   - Document author/title metadata set to the candidate's name (parsers
     sometimes read these).
   - A4-friendly margins: 0.5" top/bottom, 0.75" left/right.
   ========================================================================== */

const {
  Document, Packer, Paragraph, TextRun, AlignmentType, Tab,
  LevelFormat, BorderStyle, convertInchesToTwip
} = require("docx");
const fs = require("fs");

const NAVY = "1F3864";
const FONT = "Calibri";

function clean(s) {
  if (s == null) return s;
  return String(s)
    .replace(/[   ]/g, " ")      // non-breaking spaces
    .replace(/>\s?\$/g, "over $").replace(/<\s?\$/g, "under $")
    .replace(/>/g, "over ").replace(/</g, "under ")
    .replace(/[​-‍﻿]/g, "")       // zero-width chars
    .replace(/ {2,}/g, " ")
    .trim();
}
function cleanDates(s) {
  return clean(s || "").replace(/\s*[–—-]\s*/g, " - ");
}

const styles = { default: { document: { run: { font: FONT, size: 22 } } } };

const numbering = {
  config: [{
    reference: "bullets",
    levels: [{
      level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 360, hanging: 260 } } },
    }],
  }],
};

const RIGHT_TAB = [{ type: "right", position: convertInchesToTwip(6.77) }];

function sectionHeading(text) {
  return new Paragraph({
    spacing: { before: 200, after: 80 }, keepNext: true,
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: NAVY, space: 2 } },
    children: [new TextRun({ text: clean(text).toUpperCase(), bold: true, color: NAVY, size: 24 })],
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 }, spacing: { after: 40 },
    children: [new TextRun({ text: clean(text) })],
  });
}

// Line 1: Title <tab> Dates
function titleLine(title, dates) {
  const kids = [new TextRun({ text: clean(title), bold: true, size: 22 })];
  if (dates) {
    kids.push(new TextRun({ children: [new Tab()] }));
    kids.push(new TextRun({ text: cleanDates(dates), size: 20 }));
  }
  return new Paragraph({ tabStops: RIGHT_TAB, keepNext: true, spacing: { before: 100, after: 0 }, children: kids });
}

// Line 2: Employer, Location
function orgLine(org, location, after) {
  const text = [org, location].filter(Boolean).map(clean).join(", ");
  return new Paragraph({ keepNext: true, spacing: { after: after == null ? 30 : after },
    children: [new TextRun({ text, italics: true, size: 21 })] });
}

function buildDoc(d) {
  const H = Object.assign({
    summary: "Summary", skills: "Skills", experience: "Work Experience",
    projects: "Projects", education: "Education", interests: "Interests",
  }, d.headings || {});
  const children = [];

  children.push(new Paragraph({ spacing: { after: 40 },
    children: [new TextRun({ text: clean(d.name), bold: true, color: NAVY, size: 36 })] }));

  const c = d.contact || {};
  const contactParts = [c.location, c.phone, c.email, c.linkedin].filter(Boolean).map(clean);
  children.push(new Paragraph({ spacing: { after: d.workStatus ? 20 : 160 },
    children: [new TextRun({ text: contactParts.join(" | "), size: 20 })] }));
  if (d.workStatus) {
    children.push(new Paragraph({ spacing: { after: 120 },
      children: [new TextRun({ text: clean(d.workStatus), size: 20, italics: true })] }));
  }

  children.push(sectionHeading(H.summary));
  children.push(new Paragraph({ spacing: { after: 100 }, children: [new TextRun({ text: clean(d.summary) })] }));

  children.push(sectionHeading(H.skills));
  children.push(new Paragraph({ spacing: { after: 100 },
    children: [new TextRun({ text: d.skills.map(clean).join(" | ") })] }));

  children.push(sectionHeading(H.experience));
  d.experience.forEach((job) => {
    children.push(titleLine(job.title, job.dates));
    children.push(orgLine(job.company, job.location));
    job.bullets.forEach((b) => children.push(bullet(b)));
  });

  children.push(sectionHeading(H.education));
  d.education.forEach((ed) => {
    children.push(titleLine(ed.title, ed.dates));
    children.push(orgLine(ed.institution, ed.location, ed.details ? 20 : 60));
    if (ed.details) {
      children.push(new Paragraph({ spacing: { after: 60 },
        children: [new TextRun({ text: clean(ed.details), size: 20 })] }));
    }
  });

  if (d.projects && d.projects.length) {
    children.push(sectionHeading(H.projects));
    d.projects.forEach((p) => {
      (p.bullets || []).forEach((b, i) => children.push(bullet(i === 0 && p.title ? `${p.title}: ${b}` : b)));
    });
  }

  if (d.interests && d.interests.length) {
    children.push(sectionHeading(H.interests));
    d.interests.forEach((i) => children.push(bullet(i)));
  }

  return new Document({
    creator: clean(d.name),
    lastModifiedBy: clean(d.name),
    title: clean(d.name) + " - CV",
    description: "Curriculum vitae",
    styles, numbering,
    sections: [{
      properties: { page: { margin: {
        top: convertInchesToTwip(0.5), bottom: convertInchesToTwip(0.5),
        left: convertInchesToTwip(0.75), right: convertInchesToTwip(0.75),
      } } },
      children,
    }],
  });
}

const out = process.argv[2] || "output.docx";
Packer.toBuffer(buildDoc(DATA)).then((buf) => { fs.writeFileSync(out, buf); console.log("Written " + out); });
