---
name: ats-cv-builder
description: Build a clean, ATS-friendly CV or résumé as a Word (.docx) file from a fixed docx-js template. Use when someone asks to format, rebuild or tailor a CV/résumé for job applications.
---

# ATS-friendly CV builder

This skill turns a person's CV content into a consistently formatted, single-column
Word document that both applicant tracking systems (ATS) and human recruiters read
easily. The layout is fixed in `scripts/cv_template.js`; for each CV you only fill in
its DATA block.

## Workflow

1. **Gather the content.** Use only what the person gives you (their existing CV,
   notes, LinkedIn text). Never invent jobs, dates, tools, certifications or metrics.
   If a target job description is provided, note its required skills and exact tool
   names so you can mirror them where they genuinely match.
2. **Agree the content before building.** Give the person a short rundown: which
   roles and bullets are in or out, any rewording to match the job description, and
   any required skills from the job ad they show no evidence for. Build once they
   confirm (or apply their edits).
3. **Copy the template** to the working directory, e.g.
   `cp scripts/cv_template.js build_cv.js`.
4. **Edit only the DATA block** of the copy. Replace every placeholder (they are all
   fictional: "Alex Example", "Example Company Ltd", example.com, etc.). Don't touch
   the RENDER LOGIC section.
5. **Build:** `node build_cv.js Firstname_Lastname_CV_Company_Role.docx`
   (run `npm install docx` first if the module is missing).
6. **Check it.** Convert to PDF and look at the pages, e.g.
   `soffice --headless --convert-to pdf file.docx` then view the page images.
   Confirm nothing is cut off, dates line up on the right, and the length fits
   (one page for most roles; two for senior roles or 10+ years of relevant work).
   If it runs long, cut words rather than shrinking the font or margins.
7. **Deliver** the .docx with a one-line note.

## Content rules

- Structure: Contact → Summary (2–4 lines) → Skills → Work Experience → Education
  → optional Projects/Interests. Reverse-chronological.
- Write the summary last: target role, years of relevant experience, 2–3 of the
  job's required skills the person really has, one quantified achievement.
- Bullets: start with an action verb, include a number where it is true, front-load
  the most relevant roles. Leave out irrelevant history rather than listing everything.
- Weave required keywords into achievement bullets instead of stuffing the skills
  line. Pair acronyms with full forms once, e.g. "Customer Satisfaction (CSAT)".
- Keep date formats consistent ("Mon YYYY - Mon YYYY" or "YYYY").
- Contact details stay in the document body (the template never uses headers/footers).

## Parser-safety rules (from real ATS autofill tests, incl. Workday)

- Job title and employer go on separate lines (the template does this).
- Employer field: plain company name only — no brackets, slashes or descriptions.
  Self-employment: "Self-Employed".
- Job titles: no "/" and ideally no brackets.
- Always include a location for each job.
- Don't make a job's last bullet name another job title (it gets read as a new job).
- Personal projects go in `projects`, not `experience`; they render after Education
  with no dates.
- Avoid tables, text boxes, columns, graphics, skill bars and icons.

## Regional variations

The default is the ATS-friendly Western format (no photo, no date of birth). Only
add photos or other local conventions when the person explicitly asks for a
regional format. For other-language CVs, set `DATA.headings` (a Spanish example is
in the template header).
