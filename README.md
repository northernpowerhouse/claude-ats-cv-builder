# ATS CV Builder (a Claude skill)

Turns a job description and a person's real work history into a tailored, single-column Word CV that applicant tracking systems (ATS) and recruiters can read.

## What it does

1. Reads the job description for required skills and exact tool names.
2. Selects and rewords only what the person has really done. It never invents jobs, dates, tools or numbers.
3. Shows the plan and any gaps, and waits for approval.
4. Builds the .docx from a fixed docx-js template.
5. Checks the rendered pages before delivering.

## Parser-safety rules

The layout rules come from autofill testing, including Workday: job title and employer on separate lines, no tables or text boxes, plain employer names, consistent dates.

## Use it

As a Claude skill: add this folder as a skill, then give Claude your work history and a job description.

On its own:

    npm install docx
    node scripts/cv_template.js my_cv.docx

Edit only the DATA block in `scripts/cv_template.js`. All names and details in the template and `example_output.docx` are fictional.
