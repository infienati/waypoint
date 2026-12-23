# Learning Pathway Planner

A web tool that helps users plan their learning. Users can browse programmes, follow a step-by-step guide to the competencies and proficiency levels that fit their role, pick a ready-made pathway, read worked case studies, and build their own training pathway to save as a PDF.

Developed by **Sufiana Safiena**.

> **Please note: the data in this repository is mock data.** The programmes, codes, class dates, contact names and emails, links, Job Functions, competencies, steps, and case studies in `private/dataset.xlsx` are invented for demonstration. The logo is a placeholder shape. They do not describe real programmes or a real competency framework. You can replace them with your own data, as long as you keep the same structure (see [What to change to make it yours](#what-to-change-to-make-it-yours)).

---

## Why this tool exists

Training plans are often shared as long documents or spreadsheets. Users have to work out for themselves which programmes fit their work, their level, and the skills they want to build. This tool turns that information into a simple website, so users can:

- **find programmes quickly**, by searching, filtering, or browsing by level or competency
- **understand what they need**, by following the path from their Job Function, to the competencies it needs, to their proficiency level
- **learn from examples**, through case studies of users at different levels
- **start from a ready-made list**, using preset pathways by role band or by skill
- **plan and share**, by building a personal pathway, ordering it by level or run date, and exporting it as a PDF to discuss with their manager

The content lives in one Excel file, so programme owners can keep it up to date without editing any code.

---

## What the tool does

| Page | What users can do |
|---|---|
| **Home** | Browse every active programme. Search by name, filter by level, role band, modality, and core value, filter by competency, and sort by level, competency, or A to Z. Open any programme for its overview, learning outcomes, outline, upcoming run dates, person in charge, and link. |
| **How to use** | Follow the steps. Tick the Job Functions that match their work, see the competencies those functions need, find their proficiency level, and jump to matching programmes. |
| **Case studies** | Read three worked examples, each with a short story, the answers to the guide's questions, and the matching programmes. |
| **Preset pathways** | Pick a ready-made list of programmes by role band (for example, middle managers) or by skill (for example, written communication). Each preset can link to a playlist. |
| **Competency and level matrix** | See every programme against every competency at a glance. This view is intended for HR and programme owners. |
| **My pathway** | Collect programmes and see them as a journey in stages. Order them by level, by next run date, or in their own order. Add their name and organisation, and export a PDF in the same layout. |

Nothing a user types is stored or sent anywhere. The name and organisation are only used for the PDF. The site has a light mode and a dark mode, both in black, white, and grey.

---

## Files

| File or folder | What it is |
|---|---|
| `index.html` | The page itself |
| `app.js` | The page's code. The few details you need to change are at the top, under "SETTINGS". |
| `styles.css` | The page's look. All the colours are set in the section called "COLOUR SYSTEM". |
| `logo.svg` | A placeholder logo. Replace it with your own `logo.svg`, or delete it and add a `logo.png`. |
| `site-data.js` | The content the site shows, made from the Excel file. Do not edit it by hand. |
| `private/dataset.xlsx` | **All the content.** This is the file you edit. |
| `private/dataset-template.xlsx` | An almost empty copy, with one example row on each sheet, for starting a new dataset |
| `private/make-site-data.html` | A small page that turns `dataset.xlsx` into `site-data.js` in your browser |
| `build-site.js`, `package.json` | Does the same job automatically: `npm run build` makes `site-data.js` and puts the public files in `dist/` |
| `vendor/` | Local copies of two open-source libraries: SheetJS reads the Excel file, and jsPDF makes the PDF |
| `web.config` | Settings for Windows (IIS) servers only. It blocks Excel files and the `private` folder. Other servers ignore it. |
| `README.md` | This file |

This is a **static website**. It has no database, no login, and no server code, so it can be hosted on almost any web server.

---

## What to change to make it yours

The tool already works with the mock data, so you can open it and try it first. To use it for real, work through these steps in order. Only steps 1 to 4 are needed.

### 1. Put your own content in the Excel file

Start from `private/dataset-template.xlsx`. Save a copy of it as `private/dataset.xlsx`, replacing the mock file. Each sheet has one example row that shows you what to type, and the `Column Guide` sheet explains every column. Fill in the sheets in this order, because the later sheets use names from the earlier ones:

1. `Guide - Proficiency Levels`: your levels, and the job grades that go with each one.
2. `Guide - Job Functions`: the kinds of work your people do.
3. `Guide - Competency Map`: your competencies, and which functions need them.
4. `Programme Index`: your programmes, with one row for each.
5. `Run Sessions`: your class dates. You can leave this empty if you have none yet.
6. `Guide - Skill Presets`, `Guide - Steps`, and `Guide - Case Studies`: your skill lists, steps, and examples.

Replace or delete the example rows when you are done. See [Using your own data](#using-your-own-data) for what goes in each column.

### 2. Change the settings

Open `app.js` in a text editor, such as Notepad. Near the top is a part called `SETTINGS`. Change the words between the quotation marks, and keep the quotation marks and commas.

| Setting | What it changes |
|---|---|
| `toolName` | The tool's name at the top of the page, in the browser tab, in the footer, on the PDF, and in the subject of the contact emails |
| `team` | The team name in the footer and on the PDF |
| `organisation` | The organisation name in the footer, in the copyright line, and on the PDF |
| `contactEmailName` and `contactEmailDomain` | The email address behind the "General enquiries" and "Report bug" buttons. It is in two parts to keep it away from robots that collect emails. For `training@mycompany.com`, enter `training` and `mycompany.com`. |
| `lmsHomeUrl` | Where the "Visit LMS" button goes, when a programme has no link of its own |

**The contact buttons and the LMS links do not lead anywhere real until you change them.** The link for each programme is in the `Listings` column of the Excel file, and the playlist links are in the `LMS Playlist` columns.

### 3. Update the site's data

The site does not read the Excel file directly, so your changes will not show until you do this. Choose one way:

- **Without installing anything:** open `private/make-site-data.html` in your browser and choose your Excel file. Your browser saves a new `site-data.js`. Move it into the main folder, beside `index.html`, and replace the old one.
- **With Node.js:** run `npm run build` in the folder. The finished site is in the `dist` folder.

Do this again every time you change the Excel file.

### 4. Check it, then put it online

Open the site with `?check` at the end of the address, and fix anything the "Data check" box lists. Then follow [On a web server](#on-a-web-server).

### Optional changes

| To change | Where |
|---|---|
| The logo | Replace `logo.svg` with your own file of the same name. To use a PNG, delete `logo.svg` and add `logo.png`. |
| The words on the home page | `index.html` |
| The word "LMS" | Find and replace it in `app.js`, but leave the names `LMS_HOME_URL`, `LMS Playlist`, and `LMS Playlist link` as they are. |
| The short descriptions of competencies, role bands, and skills | The part called `WORDING` in `app.js`. A name in `WORDING` must match the name in the Excel file. If you leave a name out, the site shows a standard description. |
| The colours | The section called "COLOUR SYSTEM" in `styles.css` |
| The roundness of the shapes | `--pill` and `--round` near the top of `styles.css` |

---

## Running it

### On your own computer

Double-click `index.html`. The site works straight from the folder.

To run it the way a server does, run this in the folder, then go to `http://localhost:8000` in your browser:

```
python -m http.server 8000
```

### On a web server

There are two ways. Both keep the Excel file away from visitors.

- **Automatic:** run `npm run build`, and serve the `dist/` folder it makes. It needs Node.js, and nothing else to install. If the Excel file is missing or broken, the build stops with a clear message.
- **By hand:** upload everything **except the `private` folder**, keeping the same structure.

> **Using GitHub Pages?** Do not publish this whole repository with your real data in it, because visitors could then open the Excel file in the `private` folder. Publish only the contents of `dist`.

Also check that:

- The server allows the site's own scripts to run (`app.js`, `site-data.js`, and the files in `vendor/`).
- Visitors can reach Google Fonts. If they cannot, the site uses the computer's standard font and still works.

---

## Using your own data

1. Edit `private/dataset.xlsx`, or start from `private/dataset-template.xlsx`. **Keep the same file name, sheet names, and column headings**, because the tool finds the content by those names. Column order does not matter, and you can add extra columns or sheets, which the tool will ignore.
2. Turn it into `site-data.js`. Either open `private/make-site-data.html` in your browser and pick the file, or run `npm run build`.
3. Open the site with `?check` at the end of the address, for example `http://localhost:8000/?check`. A "Data check" box lists any name, date, or email that did not match, so you can fix it. Visitors using the normal address never see it.

> **Do not put real data in a public repository.** The `private` folder keeps the Excel file off the website, but everyone who can see the repository can open it. Emails in `site-data.js` are encoded so that robots cannot collect them easily, but this is not encryption.

### The sheets

| Sheet | What it controls |
|---|---|
| `Read Me`, `Column Guide`, `Dropdown Lists` | Help for the person editing the file. The site does not use them. |
| `Programme Index` | One row per programme. This drives the catalogue, presets, matrix, case studies, and programme details. |
| `Run Sessions` | Optional. The class dates: one row per session, or one row per class. |
| `Guide - Steps` | The steps and tip at the top of How to use. |
| `Guide - Job Functions` | The Job Function cards and their Areas of Work. You can replace these with your own functions. |
| `Guide - Competency Map` | Which competencies are critical or relevant for each function. |
| `Guide - Skill Presets` | Each skill preset's display name, description, playlist link, and order. |
| `Guide - Proficiency Levels` | The level names, designations, work areas, and the role band preset names, descriptions, and playlist links. |
| `Guide - Case Studies` | The case studies. |

### `Programme Index` columns

| Column | What to enter |
|---|---|
| Code | A unique code for the programme. |
| Programme | The programme title. |
| Modality | For example `Classroom`, `Virtual Classroom`, `Digital Learning`, `Paid E-Learning`, or `Milestone`. |
| Duration | Free text, for example `1 day`. |
| Status | `Active` or `Revamping` to show it. `Discontinued` or `In-house` to hide it. |
| Competency Levels Mapped | For example `Level 2: Intermediate, Level 3: Proficient`. Leave it empty to hide a programme that is not ready yet. |
| Core Values Mapped | Comma-separated core values. |
| Functional Competencies Mapped | Comma-separated competency names. |
| Level per Competency | The level for each competency, for example `Creative Thinking: 3; Strategic Thinking: 2`. |
| Critical Competencies Mapped | Shown in the programme details. |
| Relevant Competencies Mapped | Shown in the programme details. |
| Recommended For | Comma-separated role bands, matching the designations in `Guide - Proficiency Levels`. |
| Remarks | For example `New` or `By nomination only`. Shown when there is no link. |
| Listings | The link to the programme page. |
| Upcoming Run Dates | Optional. Extra start dates that are not in `Run Sessions`, for example `14 Jan 2027; 18 Mar 2027`. |
| Description | The overview. A blank line starts a new paragraph. |
| Learning Outcomes | One outcome per line. |
| Outline | A blank line starts a new block. Lines starting with `-` become bullet points. |
| Skills | Comma-separated skill names. Each skill becomes a preset pathway. |
| Person In-charge | Optional. The person who looks after the programme. |
| Person Email | Optional. Their email. The site shows it partly hidden, for example `a*****@example.com`, with a Contact button. |

### `Run Sessions` columns

The site uses `Class Code`, `Class Status`, `Class Start Date`, `Session Date`, and `Session Type`, and ignores the rest. The part of the class code before the dash must match the end of a programme code, so class `C301-27001` belongs to `MOCK-C301`. Cancelled classes, and runs that have already started, are hidden.

The mock dates run from January 2027 to December 2028. After that, the programmes show "Run dates on LMS" until you add new dates.

### Rules to keep the tool working

- **Spell names the same way everywhere.** A competency, Job Function, or role band must be written the same in every sheet and column where it appears.
- **Use semicolons in the Guide - Competency Map and case study columns**, because some names contain commas.
- **When you add a competency to a programme**, add it to both `Functional Competencies Mapped` and `Level per Competency`.
- **New names appear on their own.** A new competency, skill, modality, or role band shows on the site without any code change, with a default marker and description.
- **Do not rename the file, the sheets, or the column headings**, and keep saving the file as `.xlsx`. If you need to rename something, the code in `app.js` must be updated to match.

---

## Troubleshooting

| What you see | What to check |
|---|---|
| The page stays on "Loading the programme catalogue…" | Check that every file was uploaded, then press Ctrl and F5. If a box appears after about 15 seconds, the server is blocking `app.js`. Ask your ICT team to allow the site's own scripts. |
| "Could not load the spreadsheet reader" | The `vendor/` folder is missing, and the backup online sources are blocked. Upload the `vendor/` folder. |
| "Could not load site-data.js" | Check that `site-data.js` is beside `index.html`, with exactly that name. If it is missing, make it as described in [Using your own data](#using-your-own-data). |
| "THE SITE WAS NOT UPDATED" when building | The Excel file could not be read. The message says why. |

To see the exact cause of a problem, press F12, open the Console tab, and reload the page.

---

## Third-party software

- [SheetJS Community Edition](https://sheetjs.com) 0.18.5, Apache 2.0 licence, in `vendor/`
- [jsPDF](https://github.com/parallax/jsPDF) 3.0.2, MIT licence, in `vendor/`
- [IBM Plex Sans](https://www.ibm.com/plex/), SIL Open Font Licence 1.1, from Google Fonts

---

## Contact

For questions or bug reports, contact me, and be nice. Or else, I will bite you. 
