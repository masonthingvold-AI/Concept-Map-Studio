# Concept Map Studio

A concept map studio for MGMT 400 Organization Theory at UND, built around the seven metaphors in Morgan's *Images of Organization*. Students learn each metaphor, build their own concept map, walk through a review of every connection, and practice with the class review questions. The professor sees who is using it and how they're doing.

Built by Mason Thingvold.

## How it works

- **The site** is one web page in `docs/`, hosted free on GitHub Pages.
- **The data** lives in an Excel workbook in the instructor's OneDrive. Nothing about students is stored in this repo.
- **The connection** is a Power Automate flow. The page sends a request, the flow runs an Office Script inside the workbook, and the script sends back the answer.

Students sign up once with their school email, the class code and a PIN. After that they sign in from any computer or phone.

## Who sees what

Anyone listed on the workbook's **Staff** tab gets the instructor view: the class activity dashboard, feedback on each student's map, and the settings for due dates and reference maps. Everyone else only sees their own work. See `microsoft/STAFF.md`.

## Setting it up for a new semester or a new instructor

1. Upload `microsoft/MGMT 400 Concept Map Studio.xlsx` to OneDrive.
2. Open it in Excel for the web. Go to Automate, New Script, paste in `microsoft/StudioAPI.ts` and save.
3. On the **Settings** tab, change the class code. Don't reuse an old one.
4. On the **Staff** tab, add the professor's and TAs' emails.
5. In Power Automate, make a flow with three steps:
   - **When an HTTP request is received** (who can trigger: Anyone)
   - **Excel Online (Business), Run script**: pick the workbook and the script, and set `request` to the expression `string(triggerBody())`
   - **Response**: status 200, headers `Content-Type: application/json` and `Access-Control-Allow-Origin: *`, body set to the Run script **result**
6. Save the flow, copy its HTTP URL and put it in `docs/config.js` as `apiUrl`.

The HTTP trigger is a premium Power Automate feature. Each request takes about 10 to 25 seconds because Excel opens the workbook every time.

## Folders

- `docs/` the site (GitHub Pages serves this folder)
- `microsoft/` the workbook template, the Office Script and the staff how-to
- `google/` an alternate backend using Google Sheets and Apps Script, if a class uses Google instead
