# Concept Map Studio

A concept mapping studio for MGMT 400 Organization Theory at UND. Students learn each of
Morgan's metaphors, build concept maps with a coach that teaches the CmapTools method,
review their maps, and practice with the class review questions. No Claude or Google
account is needed. Students sign up once with their name, school email, the class code
and a PIN they make.

Everything a student does goes into one Google Sheet that only the professor can open.

```
Student's browser  -->  website (docs/)  -->  Apps Script web app  -->  Google Sheet
```

## What is in this repo

| Folder | What it is |
| --- | --- |
| `apps-script/Code.gs` | The Sheet API. Paste it into the Sheet's Apps Script editor. |
| `docs/` | The website. One HTML file and `config.js`, no build step. GitHub Pages serves this folder. |
| `test/` | A local stand-in for the Sheet, used for testing only. |

## Setup (about 10 minutes)

### 1. Make the Sheet
1. Make a new blank Google Sheet in the professor's Google account. Name it
   "MGMT 400 Concept Map Studio".
2. **Extensions > Apps Script.** Delete what's there, paste all of `apps-script/Code.gs`, save.
3. Pick **setup** in the function menu and click **Run**. Approve the permissions.
   This builds the tabs.
4. Back in the Sheet, open **Settings** and change the class code. Students type it
   once when they sign up.

### 2. Turn on the web app
1. In Apps Script, **Deploy > New deployment > Web app**.
2. Execute as: **Me**. Who has access: **Anyone**.
3. Click **Deploy** and copy the Web app URL. It ends in `/exec`.

### 3. Connect the website
1. Paste the URL into `docs/config.js` between the quotes.
2. In the GitHub repo, **Settings > Pages**, deploy from the `main` branch, `/docs` folder.
3. Share the Pages link and the class code with students.

If you change `Code.gs` later, use **Deploy > Manage deployments > Edit > New version**
so the URL stays the same.

## The Sheet is the professor's dashboard

| Tab | What it shows |
| --- | --- |
| Students | One row per student: joined, last active, visits, minutes, and for every metaphor the map strength, best quiz score and when they submitted. |
| Activity | Every sign-up, sign-in, guide, map, review, quiz, export and submission with a time stamp. |
| Submissions | Every submitted map with its strength, levels, cross-links, how many links read as clear sentences, the focus question and every sentence in the map. |
| Feedback | Type a student's email, pick the metaphor and write a note. The student sees it the next time they open the studio. |
| Due Dates | A date for each metaphor. Students see it on the home page and in the map coach. |
| Settings | Class code, which email endings can sign up (`@und.edu`), and the reference map setting: `after` (unlocks at 70%), `concepts` (always hidden) or `open`. |

`Auth` and `Saves` are hidden tabs the app needs. PINs are never stored, only a salted
hash. Leave those two tabs alone.

## Privacy

The Sheet holds student names, school emails, scores and work, which are education
records. Keep it in the professor's UND Google account, share it with no one else, and
check with the department about FERPA before using it with a class.

## Testing locally

```
node test/mock-server.js
```

Then open http://localhost:8787. The mock acts like the Sheet with the class code `CHANGE-ME`.
