# Who sees the instructor view

The workbook has a **Staff** tab. Anyone whose email is listed there gets the instructor view when they sign in to the studio. Everyone else is a student.

**Staff see:**
- "Signed in with instructor access" and a link to the class activity dashboard
- The class activity dashboard: every student, their progress, quiz scores, maps and submissions
- Feedback boxes for each student's maps
- Instructor settings at the bottom of the home page (reference map setting and due dates)

**Students see:**
- Their own work only
- No dashboard link and no settings section
- If they type the dashboard address by hand, they get "Instructor only"

The check also happens inside the Excel script. A student who tries to request class data gets "Instructor only" back, even if they edit the page.

## Adding the professor or a TA
1. Open the workbook and go to the **Staff** tab.
2. Type their school email in the Email column. Name and Role (Professor, TA) are optional.
3. They sign up in the studio like a student (same class code). Next time they sign in, they see the instructor view.

Staff don't show up in the class list on the dashboard.
