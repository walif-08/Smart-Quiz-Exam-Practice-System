# Smart Quiz & Exam Practice System

An offline-capable, responsive Windows desktop educational quiz and exam system built with **Electron.js**, **HTML5**, **CSS3**, **Vanilla JavaScript**, **Node.js**, **JSON** local storage, and **SheetJS (XLSX)**.

## Features

- **Class 1 to Class 10 Curriculum**:
  - **Class 1–5 (Primary Level)**: Bangla, English, Mathematics, Primary Science, Bangladesh and Global Studies, Religion and Moral Education, Physical Education, Arts and Crafts.
  - **Class 6–8 (Secondary Level)**: Bangla, English, Mathematics, Science, Bangladesh and Global Studies, ICT, Religion and Moral Education, Agriculture Studies, Physical Education and Health, Arts and Crafts.
  - **Class 9–10 (Group Selection)**: Dynamic stream selection across **Science**, **Commerce / Business Studies**, and **Arts / Humanities** with exact group-wise subject lists.
- **First-Time Admin Setup, Login & Student Self-Registration**: Create an administrator account on first launch; students can sign in or create an account by selecting Class 1–10 (and Science/Commerce/Arts for Class 9–10).
- **Admin Panel**:
  - **Dashboard**: Live counts for Classes, Groups, Subjects, Students, Questions, Exams, plus Class 1–10 and Group stream breakdowns.
  - **Class Management**: Add, edit, delete classes, enable/disable group streams, preview class-wise subjects, or sync the default Class 1–10 curriculum.
  - **Group Management**: Add, edit, delete groups (Science, Commerce, Arts, or custom streams) and assign subjects per class and group.
  - **Subject Management**: Filter by class/group; add, edit, delete, and assign subjects to specific classes and groups.
  - **Student Management**: Add/edit/delete students, assign classes & Class 9–10 groups, reset passwords, search/filter, and view exam histories.
  - **Question Bank, Excel Import, Exams, Results, Performance & Backup/Restore**.
- **Student Portal**:
  - **Classes & Subjects Explorer**: Select any class (Class 1–10) and group (Science/Commerce/Arts for Class 9–10) to view only assigned subjects and update active enrollment.
  - Timed examination interface, instant results, performance charts, and profile view.
- **Responsive Mobile-Friendly Layout**: Collapsible drawer sidebar and responsive grids for desktop, tablet, and narrow windows.

## Commands

```bash
npm install
npm start
npm run build
```

- `npm start`: Launch the application in development mode.
- `npm run build`: Build the Windows `.exe` installer in `dist/` using Electron Builder.

## Local Data Storage

All application data is stored outside the source directory inside Electron's `userData` folder (`%APPDATA%\smart-quiz-exam\data\`) across:
- `students.json`
- `classes.json`
- `subjects.json`
- `questions.json`
- `exams.json`
- `attempts.json`
- `settings.json`

## AI MCQ Generation Configuration

Set these environment variables before starting the application:

```text
AI_API_KEY=your-provider-api-key
AI_API_URL=https://api.openai.com/v1/chat/completions
AI_MODEL=gpt-4o-mini
AI_PROVIDER=OpenAI-compatible
```

AI generation requires a textbook record marked **Verified** for the selected class and subject. Generated questions are previewed before they are saved, and duplicate questions are skipped permanently.

## Excel Import Template

A ready-to-use template is included at `assets/sample-questions-template.xlsx` (and can also be downloaded from the **Import Questions** page) with columns:

`question | option_a | option_b | option_c | option_d | correct_option | marks | explanation`
