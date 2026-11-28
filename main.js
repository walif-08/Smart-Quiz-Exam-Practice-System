const { app, BrowserWindow, ipcMain, dialog, Menu, shell } = require('electron');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');

const StorageService = require('./services/storage');
const AuthService = require('./services/auth-service');
const ExamService = require('./services/exam-service');
const ResultService = require('./services/result-service');
const BackupService = require('./services/backup-service');
const CurriculumService = require('./services/curriculum-service');
const PracticeService = require('./services/practice-service');
const AiQuestionService = require('./services/ai-service');
const DuplicateService = require('./services/duplicate-service');

if (process.env.SCHOOL_USER_DATA) {
  app.setPath('userData', path.resolve(process.env.SCHOOL_USER_DATA));
}

let mainWindow = null;
let storage = null;
let authService = null;
let examService = null;
let resultService = null;
let backupService = null;
let curriculumService = null;
let practiceService = null;
let aiQuestionService = null;
let duplicateService = null;

// Authoritative session token stored in main process
let currentSessionToken = null;

function requireAuth() {
  const user = authService.validateSession(currentSessionToken);
  if (!user) {
    currentSessionToken = null;
    throw new Error('Authentication required or session expired. Please sign in again.');
  }
  return user;
}

function requireAdmin() {
  const user = requireAuth();
  if (user.role !== 'admin') {
    throw new Error('Access denied. Administrator privileges required.');
  }
  return user;
}

function requireStudent() {
  const user = requireAuth();
  if (user.role !== 'student') {
    throw new Error('Access denied. Student account required.');
  }
  return user;
}

function handle(channel, fn) {
  ipcMain.handle(channel, async (event, ...args) => {
    try {
      const data = await fn(event, ...args);
      return { ok: true, data };
    } catch (err) {
      return { ok: false, error: err && err.message ? err.message : String(err) };
    }
  });
}

function createWindow() {
  const isProd = app.isPackaged;

  mainWindow = new BrowserWindow({
    width: 1280,
    height: 820,
    minWidth: 1024,
    minHeight: 700,
    title: 'Smart Quiz & Exam Practice System',
    icon: path.join(__dirname, 'assets', 'icon.png'),
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      nodeIntegration: false,
      contextIsolation: true,
      sandbox: true,
      devTools: !isProd
    }
  });

  if (isProd) {
    Menu.setApplicationMenu(null);
  } else {
    const devMenu = Menu.buildFromTemplate([
      {
        label: 'View',
        submenu: [
          { role: 'reload' },
          { role: 'toggleDevTools' }
        ]
      }
    ]);
    Menu.setApplicationMenu(devMenu);
  }

  mainWindow.loadFile(path.join(__dirname, 'index.html'));

  // Prevent unexpected navigation or new windows
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  mainWindow.webContents.on('will-navigate', (event, url) => {
    const fileUrl = `file:///${path.join(__dirname, 'index.html').replace(/\\/g, '/')}`;
    if (!url.startsWith(fileUrl)) {
      event.preventDefault();
    }
  });

  // Production DevTools / Inspect Element deterrent
  if (isProd) {
    mainWindow.webContents.on('before-input-event', (event, input) => {
      const key = (input.key || '').toLowerCase();
      const ctrlOrCmd = input.control || input.meta;
      if (
        key === 'f12' ||
        (ctrlOrCmd && input.shift && ['i', 'j', 'c'].includes(key)) ||
        (ctrlOrCmd && key === 'u')
      ) {
        event.preventDefault();
      }
    });

    mainWindow.webContents.on('context-menu', (event) => {
      event.preventDefault();
    });
  }
}

function mcqGenerationStatus(payload = {}) {
  const classId = String(payload.classId || '').trim();
  const subjectId = String(payload.subjectId || '').trim();
  const chapterId = String(payload.chapterId || '').trim();
  const questions = storage.read('questions').filter((q) =>
    q.classId === classId &&
    q.subjectId === subjectId &&
    q.chapterId === chapterId &&
    (q.questionType || 'mcq') === 'mcq'
  );
  return {
    total: questions.length,
    needed: Math.max(0, 40 - questions.length)
  };
}

function normalizeDuplicateText(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[০-৯]/g, (digit) => String('০১২৩৪৫৬৭৮৯'.indexOf(digit)))
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function registerIpcHandlers() {
  handle('database:getStatus', () => {
    requireAuth();
    return {
      schemaVersion: (storage.read('settings').schemaVersion || 1),
      migration: storage.lastMigrationReport || null,
      validation: storage.validateDatabase()
    };
  });

  // ---------------- AUTH ----------------
  handle('auth:isFirstRun', () => authService.isFirstRun());

  handle('auth:setupAdmin', (_e, payload) => {
    const res = authService.setupAdmin(payload || {});
    currentSessionToken = res.token;
    return res.user;
  });

  handle('auth:login', (_e, payload) => {
    const res = authService.login(payload || {});
    currentSessionToken = res.token;
    return res.user;
  });

  handle('auth:register', (_e, payload) => authService.registerPublicUser(payload || {}));

  handle('auth:registerStudent', (_e, payload) =>
    authService.registerPublicUser({ ...(payload || {}), role: 'student' })
  );

  handle('auth:verifyEmail', (_e, payload) => authService.verifyEmail(payload || {}));

  handle('auth:resendVerification', (_e, email) => authService.resendVerificationCode(email));

  handle('auth:requestPasswordReset', (_e, email) => authService.requestPasswordReset(email));

  handle('auth:resetPasswordWithCode', (_e, payload) =>
    authService.resetPasswordWithCode(payload || {})
  );

  handle('auth:getOutbox', (_e, email) => authService.getOutboxForEmail(email));

  handle('auth:getPublicCurriculum', () => {
    const classes = storage.read('classes').sort((a, b) => (a.order ?? 999) - (b.order ?? 999) || a.name.localeCompare(b.name));
    const groups = storage.read('groups');
    const subjects = storage.read('subjects');
    return { classes, groups, subjects };
  });

  handle('auth:logout', () => {
    authService.logout(currentSessionToken);
    currentSessionToken = null;
    return true;
  });

  handle('auth:getSession', () => {
    if (currentSessionToken) {
      const user = authService.validateSession(currentSessionToken);
      if (user) return user;
      currentSessionToken = null;
    }
    const remembered = authService.getRememberedSession();
    if (remembered) {
      currentSessionToken = remembered.token;
      return remembered.user;
    }
    return null;
  });

  handle('auth:updateProfile', (_e, payload) => {
    const user = requireAuth();
    return authService.updateOwnProfile(user.id, payload || {});
  });

  handle('auth:changePassword', (_e, payload) => {
    const user = requireAuth();
    return authService.changeOwnPassword(user.id, payload || {});
  });

  handle('auth:changeAdminPassword', (_e, payload) => {
    const user = requireAdmin();
    return authService.changeOwnPassword(user.id, payload || {});
  });

  // ---------------- DASHBOARD ----------------
  handle('admin:getDashboard', () => {
    requireAdmin();
    const users = storage.read('users').filter((u) => u.role === 'admin' || u.role === 'student');
    const students = users.filter((u) => u.role === 'student');
    const classes = storage.read('classes').sort((a, b) => (a.order ?? 999) - (b.order ?? 999) || a.name.localeCompare(b.name));
    const groups = storage.read('groups');
    const subjects = storage.read('subjects');
    const chapters = storage.read('chapters');
    const questions = storage.read('questions');
    const exams = storage.read('exams');
    const allResults = resultService.getAllResults();
    const overview = resultService.getAdminPerformanceOverview();

    const classMap = new Map(classes.map((c) => [c.id, c.name]));
    const groupMap = new Map(groups.map((g) => [g.id, g.name]));

    const recentRegistrations = [...users]
      .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt))
      .slice(0, 6)
      .map((u) => ({
        id: u.id,
        code: u.studentCode || '-',
        fullName: u.fullName,
        role: u.role,
        className: u.classId ? (classMap.get(u.classId) || 'Unassigned') : '-',
        groupName: u.groupId ? (groupMap.get(u.groupId) || '-') : '-',
        status: u.status,
        emailVerified: Boolean(u.emailVerified),
        createdAt: u.createdAt
      }));

    const classBreakdown = classes.map((c) => ({
      id: c.id,
      name: c.name,
      level: c.level || (c.hasGroups ? 'Group Selection' : 'General'),
      hasGroups: Boolean(c.hasGroups),
      studentCount: students.filter((s) => s.classId === c.id).length,
      subjectCount: subjects.filter((s) => s.classId === c.id).length
    }));

    const groupBreakdown = groups.map((g) => ({
      id: g.id,
      name: g.name,
      studentCount: students.filter((s) => s.groupId === g.id).length,
      subjectCount: subjects.filter((s) => Array.isArray(s.groupIds) && s.groupIds.includes(g.id)).length
    }));

    return {
      stats: {
        totalUsers: users.length,
        totalStudents: students.length,
        totalClasses: classes.length,
        totalGroups: groups.length,
        totalSubjects: subjects.length,
        totalChapters: chapters.length,
        totalQuestions: questions.length,
        totalExams: exams.length,
        totalAttempts: allResults.length
      },
      classBreakdown,
      groupBreakdown,
      recentAttempts: allResults.slice(0, 6),
      recentRegistrations,
      topStudents: overview.studentSummaries.slice(0, 5),
      recentResults: allResults.slice(0, 5)
    };
  });

  handle('student:getDashboard', () => {
    const student = requireStudent();
    const classes = storage.read('classes').sort((a, b) => (a.order ?? 999) - (b.order ?? 999) || a.name.localeCompare(b.name));
    const groups = storage.read('groups');
    const cls = classes.find((c) => c.id === student.classId);
    const grp = student.groupId ? groups.find((g) => g.id === student.groupId) : null;

    let subjects = storage.read('subjects').filter((s) => s.classId === student.classId);
    if (cls && cls.hasGroups) {
      if (student.groupId) {
        subjects = subjects.filter(
          (s) => !Array.isArray(s.groupIds) || s.groupIds.length === 0 || s.groupIds.includes(student.groupId)
        );
      } else {
        subjects = [];
      }
    }

    const questions = storage.read('questions');
    const subjectIdsSet = new Set(subjects.map((s) => s.id));
    const exams = storage.read('exams').filter(
      (e) => e.classId === student.classId && e.status === 'Active' && (!cls?.hasGroups || subjectIdsSet.has(e.subjectId))
    );
    const attempts = storage.read('attempts').filter((a) => a.studentId === student.id);
    const performance = resultService.getStudentPerformance(student.id);

    const activeAttempt = examService.getActiveAttemptForStudent(student.id);

    const enrichedSubjects = subjects.map((s) => {
      const qCount = questions.filter((q) => q.classId === student.classId && q.subjectId === s.id).length;
      const subExams = exams.filter((e) => e.subjectId === s.id);
      return {
        ...s,
        questionCount: qCount,
        examCount: subExams.length
      };
    });

    const availableExams = exams.map((e) => {
      const subj = subjects.find((s) => s.id === e.subjectId);
      const completedCount = attempts.filter(
        (a) => a.examId === e.id && a.status === 'completed'
      ).length;
      const inProgress = attempts.some(
        (a) => a.examId === e.id && a.status === 'in_progress'
      );
      return {
        ...e,
        subjectName: subj ? subj.name : 'Unknown',
        completedAttempts: completedCount,
        hasInProgress: inProgress,
        canTake: inProgress || completedCount < e.maxAttempts
      };
    });

    return {
      student: {
        ...student,
        className: cls ? cls.name : 'Unassigned',
        classHasGroups: Boolean(cls && cls.hasGroups),
        groupName: grp ? grp.name : null
      },
      classes,
      groups,
      subjects: enrichedSubjects,
      availableExams,
      performance,
      hasActiveAttempt: Boolean(activeAttempt)
    };
  });

  handle('subject:getPracticeWorkspace', (_e, payload) => {
    const user = requireAuth();
    const subjectId = typeof payload === 'string' ? payload : (payload && payload.subjectId);
    const filterChapterId = typeof payload === 'object' && payload ? (payload.chapterId || '') : '';
    const filterTopicId = typeof payload === 'object' && payload ? (payload.topicId || '') : '';
    const filterDifficulty = typeof payload === 'object' && payload ? (payload.difficulty || '') : '';
    const filterCategory = typeof payload === 'object' && payload ? (payload.bankCategory || '') : '';

    const subjects = storage.read('subjects');
    const subject = subjects.find((s) => s.id === subjectId);
    if (!subject) throw new Error('Subject not found.');

    const cls = storage.read('classes').find((c) => c.id === subject.classId);
    if (user.role === 'student') {
      if (subject.classId !== user.classId) {
        throw new Error('This subject does not belong to your selected class.');
      }
      if (cls && cls.hasGroups && Array.isArray(subject.groupIds) && subject.groupIds.length > 0) {
        if (!user.groupId || !subject.groupIds.includes(user.groupId)) {
          throw new Error('This subject does not belong to your selected academic group.');
        }
      }
    }

    const allSubjectQuestions = storage.read('questions').filter(
      (q) => q.classId === subject.classId && q.subjectId === subject.id
    );
    const chaptersRaw = storage.read('chapters')
      .filter((c) => c.subjectId === subject.id && c.classId === subject.classId)
      .sort((a, b) => (Number(a.chapterNumber) || 999) - (Number(b.chapterNumber) || 999));
    const topicsRaw = storage.read('topics').filter(
      (t) => t.subjectId === subject.id && t.classId === subject.classId
    );
    const practiceHistory = storage.read('practice_history').filter(
      (h) => h.studentId === user.id && h.subjectId === subject.id
    );

    const chapters = chaptersRaw.map((ch) => {
      const chQs = allSubjectQuestions.filter((q) => q.chapterId === ch.id);
      const chTopics = topicsRaw.filter((t) => t.chapterId === ch.id);
      const mcqCount = chQs.filter((q) => (q.questionType || 'mcq') === 'mcq').length;
      const shortCount = chQs.filter((q) => ['short', 'fill_blank'].includes(q.questionType)).length;
      const diffSet = Array.from(new Set(chQs.map((q) => q.difficulty || 'Easy')));
      const difficultyCounts = {
        Easy: chQs.filter((q) => (q.difficulty || 'Easy') === 'Easy').length,
        Medium: chQs.filter((q) => q.difficulty === 'Medium').length,
        Hard: chQs.filter((q) => q.difficulty === 'Hard').length
      };
      const latestPractice = [...practiceHistory]
        .filter((h) => h.chapterId === ch.id)
        .sort((a, b) => new Date(b.completedAt) - new Date(a.completedAt))[0] || null;

      return {
        ...ch,
        topics: chTopics,
        totalQuestions: chQs.length,
        mcqCount,
        shortCount,
        difficulties: diffSet,
        difficultyCounts,
        minimumMcqCount: 40,
        mcqNeeded: Math.max(0, 40 - mcqCount),
        latestPractice
      };
    });

    let filteredQuestions = allSubjectQuestions;
    if (filterChapterId) {
      filteredQuestions = filteredQuestions.filter((q) => q.chapterId === filterChapterId);
    }
    if (filterTopicId) {
      filteredQuestions = filteredQuestions.filter((q) => q.topicId === filterTopicId);
    }
    if (filterDifficulty) {
      filteredQuestions = filteredQuestions.filter((q) => (q.difficulty || 'Easy') === filterDifficulty);
    }
    if (filterCategory) {
      filteredQuestions = filteredQuestions.filter((q) => (q.bankCategory || 'practice') === filterCategory);
    }

    const exams = storage.read('exams').filter(
      (e) => e.classId === subject.classId && e.subjectId === subject.id && e.status === 'Active'
    );
    const attempts = storage.read('attempts').filter((a) => a.studentId === user.id);

    const mappedExams = exams.map((e) => {
      const completedAttempts = attempts.filter((a) => a.examId === e.id && a.status === 'completed').length;
      const hasInProgress = attempts.some((a) => a.examId === e.id && a.status === 'in_progress');
      const ch = e.chapterId ? chaptersRaw.find((c) => c.id === e.chapterId) : null;
      return {
        ...e,
        chapterTitle: ch ? ch.title : 'All Chapters',
        completedAttempts,
        hasInProgress,
        canTake: hasInProgress || completedAttempts < e.maxAttempts
      };
    });

    const chapterMap = new Map(chaptersRaw.map((c) => [c.id, c.title]));
    const topicMap = new Map(topicsRaw.map((t) => [t.id, t.title]));
    const guideQuestions = filteredQuestions.map((q) => ({
      ...q,
      chapterTitle: q.chapterId ? (chapterMap.get(q.chapterId) || '') : '',
      topicTitle: q.topicId ? (topicMap.get(q.topicId) || '') : ''
    }));

    return {
      subject: {
        ...subject,
        className: cls ? cls.name : ''
      },
      chapters,
      topics: topicsRaw,
      questions: examService.sanitizeQuestionsForStudent(filteredQuestions, null),
      guideQuestions,
      exams: mappedExams,
      practiceHistory
    };
  });

  handle('practice:checkAnswer', (_e, { questionId, answerValue }) => {
    requireAuth();
    const q = storage.read('questions').find((item) => item.id === questionId);
    if (!q) throw new Error('Question not found.');
    const evalRes = examService.evaluateQuestionAnswer(q, answerValue);
    return {
      isCorrect: evalRes.isCorrect,
      status: evalRes.status,
      correctAnswer: evalRes.correctDisplay,
      correctOption: q.correctOption || '',
      optionA: q.optionA || '',
      optionB: q.optionB || '',
      optionC: q.optionC || '',
      optionD: q.optionD || '',
      questionType: q.questionType || 'mcq',
      formula: q.formula || '',
      solutionSteps: q.solutionSteps || '',
      ansK: q.ansK || '',
      ansKh: q.ansKh || '',
      ansG: q.ansG || '',
      ansGh: q.ansGh || '',
      explanation: q.explanation || ''
    };
  });

  handle('practice:saveHistory', (_e, payload = {}) => {
    const user = requireAuth();
    const history = storage.read('practice_history');
    const record = {
      id: storage.generateId('prc'),
      studentId: user.id,
      classId: payload.classId || user.classId || null,
      subjectId: String(payload.subjectId || ''),
      chapterId: payload.chapterId || null,
      topicId: payload.topicId || null,
      totalPracticed: Number(payload.totalPracticed || 0),
      correctCount: Number(payload.correctCount || 0),
      incorrectCount: Number(payload.incorrectCount || 0),
      incorrectQuestionIds: Array.isArray(payload.incorrectQuestionIds) ? payload.incorrectQuestionIds : [],
      completedAt: new Date().toISOString()
    };
    history.push(record);
    storage.write('practice_history', history);
    return record;
  });

  handle('practice:start20', (_e, payload = {}) => {
    const student = requireStudent();
    return practiceService.startPracticeSet(student, payload);
  });

  handle('practice:save20Answer', (_e, { sessionId, questionId, selectedOption }) => {
    const student = requireStudent();
    return practiceService.savePracticeAnswer(student.id, sessionId, questionId, selectedOption);
  });

  handle('practice:submit20', (_e, { sessionId, answers }) => {
    const student = requireStudent();
    return practiceService.submitPracticeSet(student.id, sessionId, answers);
  });

  handle('practice:history20', () => {
    const student = requireStudent();
    return practiceService.getStudentPracticeHistory(student.id);
  });

  handle('questions:removeDuplicates', () => {
    requireAdmin();
    backupService.createAutoBackup('deduplicate_questions');
    const questions = storage.read('questions');
    const seen = new Set();
    const deduped = [];
    let removed = 0;
    for (const q of questions) {
      const key = `${q.classId}::${q.subjectId}::${q.chapterId || ''}::${normalizeDuplicateText(q.question)}`;
      if (seen.has(key)) {
        removed++;
      } else {
        seen.add(key);
        deduped.push(q);
      }
    }
    storage.write('questions', deduped);
    return { removed, remaining: deduped.length };
  });

  handle('questions:setReviewStatus', (_e, { id, reviewStatus, reviewNote = '' }) => {
    requireAdmin();
    const questions = storage.read('questions');
    const idx = questions.findIndex((q) => q.id === id);
    if (idx === -1) throw new Error('Question not found.');
    questions[idx].reviewStatus = reviewStatus;
    questions[idx].reviewNote = String(reviewNote || '').trim();
    questions[idx].updatedAt = new Date().toISOString();
    storage.write('questions', questions);
    return questions[idx];
  });

  handle('nctb:seedClass6Math', () => {
    requireAdmin();
    const indexPath = path.join(__dirname, 'question-bank', 'curriculum-index.json');
    if (fs.existsSync(indexPath)) {
      const index = JSON.parse(fs.readFileSync(indexPath, 'utf8'));
      const class6 = (index.classes || []).find((item) => item.class === 6);
      const mathematics = class6 && (class6.subjects || []).find((item) => item.name === 'Mathematics');
      if (!mathematics || mathematics.chaptersStatus !== 'completed') {
        throw new Error('Class 6 Mathematics chapter data is pending official 2026 NCTB textbook verification.');
      }
    } else {
      throw new Error('NCTB curriculum index is missing.');
    }
    const mathPath = path.join(__dirname, 'question-bank', 'class-06', 'mathematics.json');
    if (!fs.existsSync(mathPath)) {
      throw new Error('Bundled Class 6 Mathematics JSON not found.');
    }
    const data = JSON.parse(fs.readFileSync(mathPath, 'utf8'));
    return importStructuredJsonBank(data);
  });

  handle('nctb:importJsonFile', async () => {
    requireAdmin();
    const { canceled, filePaths } = await dialog.showOpenDialog(mainWindow, {
      title: 'Select Structured NCTB JSON Question Bank',
      properties: ['openFile'],
      filters: [{ name: 'JSON Files', extensions: ['json'] }]
    });
    if (canceled || !filePaths || filePaths.length === 0) {
      return { canceled: true };
    }
    const raw = JSON.parse(fs.readFileSync(filePaths[0], 'utf8'));
    const summary = importStructuredJsonBank(raw);
    return { canceled: false, fileName: path.basename(filePaths[0]), ...summary };
  });

  handle('practice:submitSet', (_e, { subjectId, chapterId = null, questionIds = null, answers = {}, elapsedSeconds = 0 }) => {
    const student = requireStudent();
    const subject = storage.read('subjects').find((s) => s.id === subjectId);
    if (!subject) throw new Error('Subject not found.');
    if (subject.classId !== student.classId) {
      throw new Error('Subject does not match your selected class.');
    }

    let questions = storage.read('questions').filter(
      (q) => q.classId === subject.classId && q.subjectId === subject.id
    );
    if (chapterId) {
      questions = questions.filter((q) => q.chapterId === chapterId);
    }
    if (Array.isArray(questionIds) && questionIds.length > 0) {
      const idSet = new Set(questionIds);
      questions = questions.filter((q) => idSet.has(q.id));
    }
    if (questions.length === 0) {
      throw new Error('No questions available in this selection.');
    }

    const now = Date.now();
    const durationSec = Math.max(0, Number(elapsedSeconds) || 0);
    const attemptId = storage.generateId('att');
    const examId = `practice_${subject.id}`;

    const attempts = storage.read('attempts');
    const attempt = {
      id: attemptId,
      examId,
      studentId: student.id,
      classId: subject.classId,
      subjectId: subject.id,
      questionIds: questions.map((q) => q.id),
      answers: Object.fromEntries(
        Object.entries(answers || {}).map(([k, v]) => [k, typeof v === 'object' && v !== null ? JSON.stringify(v) : v])
      ),
      status: 'in_progress',
      startedAt: new Date(now - durationSec * 1000).toISOString(),
      expiresAt: new Date(now + 60000).toISOString(),
      submittedAt: null,
      result: null
    };
    attempts.push(attempt);
    storage.write('attempts', attempts);

    const studentAnswers = storage.read('student_answers');
    for (const q of questions) {
      const rawAns = attempt.answers[q.id];
      if (rawAns !== undefined && String(rawAns).trim() !== '') {
        studentAnswers.push({
          id: storage.generateId('ans'),
          attemptId,
          examId,
          studentId: student.id,
          questionId: q.id,
          answerText: String(rawAns).trim(),
          updatedAt: new Date().toISOString()
        });
      }
    }
    storage.write('student_answers', studentAnswers);

    const graded = examService.submitAttempt(student.id, attemptId, false);
    const classes = storage.read('classes');
    const cls = classes.find((c) => c.id === subject.classId);

    return {
      ...graded,
      examTitle: `${subject.name} Practice Test`,
      studentName: student.fullName,
      className: cls ? cls.name : '',
      subjectName: subject.name
    };
  });

  handle('student:selectClassGroup', (_e, { classId, groupId }) => {
    const student = requireStudent();
    const classes = storage.read('classes');
    const cls = classes.find((c) => c.id === classId);
    if (!cls) throw new Error('Selected class not found.');

    let cleanGroupId = null;
    if (cls.hasGroups) {
      if (!groupId) {
        throw new Error(`Please select a group (Science, Commerce, or Arts) for ${cls.name}.`);
      }
      const groups = storage.read('groups');
      if (!groups.some((g) => g.id === groupId)) {
        throw new Error('Selected group not found.');
      }
      cleanGroupId = groupId;
    }

    const users = storage.read('users');
    const idx = users.findIndex((s) => s.id === student.id && s.role === 'student');
    if (idx === -1) throw new Error('Student account not found.');

    users[idx].classId = classId;
    users[idx].groupId = cleanGroupId;
    users[idx].updatedAt = new Date().toISOString();
    storage.write('users', users);

    return authService.sanitizeUser(users[idx]);
  });

  handle('curriculum:browse', (_e, { classId, groupId } = {}) => {
    requireAuth();
    const classes = storage.read('classes').sort((a, b) => (a.order ?? 999) - (b.order ?? 999) || a.name.localeCompare(b.name));
    const groups = storage.read('groups');
    const allSubjects = storage.read('subjects');
    const questions = storage.read('questions');

    const selectedClass = classes.find((c) => c.id === classId) || classes[0] || null;
    let subjects = [];
    if (selectedClass) {
      subjects = allSubjects.filter((s) => s.classId === selectedClass.id);
      if (selectedClass.hasGroups) {
        if (groupId) {
          subjects = subjects.filter(
            (s) => !Array.isArray(s.groupIds) || s.groupIds.length === 0 || s.groupIds.includes(groupId)
          );
        } else {
          subjects = [];
        }
      }
    }

    const groupMap = new Map(groups.map((g) => [g.id, g.name]));
    return {
      classes,
      groups,
      selectedClass,
      subjects: subjects.map((s) => ({
        ...s,
        groupNames: (s.groupIds || []).map((gid) => groupMap.get(gid)).filter(Boolean),
        questionCount: questions.filter((q) => q.subjectId === s.id && q.classId === s.classId).length
      }))
    };
  });

  // ---------------- CLASSES ----------------
  handle('classes:list', () => {
    requireAuth();
    const classes = storage.read('classes').sort((a, b) => (a.order ?? 999) - (b.order ?? 999) || a.name.localeCompare(b.name));
    const students = storage.read('users').filter((u) => u.role === 'student');
    const subjects = storage.read('subjects');
    return classes.map((c) => ({
      ...c,
      hasGroups: Boolean(c.hasGroups),
      level: c.level || (c.hasGroups ? 'Group Selection' : 'General'),
      studentCount: students.filter((s) => s.classId === c.id).length,
      subjectCount: subjects.filter((s) => s.classId === c.id).length
    }));
  });

  handle('classes:seedDefault', () => {
    requireAdmin();
    return curriculumService.seedDefaultCurriculum({ seedQuestionsAndExams: true, upgradeGenericStarter: true });
  });

  handle('classes:create', (_e, payload) => {
    requireAdmin();
    const name = String((payload && payload.name) || '').trim();
    const description = String((payload && payload.description) || '').trim();
    const level = String((payload && payload.level) || '').trim() || 'General';
    const hasGroups = Boolean(payload && payload.hasGroups);
    const orderRaw = Number(payload && payload.order);
    if (!name) throw new Error('Class name is required.');

    const classes = storage.read('classes');
    if (classes.some((c) => c.name.toLowerCase() === name.toLowerCase())) {
      throw new Error('A class with this name already exists.');
    }
    const newClass = {
      id: storage.generateId('cls'),
      name,
      level,
      hasGroups,
      order: Number.isFinite(orderRaw) && orderRaw > 0 ? orderRaw : classes.length + 1,
      description,
      createdAt: new Date().toISOString()
    };
    classes.push(newClass);
    storage.write('classes', classes);
    return newClass;
  });

  handle('classes:update', (_e, { id, name, description, level, hasGroups, order }) => {
    requireAdmin();
    const cleanName = String(name || '').trim();
    if (!cleanName) throw new Error('Class name is required.');
    const classes = storage.read('classes');
    const idx = classes.findIndex((c) => c.id === id);
    if (idx === -1) throw new Error('Class not found.');
    if (classes.some((c) => c.id !== id && c.name.toLowerCase() === cleanName.toLowerCase())) {
      throw new Error('Another class with this name already exists.');
    }
    classes[idx] = {
      ...classes[idx],
      name: cleanName,
      level: level !== undefined ? String(level || '').trim() : (classes[idx].level || 'General'),
      hasGroups: hasGroups !== undefined ? Boolean(hasGroups) : Boolean(classes[idx].hasGroups),
      order: order !== undefined && Number.isFinite(Number(order)) ? Number(order) : (classes[idx].order ?? idx + 1),
      description: String(description || '').trim(),
      updatedAt: new Date().toISOString()
    };
    storage.write('classes', classes);
    return classes[idx];
  });

  handle('classes:delete', (_e, id) => {
    requireAdmin();
    const classes = storage.read('classes');
    const students = storage.read('users').filter((u) => u.role === 'student');
    const subjects = storage.read('subjects');
    if (students.some((s) => s.classId === id)) {
      throw new Error('Cannot delete class because students are assigned to it.');
    }
    if (subjects.some((s) => s.classId === id)) {
      throw new Error('Cannot delete class because subjects are assigned to it.');
    }
    backupService.createAutoBackup('delete_class');
    const filtered = classes.filter((c) => c.id !== id);
    storage.write('classes', filtered);
    return true;
  });

  // ---------------- GROUPS ----------------
  handle('groups:list', () => {
    requireAuth();
    const groups = storage.read('groups');
    const students = storage.read('users').filter((u) => u.role === 'student');
    const subjects = storage.read('subjects');
    return groups.map((g) => ({
      ...g,
      studentCount: students.filter((s) => s.groupId === g.id).length,
      subjectCount: subjects.filter((s) => Array.isArray(s.groupIds) && s.groupIds.includes(g.id)).length
    }));
  });

  handle('groups:create', (_e, payload) => {
    requireAdmin();
    const name = String((payload && payload.name) || '').trim();
    const description = String((payload && payload.description) || '').trim();
    if (!name) throw new Error('Group name is required.');
    const groups = storage.read('groups');
    if (groups.some((g) => g.name.toLowerCase() === name.toLowerCase())) {
      throw new Error('A group with this name already exists.');
    }
    const newGroup = {
      id: storage.generateId('grp'),
      key: name.toLowerCase().replace(/[^a-z0-9]+/g, '_'),
      name,
      description,
      createdAt: new Date().toISOString()
    };
    groups.push(newGroup);
    storage.write('groups', groups);
    return newGroup;
  });

  handle('groups:update', (_e, { id, name, description }) => {
    requireAdmin();
    const cleanName = String(name || '').trim();
    if (!cleanName) throw new Error('Group name is required.');
    const groups = storage.read('groups');
    const idx = groups.findIndex((g) => g.id === id);
    if (idx === -1) throw new Error('Group not found.');
    if (groups.some((g) => g.id !== id && g.name.toLowerCase() === cleanName.toLowerCase())) {
      throw new Error('Another group with this name already exists.');
    }
    groups[idx] = {
      ...groups[idx],
      name: cleanName,
      description: String(description || '').trim(),
      updatedAt: new Date().toISOString()
    };
    storage.write('groups', groups);
    return groups[idx];
  });

  handle('groups:delete', (_e, id) => {
    requireAdmin();
    const students = storage.read('users').filter((u) => u.role === 'student');
    if (students.some((s) => s.groupId === id)) {
      throw new Error('Cannot delete group while students are assigned to it. Reassign students first.');
    }
    backupService.createAutoBackup('delete_group');
    const subjects = storage.read('subjects').map((s) => ({
      ...s,
      groupIds: Array.isArray(s.groupIds) ? s.groupIds.filter((gid) => gid !== id) : []
    }));
    storage.write('subjects', subjects);
    const groups = storage.read('groups').filter((g) => g.id !== id);
    storage.write('groups', groups);
    return true;
  });

  handle('groups:assignSubjects', (_e, { classId, groupId, subjectIds }) => {
    requireAdmin();
    if (!classId || !groupId) throw new Error('Class and Group are required.');
    const selectedSet = new Set(Array.isArray(subjectIds) ? subjectIds : []);
    const subjects = storage.read('subjects').map((s) => {
      if (s.classId !== classId) return s;
      const current = new Set(Array.isArray(s.groupIds) ? s.groupIds : []);
      if (selectedSet.has(s.id)) {
        current.add(groupId);
      } else {
        current.delete(groupId);
      }
      return {
        ...s,
        groupIds: Array.from(current),
        updatedAt: new Date().toISOString()
      };
    });
    storage.write('subjects', subjects);
    return true;
  });

  // ---------------- SUBJECTS ----------------
  handle('subjects:list', (_e, filters = {}) => {
    const user = requireAuth();
    let subjects = storage.read('subjects');
    const classesArr = storage.read('classes');
    const groupsArr = storage.read('groups');
    const classObjMap = new Map(classesArr.map((c) => [c.id, c]));
    const groupMap = new Map(groupsArr.map((g) => [g.id, g.name]));

    if (user.role === 'student') {
      subjects = subjects.filter((s) => s.classId === user.classId);
      const stuCls = classObjMap.get(user.classId);
      if (stuCls && stuCls.hasGroups) {
        subjects = user.groupId
          ? subjects.filter((s) => !Array.isArray(s.groupIds) || s.groupIds.length === 0 || s.groupIds.includes(user.groupId))
          : [];
      }
    } else {
      if (filters && filters.classId) {
        subjects = subjects.filter((s) => s.classId === filters.classId);
      }
      if (filters && filters.groupId) {
        subjects = subjects.filter((s) => Array.isArray(s.groupIds) && s.groupIds.includes(filters.groupId));
      }
    }

    const questions = storage.read('questions');
    return subjects.map((s) => {
      const cls = classObjMap.get(s.classId);
      const gIds = Array.isArray(s.groupIds) ? s.groupIds : [];
      return {
        ...s,
        groupIds: gIds,
        groupNames: gIds.map((gid) => groupMap.get(gid)).filter(Boolean),
        className: cls ? cls.name : 'Unknown',
        classHasGroups: Boolean(cls && cls.hasGroups),
        questionCount: questions.filter((q) => q.subjectId === s.id && q.classId === s.classId).length
      };
    });
  });

  handle('subjects:create', (_e, payload) => {
    requireAdmin();
    const name = String((payload && payload.name) || '').trim();
    const classId = String((payload && payload.classId) || '').trim();
    const code = String((payload && payload.code) || '').trim();
    const groupIds = Array.isArray(payload && payload.groupIds) ? payload.groupIds.filter(Boolean) : [];
    if (!name) throw new Error('Subject name is required.');
    if (!classId) throw new Error('Class is required.');

    const classes = storage.read('classes');
    const cls = classes.find((c) => c.id === classId);
    if (!cls) throw new Error('Selected class does not exist.');

    const subjects = storage.read('subjects');
    if (subjects.some((s) => s.classId === classId && s.name.toLowerCase() === name.toLowerCase())) {
      throw new Error('This subject already exists for the selected class.');
    }
    const newSubject = {
      id: storage.generateId('sub'),
      name,
      code,
      classId,
      groupIds: cls.hasGroups ? Array.from(new Set(groupIds)) : [],
      createdAt: new Date().toISOString()
    };
    subjects.push(newSubject);
    storage.write('subjects', subjects);
    return newSubject;
  });

  handle('subjects:update', (_e, { id, name, code, classId, groupIds }) => {
    requireAdmin();
    const cleanName = String(name || '').trim();
    if (!cleanName) throw new Error('Subject name is required.');
    if (!classId) throw new Error('Class is required.');

    const classes = storage.read('classes');
    const cls = classes.find((c) => c.id === classId);
    if (!cls) throw new Error('Selected class does not exist.');

    const subjects = storage.read('subjects');
    const idx = subjects.findIndex((s) => s.id === id);
    if (idx === -1) throw new Error('Subject not found.');
    if (
      subjects.some(
        (s) => s.id !== id && s.classId === classId && s.name.toLowerCase() === cleanName.toLowerCase()
      )
    ) {
      throw new Error('Another subject with this name already exists in this class.');
    }
    const nextGroupIds = cls.hasGroups
      ? (Array.isArray(groupIds) ? Array.from(new Set(groupIds.filter(Boolean))) : (subjects[idx].groupIds || []))
      : [];

    subjects[idx] = {
      ...subjects[idx],
      name: cleanName,
      code: String(code || '').trim(),
      classId,
      groupIds: nextGroupIds,
      updatedAt: new Date().toISOString()
    };
    storage.write('subjects', subjects);
    return subjects[idx];
  });

  handle('subjects:delete', (_e, id) => {
    requireAdmin();
    const questions = storage.read('questions');
    if (questions.some((q) => q.subjectId === id)) {
      throw new Error('Cannot delete subject while questions exist for it.');
    }
    backupService.createAutoBackup('delete_subject');
    const subjects = storage.read('subjects').filter((s) => s.id !== id);
    storage.write('subjects', subjects);
    return true;
  });

  // ---------------- ADMIN USER MANAGEMENT (ALL ROLES) ----------------
  handle('users:list', (_e, filters = {}) => {
    requireAdmin();
    let users = storage.read('users');
    const classes = new Map(storage.read('classes').map((c) => [c.id, c.name]));
    const groups = new Map(storage.read('groups').map((g) => [g.id, g.name]));
    const subjects = new Map(storage.read('subjects').map((s) => [s.id, s.name]));

    if (filters.role) {
      users = users.filter((u) => u.role === filters.role);
    }
    if (filters.status) {
      users = users.filter((u) => u.status === filters.status);
    }
    if (filters.classId) {
      users = users.filter((u) => u.classId === filters.classId);
    }
    if (filters.search) {
      const q = String(filters.search).toLowerCase();
      users = users.filter(
        (u) =>
          (u.fullName || '').toLowerCase().includes(q) ||
          (u.email || '').toLowerCase().includes(q) ||
          (u.username || '').toLowerCase().includes(q) ||
          (u.phone || '').toLowerCase().includes(q)
      );
    }

    return users.map((u) => ({
      ...authService.sanitizeUser(u),
      className: u.classId ? (classes.get(u.classId) || 'Unassigned') : '-',
      groupName: u.groupId ? (groups.get(u.groupId) || '-') : '-'
    }));
  });

  handle('users:create', (_e, payload) => {
    requireAdmin();
    const role = ['admin', 'student'].includes(payload?.role) ? payload.role : 'student';
    const fullName = authService.sanitizeText(payload?.fullName, 80);
    if (!fullName || fullName.length < 2) throw new Error('Full name is required.');
    const email = authService.validateEmail(payload?.email);
    const phone = authService.validatePhone(payload?.phone);
    const username = authService.validateUsername(payload?.username);
    const passwordHash = authService.hashPassword(String(payload?.password || ''));
    const status = ['Active', 'Blocked', 'Inactive'].includes(payload?.status) ? payload.status : 'Active';

    const users = storage.read('users');
    if (users.some((u) => u.username.toLowerCase() === username)) {
      throw new Error('Username already exists.');
    }
    if (users.some((u) => u.email && u.email.toLowerCase() === email)) {
      throw new Error('Email address already exists.');
    }

    const now = new Date().toISOString();
    const newUser = {
      id: storage.generateId(role === 'admin' ? 'adm' : 'stu'),
      fullName,
      email,
      phone,
      username,
      passwordHash,
      role,
      status,
      emailVerified: true,
      createdAt: now,
      updatedAt: now
    };

    if (role === 'student') {
      const classes = storage.read('classes');
      const cls = classes.find((c) => c.id === payload?.classId);
      if (!cls) throw new Error('Assigned class is required for students.');
      if (cls.hasGroups && !payload?.groupId) {
        throw new Error(`Please select a group for ${cls.name}.`);
      }
      const nextNum = users.filter((u) => u.role === 'student').length + 1;
      newUser.studentCode = `STU-${String(nextNum).padStart(4, '0')}`;
      newUser.classId = cls.id;
      newUser.groupId = cls.hasGroups ? payload.groupId : null;
      newUser.rollNumber = authService.sanitizeText(payload?.rollNumber || '', 24);
    }

    users.push(newUser);
    storage.write('users', users);
    return authService.sanitizeUser(newUser);
  });

  handle('users:update', (_e, payload) => {
    const admin = requireAdmin();
    const users = storage.read('users');
    const idx = users.findIndex((u) => u.id === payload?.id);
    if (idx === -1) throw new Error('User not found.');
    const existing = users[idx];

    const fullName = authService.sanitizeText(payload?.fullName ?? existing.fullName, 80);
    if (!fullName || fullName.length < 2) throw new Error('Full name is required.');
    const email = authService.validateEmail(payload?.email ?? existing.email);
    const phone = authService.validatePhone(payload?.phone ?? existing.phone);
    const username = authService.validateUsername(payload?.username ?? existing.username);
    const status = ['Active', 'Blocked', 'Inactive'].includes(payload?.status) ? payload.status : existing.status;

    if (users.some((u) => u.id !== existing.id && u.username.toLowerCase() === username)) {
      throw new Error('Another account already uses this username.');
    }
    if (users.some((u) => u.id !== existing.id && u.email && u.email.toLowerCase() === email)) {
      throw new Error('Another account already uses this email address.');
    }

    if (existing.id === admin.id && status !== 'Active') {
      throw new Error('You cannot block or deactivate your own administrator account.');
    }

    const updated = {
      ...existing,
      fullName,
      email,
      phone,
      username,
      status,
      updatedAt: new Date().toISOString()
    };

    if (existing.role === 'student') {
      const classes = storage.read('classes');
      const cls = classes.find((c) => c.id === (payload?.classId ?? existing.classId));
      if (!cls) throw new Error('Assigned class is required for students.');
      const nextGroupId = payload?.groupId !== undefined ? payload.groupId : existing.groupId;
      if (cls.hasGroups && !nextGroupId) {
        throw new Error(`Please select a group for ${cls.name}.`);
      }
      updated.classId = cls.id;
      updated.groupId = cls.hasGroups ? nextGroupId : null;
      updated.rollNumber = authService.sanitizeText(payload?.rollNumber ?? existing.rollNumber ?? '', 24);
    }

    users[idx] = updated;
    storage.write('users', users);
    if (status !== 'Active') {
      authService.revokeUserSessions(existing.id);
    }
    return authService.sanitizeUser(updated);
  });

  handle('users:setStatus', (_e, { id, status }) => {
    const admin = requireAdmin();
    if (!['Active', 'Blocked', 'Inactive'].includes(status)) {
      throw new Error('Invalid status.');
    }
    if (id === admin.id && status !== 'Active') {
      throw new Error('You cannot block or deactivate your own account.');
    }
    const users = storage.read('users');
    const idx = users.findIndex((u) => u.id === id);
    if (idx === -1) throw new Error('User not found.');
    if (users[idx].role === 'admin' && status !== 'Active') {
      const otherActiveAdmin = users.some((u) => u.id !== id && u.role === 'admin' && u.status === 'Active');
      if (!otherActiveAdmin) throw new Error('Cannot block or deactivate the last active administrator.');
    }
    users[idx].status = status;
    users[idx].updatedAt = new Date().toISOString();
    storage.write('users', users);
    if (status !== 'Active') {
      authService.revokeUserSessions(id);
    }
    return authService.sanitizeUser(users[idx]);
  });

  handle('users:delete', (_e, id) => {
    const admin = requireAdmin();
    if (id === admin.id) throw new Error('You cannot delete your own currently signed-in account.');
    const users = storage.read('users');
    const target = users.find((u) => u.id === id);
    if (!target) throw new Error('User not found.');
    if (target.role === 'admin') {
      const otherActiveAdmin = users.some((u) => u.id !== id && u.role === 'admin' && u.status === 'Active');
      if (!otherActiveAdmin) throw new Error('Cannot delete the last active administrator.');
    }
    backupService.createAutoBackup('delete_user');
    storage.write('users', users.filter((u) => u.id !== id));
    authService.revokeUserSessions(id);
    return true;
  });

  handle('users:resetPassword', (_e, { id, newPassword }) => {
    requireAdmin();
    const users = storage.read('users');
    const idx = users.findIndex((u) => u.id === id);
    if (idx === -1) throw new Error('User not found.');
    users[idx].passwordHash = authService.hashPassword(String(newPassword || ''));
    users[idx].updatedAt = new Date().toISOString();
    storage.write('users', users);
    authService.revokeUserSessions(id);
    return true;
  });

  // ---------------- STUDENTS ----------------
  handle('students:list', (_e, filters = {}) => {
    requireAdmin();
    let students = storage.read('users').filter((u) => u.role === 'student');
    const classes = new Map(storage.read('classes').map((c) => [c.id, c.name]));
    const groups = new Map(storage.read('groups').map((g) => [g.id, g.name]));

    if (filters && filters.classId) {
      students = students.filter((s) => s.classId === filters.classId);
    }
    if (filters && filters.groupId) {
      students = students.filter((s) => s.groupId === filters.groupId);
    }
    if (filters && filters.status) {
      students = students.filter((s) => s.status === filters.status);
    }
    if (filters && filters.search) {
      const q = String(filters.search).toLowerCase();
      students = students.filter(
        (s) =>
          s.fullName.toLowerCase().includes(q) ||
          s.username.toLowerCase().includes(q) ||
          String(s.email || '').toLowerCase().includes(q) ||
          String(s.studentCode || '').toLowerCase().includes(q) ||
          String(s.rollNumber || '').toLowerCase().includes(q)
      );
    }

    return students.map((s) => ({
      id: s.id,
      studentCode: s.studentCode,
      fullName: s.fullName,
      email: s.email || '',
      phone: s.phone || '',
      username: s.username,
      classId: s.classId,
      className: classes.get(s.classId) || 'Unassigned',
      groupId: s.groupId || null,
      groupName: s.groupId ? (groups.get(s.groupId) || '-') : '-',
      rollNumber: s.rollNumber,
      status: s.status,
      emailVerified: Boolean(s.emailVerified),
      createdAt: s.createdAt
    }));
  });

  handle('students:create', (_e, payload) => {
    requireAdmin();
    const users = storage.read('users');
    const nextNum = users.filter((u) => u.role === 'student').length + 1;
    const username = authService.validateUsername(payload?.username);
    const email = payload?.email
      ? authService.validateEmail(payload.email)
      : `${username}@education.local`;
    const phone = payload?.phone
      ? authService.validatePhone(payload.phone)
      : '0000000000';
    const fullName = authService.sanitizeText(payload?.fullName, 80);
    if (!fullName) throw new Error('Full name is required.');
    const classId = String(payload?.classId || '').trim();
    const groupId = payload?.groupId ? String(payload.groupId).trim() : null;
    const classes = storage.read('classes');
    const cls = classes.find((c) => c.id === classId);
    if (!cls) throw new Error('Selected class not found.');
    if (cls.hasGroups && !groupId) {
      throw new Error(`Please select a group (Science, Commerce, or Arts) for ${cls.name}.`);
    }
    if (users.some((u) => u.username.toLowerCase() === username)) {
      throw new Error('Username already exists.');
    }
    if (users.some((u) => u.email && u.email.toLowerCase() === email)) {
      throw new Error('Email already exists.');
    }

    const now = new Date().toISOString();
    const newStudent = {
      id: storage.generateId('stu'),
      studentCode: authService.sanitizeText(payload?.studentCode || '', 24) || `STU-${String(nextNum).padStart(4, '0')}`,
      fullName,
      email,
      phone,
      username,
      passwordHash: authService.hashPassword(String(payload?.password || '')),
      role: 'student',
      classId,
      groupId: cls.hasGroups ? groupId : null,
      rollNumber: authService.sanitizeText(payload?.rollNumber || '', 24),
      status: payload?.status === 'Blocked' ? 'Blocked' : payload?.status === 'Inactive' ? 'Inactive' : 'Active',
      emailVerified: true,
      createdAt: now,
      updatedAt: now
    };
    users.push(newStudent);
    storage.write('users', users);
    return authService.sanitizeUser(newStudent);
  });

  handle('students:update', (_e, payload) => {
    requireAdmin();
    const users = storage.read('users');
    const idx = users.findIndex((s) => s.id === payload?.id && s.role === 'student');
    if (idx === -1) throw new Error('Student not found.');
    const existing = users[idx];
    const fullName = authService.sanitizeText(payload?.fullName, 80);
    const username = authService.validateUsername(payload?.username);
    const email = payload?.email ? authService.validateEmail(payload.email) : existing.email;
    const phone = payload?.phone ? authService.validatePhone(payload.phone) : existing.phone;
    const classId = String(payload?.classId || '').trim();
    const groupId = payload?.groupId ? String(payload.groupId).trim() : null;

    const classes = storage.read('classes');
    const cls = classes.find((c) => c.id === classId);
    if (!cls) throw new Error('Selected class not found.');
    if (cls.hasGroups && !groupId) {
      throw new Error(`Please select a group (Science, Commerce, or Arts) for ${cls.name}.`);
    }
    if (users.some((u) => u.id !== existing.id && u.username.toLowerCase() === username)) {
      throw new Error('Another user already uses this username.');
    }
    if (email && users.some((u) => u.id !== existing.id && u.email && u.email.toLowerCase() === email)) {
      throw new Error('Another user already uses this email.');
    }

    const status = ['Active', 'Blocked', 'Inactive'].includes(payload?.status) ? payload.status : existing.status;
    users[idx] = {
      ...existing,
      fullName,
      email,
      phone,
      username,
      classId,
      groupId: cls.hasGroups ? groupId : null,
      rollNumber: authService.sanitizeText(payload?.rollNumber || '', 24),
      status,
      updatedAt: new Date().toISOString()
    };
    storage.write('users', users);
    if (status !== 'Active') authService.revokeUserSessions(existing.id);
    return authService.sanitizeUser(users[idx]);
  });

  handle('students:resetPassword', (_e, { id, newPassword }) => {
    requireAdmin();
    const users = storage.read('users');
    const idx = users.findIndex((s) => s.id === id);
    if (idx === -1) throw new Error('Student not found.');
    users[idx].passwordHash = authService.hashPassword(String(newPassword || ''));
    users[idx].updatedAt = new Date().toISOString();
    storage.write('users', users);
    authService.revokeUserSessions(id);
    return true;
  });

  handle('students:delete', (_e, id) => {
    requireAdmin();
    backupService.createAutoBackup('delete_student');
    const users = storage.read('users').filter((s) => s.id !== id);
    storage.write('users', users);
    authService.revokeUserSessions(id);
    return true;
  });

  handle('students:getHistory', (_e, studentId) => {
    const actor = requireAuth();
    if (actor.role === 'student' && actor.id !== studentId) {
      throw new Error('Access denied.');
    }
    if (actor.role !== 'admin' && actor.role !== 'student') {
      throw new Error('Access denied.');
    }
    return {
      results: resultService.getAllResults({ studentId }),
      performance: resultService.getStudentPerformance(studentId)
    };
  });

  // ---------------- CHAPTERS & TOPICS ----------------
  handle('chapters:list', (_e, filters = {}) => {
    requireAuth();
    let chapters = storage.read('chapters');
    if (filters.classId) chapters = chapters.filter((c) => c.classId === filters.classId);
    if (filters.subjectId) chapters = chapters.filter((c) => c.subjectId === filters.subjectId);
    const questions = storage.read('questions');
    const topics = storage.read('topics');

    return chapters
      .sort((a, b) => (Number(a.chapterNumber) || 999) - (Number(b.chapterNumber) || 999))
      .map((c) => {
        const chQs = questions.filter((q) =>
          q.chapterId === c.id && (q.questionType || 'mcq') === 'mcq'
        );
        return {
          ...c,
          topicCount: topics.filter((t) => t.chapterId === c.id).length,
          questionCount: chQs.length
        };
      });
  });

  handle('chapters:create', (_e, payload = {}) => {
    requireAdmin();
    const classId = String(payload.classId || '').trim();
    const subjectId = String(payload.subjectId || '').trim();
    const title = String(payload.title || '').trim();
    const chapterNumber = Number(payload.chapterNumber || 1);
    const description = String(payload.description || '').trim();
    if (!classId || !subjectId) throw new Error('Class and Subject are required.');
    if (!title) throw new Error('Chapter title is required.');

    const chapters = storage.read('chapters');
    if (chapters.some((c) =>
      c.classId === classId &&
      c.subjectId === subjectId &&
      (c.title.toLowerCase() === title.toLowerCase() || c.chapterNumber === chapterNumber)
    )) {
      throw new Error('A chapter with this number or title already exists for this subject.');
    }
    const newChapter = {
      id: storage.generateId('chp'),
      classId,
      subjectId,
      chapterNumber: Number.isFinite(chapterNumber) && chapterNumber > 0 ? chapterNumber : 1,
      title,
      description,
      createdAt: new Date().toISOString()
    };
    chapters.push(newChapter);
    storage.write('chapters', chapters);
    return newChapter;
  });

  handle('chapters:update', (_e, { id, chapterNumber, title, description }) => {
    requireAdmin();
    const chapters = storage.read('chapters');
    const idx = chapters.findIndex((c) => c.id === id);
    if (idx === -1) throw new Error('Chapter not found.');
    const cleanTitle = String(title || '').trim();
    if (!cleanTitle) throw new Error('Chapter title is required.');

    chapters[idx] = {
      ...chapters[idx],
      chapterNumber: Number(chapterNumber) || chapters[idx].chapterNumber,
      title: cleanTitle,
      description: String(description || '').trim(),
      updatedAt: new Date().toISOString()
    };
    storage.write('chapters', chapters);
    return chapters[idx];
  });

  handle('chapters:delete', (_e, id) => {
    requireAdmin();
    const questions = storage.read('questions');
    if (questions.some((q) => q.chapterId === id)) {
      throw new Error('Cannot delete chapter while questions are linked to it.');
    }
    const topics = storage.read('topics').filter((t) => t.chapterId !== id);
    storage.write('topics', topics);
    const chapters = storage.read('chapters').filter((c) => c.id !== id);
    storage.write('chapters', chapters);
    return true;
  });

  handle('topics:list', (_e, filters = {}) => {
    requireAuth();
    let topics = storage.read('topics');
    if (filters.classId) topics = topics.filter((t) => t.classId === filters.classId);
    if (filters.subjectId) topics = topics.filter((t) => t.subjectId === filters.subjectId);
    if (filters.chapterId) topics = topics.filter((t) => t.chapterId === filters.chapterId);
    return topics;
  });

  handle('topics:create', (_e, payload = {}) => {
    requireAdmin();
    const classId = String(payload.classId || '').trim();
    const subjectId = String(payload.subjectId || '').trim();
    const chapterId = String(payload.chapterId || '').trim();
    const title = String(payload.title || '').trim();
    if (!classId || !subjectId || !chapterId) throw new Error('Class, Subject, and Chapter are required.');
    if (!title) throw new Error('Topic title is required.');

    const topics = storage.read('topics');
    if (topics.some((t) =>
      t.chapterId === chapterId && t.title.toLowerCase() === title.toLowerCase()
    )) {
      throw new Error('A topic with this title already exists in the chapter.');
    }
    const newTopic = {
      id: storage.generateId('top'),
      classId,
      subjectId,
      chapterId,
      title,
      createdAt: new Date().toISOString()
    };
    topics.push(newTopic);
    storage.write('topics', topics);
    return newTopic;
  });

  handle('topics:update', (_e, { id, title }) => {
    requireAdmin();
    const cleanTitle = String(title || '').trim();
    if (!cleanTitle) throw new Error('Topic title is required.');
    const topics = storage.read('topics');
    const idx = topics.findIndex((t) => t.id === id);
    if (idx === -1) throw new Error('Topic not found.');
    topics[idx] = { ...topics[idx], title: cleanTitle, updatedAt: new Date().toISOString() };
    storage.write('topics', topics);
    return topics[idx];
  });

  handle('topics:delete', (_e, id) => {
    requireAdmin();
    const topics = storage.read('topics').filter((t) => t.id !== id);
    storage.write('topics', topics);
    const questions = storage.read('questions').map((q) => (q.topicId === id ? { ...q, topicId: null } : q));
    storage.write('questions', questions);
    return true;
  });

  // ---------------- TEXTBOOKS ----------------
  handle('textbooks:list', (_e, filters = {}) => {
    requireAuth();
    let textbooks = storage.read('textbooks');
    if (filters.classId) textbooks = textbooks.filter((t) => t.classId === filters.classId);
    if (filters.subjectId) textbooks = textbooks.filter((t) => t.subjectId === filters.subjectId);
    const classes = new Map(storage.read('classes').map((c) => [c.id, c.name]));
    const subjects = new Map(storage.read('subjects').map((s) => [s.id, s.name]));
    return textbooks.map((t) => ({
      ...t,
      className: classes.get(t.classId) || '-',
      subjectName: subjects.get(t.subjectId) || '-'
    }));
  });

  handle('textbooks:upload', async (_e, payload = {}) => {
    requireAdmin();
    const classId = String(payload.classId || '').trim();
    const subjectId = String(payload.subjectId || '').trim();
    const title = String(payload.title || '').trim();
    const academicYear = String(payload.academicYear || '').trim();
    if (!classId || !subjectId) throw new Error('Class and Subject are required.');

    const { canceled, filePaths } = await dialog.showOpenDialog(mainWindow, {
      title: 'Select NCTB Textbook PDF',
      properties: ['openFile'],
      filters: [{ name: 'PDF Documents', extensions: ['pdf'] }]
    });
    if (canceled || !filePaths || filePaths.length === 0) return { canceled: true };

    const sourcePath = filePaths[0];
    const stat = fs.statSync(sourcePath);
    if (stat.size > 20 * 1024 * 1024) {
      throw new Error('Textbook PDF must be 20 MB or smaller.');
    }

    const textbooksDir = path.join(app.getPath('userData'), 'textbooks');
    fs.mkdirSync(textbooksDir, { recursive: true });
    const textbooks = storage.read('textbooks');
    const id = storage.generateId('tbk');
    const fileName = path.basename(sourcePath);
    const safeName = `${id}-${fileName.replace(/[^a-zA-Z0-9.-]/g, '_')}`;
    const filePath = path.join(textbooksDir, safeName);
    fs.copyFileSync(sourcePath, filePath);

    const textbook = {
      id,
      classId,
      subjectId,
      title: title || fileName,
      academicYear,
      fileName,
      filePath,
      verifiedSource: false,
      size: stat.size,
      createdAt: new Date().toISOString()
    };
    textbooks.push(textbook);
    storage.write('textbooks', textbooks);
    return textbook;
  });

  handle('textbooks:delete', (_e, id) => {
    requireAdmin();
    const textbooks = storage.read('textbooks');
    const target = textbooks.find((t) => t.id === id);
    if (!target) throw new Error('Textbook not found.');
    if (target.filePath && fs.existsSync(target.filePath)) {
      fs.unlinkSync(target.filePath);
    }
    storage.write('textbooks', textbooks.filter((t) => t.id !== id));
    return true;
  });

  handle('textbooks:open', async (_e, id) => {
    requireAuth();
    const textbook = storage.read('textbooks').find((t) => t.id === id);
    if (!textbook || !textbook.filePath || !fs.existsSync(textbook.filePath)) {
      throw new Error('Textbook file not found.');
    }
    await shell.openPath(textbook.filePath);
    return true;
  });

  handle('textbooks:setVerified', (_e, { id, verifiedSource }) => {
    requireAdmin();
    const textbooks = storage.read('textbooks');
    const idx = textbooks.findIndex((item) => item.id === id);
    if (idx === -1) throw new Error('Textbook not found.');
    textbooks[idx].verifiedSource = Boolean(verifiedSource);
    textbooks[idx].updatedAt = new Date().toISOString();
    storage.write('textbooks', textbooks);
    return textbooks[idx];
  });

  handle('mcqGeneration:status', (_e, payload = {}) => {
    requireAuth();
    const classId = String(payload.classId || '').trim();
    const subjectId = String(payload.subjectId || '').trim();
    const chapterId = String(payload.chapterId || '').trim();
    const questions = storage.read('questions').filter((q) =>
      q.classId === classId &&
      q.subjectId === subjectId &&
      q.chapterId === chapterId &&
      (q.questionType || 'mcq') === 'mcq'
    );
    const counts = {
      Easy: questions.filter((q) => q.difficulty === 'Easy').length,
      Medium: questions.filter((q) => q.difficulty === 'Medium').length,
      Hard: questions.filter((q) => q.difficulty === 'Hard').length
    };
    const aiKeyConfigured = Boolean(process.env.AI_API_KEY || process.env.OPENAI_API_KEY);
    const sourceCount = storage.read('textbooks').filter((item) =>
      item.classId === classId &&
      item.subjectId === subjectId &&
      item.verifiedSource === true
    ).length;
    return {
      total: questions.length,
      minimum: 40,
      needed: Math.max(0, 40 - questions.length),
      counts,
      aiKeyConfigured,
      sourceCount,
      ready: aiKeyConfigured && sourceCount > 0
    };
  });

  handle('mcqGeneration:preview', async (_e, payload = {}) => {
    requireAdmin();
    const status = mcqGenerationStatus(payload);
    if (status.total >= 40) {
      return { countRequested: 0, countGenerated: 0, questions: [], alreadyComplete: true };
    }
    return aiQuestionService.generate({ ...payload, count: status.needed });
  });

  handle('mcqGeneration:generateAndSave', async (_e, payload = {}) => {
    requireAdmin();
    const status = mcqGenerationStatus(payload);
    if (status.total >= 40) {
      return {
        generated: 0,
        imported: 0,
        duplicates: 0,
        total: status.total,
        remaining: 0,
        alreadyComplete: true
      };
    }

    const result = await aiQuestionService.generate({ ...payload, count: status.needed });
    const classId = String(payload.classId || '').trim();
    const subjectId = String(payload.subjectId || '').trim();
    const chapterId = String(payload.chapterId || '').trim();
    const topicId = payload.topicId ? String(payload.topicId).trim() : null;
    const questions = storage.read('questions');
    const existingKeys = new Set();
    const normalizedKeys = new Set();
    for (const q of questions) {
      existingKeys.add(`${q.classId}::${q.subjectId}::${q.chapterId}::${normalizeDuplicateText(q.question)}`);
      normalizedKeys.add(`${q.classId}::${q.subjectId}::${q.chapterId}::${normalizeDuplicateText(q.question)}`);
    }

    let imported = 0;
    let duplicates = 0;
    for (const item of result.questions) {
      if (imported >= status.needed) break;
      const question = String(item.question || '').trim();
      const options = item.options || {};
      const optionA = String(options.A || '').trim();
      const optionB = String(options.B || '').trim();
      const optionC = String(options.C || '').trim();
      const optionD = String(options.D || '').trim();
      const correct = String(item.correct_answer || '').trim().toUpperCase();
      const explanation = String(item.explanation || '').trim();
      const optionValues = [optionA, optionB, optionC, optionD];
      if (
        !question ||
        !explanation ||
        optionValues.some((value) => !value) ||
        new Set(optionValues.map((value) => value.toLowerCase())).size !== 4 ||
        !['A', 'B', 'C', 'D'].includes(correct)
      ) continue;

      const normalizedKey = `${classId}::${subjectId}::${chapterId}::${normalizeDuplicateText(question)}`;
      if (normalizedKeys.has(normalizedKey) || existingKeys.has(normalizedKey)) {
        duplicates++;
        continue;
      }

      normalizedKeys.add(normalizedKey);
      existingKeys.add(normalizedKey);
      questions.push({
        id: storage.generateId('qst'),
        classId,
        subjectId,
        chapterId,
        topicId,
        difficulty,
        bankCategory: 'practice',
        questionType: 'mcq',
        question,
        optionA,
        optionB,
        optionC,
        optionD,
        matchingPairs: [],
        correctOption: correct,
        expectedAnswer: '',
        marks: Number(item.marks) > 0 ? Number(item.marks) : 1,
        explanation: String(item.explanation || '').trim(),
        reviewStatus: 'approved',
        createdAt: new Date().toISOString()
      });
      imported++;
    }

    storage.write('questions', questions);
    const total = mcqGenerationStatus(payload).total;
    return {
      generated: result.countGenerated,
      imported,
      duplicates,
      total,
      remaining: Math.max(0, 40 - total),
      alreadyComplete: total >= 40
    };
  });

  handle('mcqGeneration:save', (_e, payload = {}) => {
    requireAdmin();
    const classId = String(payload.classId || '').trim();
    const subjectId = String(payload.subjectId || '').trim();
    const chapterId = String(payload.chapterId || '').trim();
    const topicId = payload.topicId ? String(payload.topicId).trim() : null;
    if (!classId || !subjectId || !chapterId) {
      throw new Error('Class, subject, and chapter are required.');
    }
    if (!Array.isArray(payload.questions) || payload.questions.length === 0) {
      throw new Error('No preview questions to save.');
    }

    const questions = storage.read('questions');
    const existingKeys = new Set(questions.map((q) =>
      `${q.classId}::${q.subjectId}::${q.chapterId}::${normalizeDuplicateText(q.question)}`
    ));
    let imported = 0;
    let duplicates = 0;

    for (const item of payload.questions) {
      const question = String(item.question || '').trim();
      const options = item.options || {};
      const optionA = String(options.A || '').trim();
      const optionB = String(options.B || '').trim();
      const optionC = String(options.C || '').trim();
      const optionD = String(options.D || '').trim();
      const correct = String(item.correct_answer || '').trim().toUpperCase();
      const explanation = String(item.explanation || '').trim();
      const optionValues = [optionA, optionB, optionC, optionD];
      if (
        !question ||
        !explanation ||
        optionValues.some((value) => !value) ||
        new Set(optionValues.map((value) => value.toLowerCase())).size !== 4 ||
        !['A', 'B', 'C', 'D'].includes(correct)
      ) continue;

      const key = `${classId}::${subjectId}::${chapterId}::${normalizeDuplicateText(question)}`;
      if (existingKeys.has(key)) {
        duplicates++;
        continue;
      }

      existingKeys.add(key);
      questions.push({
        id: storage.generateId('qst'),
        classId,
        subjectId,
        chapterId,
        topicId,
        difficulty: ['Easy', 'Medium', 'Hard'].includes(item.difficulty) ? item.difficulty : 'Medium',
        bankCategory: 'practice',
      questionType: 'mcq',
        question,
        optionA,
        optionB,
        optionC,
        optionD,
        matchingPairs: [],
        correctOption: correct,
        expectedAnswer: '',
        marks: Number(item.marks) > 0 ? Number(item.marks) : 1,
        explanation: String(item.explanation || '').trim(),
        reviewStatus: 'approved',
        createdAt: new Date().toISOString()
      });
      imported++;
    }

    storage.write('questions', questions);
    return { imported, duplicates, total: questions.length };
  });

  // ---------------- QUESTIONS ----------------
  handle('questions:list', (_e, filters = {}) => {
    requireAdmin();
    let questions = storage.read('questions');
    const subjectsList = storage.read('subjects');
    const subjects = new Map(subjectsList.map((s) => [s.id, s]));

    if (filters && filters.classId) {
      questions = questions.filter((q) => q.classId === filters.classId);
    }
    if (filters && filters.groupId) {
      questions = questions.filter((q) => {
        const sub = subjects.get(q.subjectId);
        return sub && Array.isArray(sub.groupIds) && sub.groupIds.includes(filters.groupId);
      });
    }
    if (filters && filters.subjectId) {
      questions = questions.filter((q) => q.subjectId === filters.subjectId);
    }
    if (filters && filters.chapterId) {
      questions = questions.filter((q) => q.chapterId === filters.chapterId);
    }
    if (filters && filters.topicId) {
      questions = questions.filter((q) => q.topicId === filters.topicId);
    }
    if (filters && filters.difficulty) {
      questions = questions.filter((q) => (q.difficulty || 'Easy') === filters.difficulty);
    }
    if (filters && filters.bankCategory) {
      questions = questions.filter((q) => (q.bankCategory || 'practice') === filters.bankCategory);
    }
    if (filters && filters.questionType) {
      questions = questions.filter((q) => (q.questionType || 'mcq') === filters.questionType);
    }
    if (filters && filters.search) {
      const q = String(filters.search).toLowerCase();
      questions = questions.filter(
        (item) =>
          (item.question || '').toLowerCase().includes(q) ||
          (item.optionA || '').toLowerCase().includes(q) ||
          (item.optionB || '').toLowerCase().includes(q) ||
          (item.optionC || '').toLowerCase().includes(q) ||
          (item.optionD || '').toLowerCase().includes(q) ||
          (item.expectedAnswer || '').toLowerCase().includes(q)
      );
    }

    const classes = new Map(storage.read('classes').map((c) => [c.id, c.name]));
    const chapters = new Map(storage.read('chapters').map((c) => [c.id, c.title]));
    const topics = new Map(storage.read('topics').map((t) => [t.id, t.title]));

    return questions.map((q) => {
      const sub = subjects.get(q.subjectId);
      return {
        ...q,
        difficulty: q.difficulty || 'Easy',
        bankCategory: q.bankCategory || 'practice',
        className: classes.get(q.classId) || 'Unknown',
        subjectName: sub ? sub.name : 'Unknown',
        chapterTitle: q.chapterId ? (chapters.get(q.chapterId) || '-') : '-',
        topicTitle: q.topicId ? (topics.get(q.topicId) || '-') : '-'
      };
    });
  });

  handle('questions:create', (_e, payload) => {
    requireAdmin();
    const validated = validateQuestionPayload(payload);
    const questions = storage.read('questions');
    const duplicate = questions.some((q) =>
      q.classId === validated.classId &&
      q.subjectId === validated.subjectId &&
      q.chapterId === validated.chapterId &&
      q.topicId === validated.topicId &&
      normalizeDuplicateText(q.question) === normalizeDuplicateText(validated.question)
    );
    if (duplicate) throw new Error('Duplicate MCQ already exists for this class, subject, chapter, and topic.');
    const newQuestion = {
      id: storage.generateId('qst'),
      ...validated,
      createdAt: new Date().toISOString()
    };
    questions.push(newQuestion);
    storage.write('questions', questions);
    return newQuestion;
  });

  handle('questions:update', (_e, payload) => {
    requireAdmin();
    const questions = storage.read('questions');
    const idx = questions.findIndex((q) => q.id === payload.id);
    if (idx === -1) throw new Error('Question not found.');
    const validated = validateQuestionPayload(payload);
    const duplicate = questions.some((q) =>
      q.id !== payload.id &&
      q.classId === validated.classId &&
      q.subjectId === validated.subjectId &&
      q.chapterId === validated.chapterId &&
      q.topicId === validated.topicId &&
      normalizeDuplicateText(q.question) === normalizeDuplicateText(validated.question)
    );
    if (duplicate) throw new Error('Duplicate MCQ already exists for this class, subject, chapter, and topic.');
    questions[idx] = {
      ...questions[idx],
      ...validated,
      updatedAt: new Date().toISOString()
    };
    storage.write('questions', questions);
    return questions[idx];
  });

  handle('questions:delete', (_e, id) => {
    requireAdmin();
    const questions = storage.read('questions').filter((q) => q.id !== id);
    storage.write('questions', questions);
    return true;
  });

  handle('questions:exportPdf', async (_e, filters = {}) => {
    requireAdmin();
    let questions = storage.read('questions').filter((q) => (q.questionType || 'mcq') === 'mcq');
    if (filters.classId) questions = questions.filter((q) => q.classId === filters.classId);
    if (filters.subjectId) questions = questions.filter((q) => q.subjectId === filters.subjectId);
    if (filters.chapterId) questions = questions.filter((q) => q.chapterId === filters.chapterId);
    if (filters.difficulty) questions = questions.filter((q) => q.difficulty === filters.difficulty);

    const { canceled, filePath } = await dialog.showSaveDialog(mainWindow, {
      title: 'Export MCQs to PDF',
      defaultPath: `mcq-question-bank-${new Date().toISOString().slice(0, 10)}.pdf`,
      filters: [{ name: 'PDF Document', extensions: ['pdf'] }]
    });
    if (canceled || !filePath) return { canceled: true };

    const escapeHtml = (value) => String(value || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');

    const html = `<!doctype html><html><head><meta charset="utf-8"><style>
      body{font-family:"Segoe UI",sans-serif;font-size:14px;color:#111827;margin:28px}
      h1{font-size:22px;text-align:center;margin-bottom:6px}
      .meta{text-align:center;color:#64748b;margin-bottom:24px}
      .question{border-bottom:1px solid #e5e7eb;padding:12px 0;break-inside:avoid}
      .options{display:grid;grid-template-columns:1fr 1fr;gap:4px 18px;margin:8px 0}
      .answer{color:#166534;font-weight:600}
    </style></head><body>
      <h1>Smart Quiz &amp; Exam Practice System</h1>
      <div class="meta">${questions.length} MCQs</div>
      ${questions.map((q, index) => `
        <div class="question">
          <div><strong>${index + 1}. ${escapeHtml(q.question)}</strong></div>
          <div class="options">
            <span>A. ${escapeHtml(q.optionA)}</span>
            <span>B. ${escapeHtml(q.optionB)}</span>
            <span>C. ${escapeHtml(q.optionC)}</span>
            <span>D. ${escapeHtml(q.optionD)}</span>
          </div>
          <div class="answer">Correct: ${escapeHtml(q.correctOption)}${q.explanation ? ` &mdash; ${escapeHtml(q.explanation)}` : ''}</div>
        </div>
      `).join('')}
    </body></html>`;

    const pdfWindow = new BrowserWindow({ show: false });
    await pdfWindow.loadURL(`data:text/html;charset=utf-8,${encodeURIComponent(html)}`);
    const pdf = await pdfWindow.webContents.printToPDF({
      printBackground: true,
      pageSize: 'A4',
      margins: { top: 0.4, bottom: 0.4, left: 0.4, right: 0.4 }
    });
    pdfWindow.destroy();
    fs.writeFileSync(filePath, pdf);
    return { canceled: false, filePath, count: questions.length };
  });

  // ---------------- EXCEL IMPORT ----------------
  handle('excel:downloadTemplate', async () => {
    requireAdmin();
    const { canceled, filePath } = await dialog.showSaveDialog(mainWindow, {
      title: 'Save Question Bank Import Template',
      defaultPath: 'question-bank-template.xlsx',
      filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
    });
    if (canceled || !filePath) return { canceled: true };

    const sampleRows = [
      {
        question_type: 'mcq',
        question: 'What is the value of 12 + 8?',
        option_a: '18',
        option_b: '20',
        option_c: '22',
        option_d: '24',
        correct_option: 'B',
        expected_answer: '',
        matching_pairs: '',
        difficulty: 'Easy',
        category: 'practice',
        marks: 1,
        explanation: '12 plus 8 equals 20.'
      }
    ];

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(sampleRows, {
      header: [
        'question_type',
        'question',
        'option_a',
        'option_b',
        'option_c',
        'option_d',
        'correct_option',
        'expected_answer',
        'matching_pairs',
        'difficulty',
        'category',
        'marks',
        'explanation'
      ]
    });
    XLSX.utils.book_append_sheet(wb, ws, 'Questions');
    XLSX.writeFile(wb, filePath);
    return { canceled: false, filePath };
  });

  handle('excel:parseFile', async () => {
    requireAdmin();
    const { canceled, filePaths } = await dialog.showOpenDialog(mainWindow, {
      title: 'Select Excel or CSV Question Sheet',
      properties: ['openFile'],
      filters: [
        { name: 'Spreadsheets', extensions: ['xlsx', 'xls', 'csv'] }
      ]
    });
    if (canceled || !filePaths || filePaths.length === 0) {
      return { canceled: true };
    }

    const filePath = filePaths[0];
    const wb = XLSX.readFile(filePath);
    const firstSheetName = wb.SheetNames[0];
    if (!firstSheetName) {
      throw new Error('The uploaded file contains no worksheets.');
    }

    const sheet = wb.Sheets[firstSheetName];
    const rawRows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    if (rawRows.length === 0) {
      throw new Error('The uploaded worksheet is empty.');
    }

    const validTypes = new Set(['mcq']);
    const validRows = [];
    const invalidRows = [];

    rawRows.forEach((raw, index) => {
      const rowNumber = index + 2;
      const normalized = {};
      for (const [k, v] of Object.entries(raw)) {
        normalized[String(k).trim().toLowerCase()] = v;
      }

      let questionType = String(normalized.question_type || 'mcq').trim().toLowerCase();

      const question = String(normalized.question ?? '').trim();
      const optionA = String(normalized.option_a ?? '').trim();
      const optionB = String(normalized.option_b ?? '').trim();
      const optionC = String(normalized.option_c ?? '').trim();
      const optionD = String(normalized.option_d ?? '').trim();
      const correctOptionRaw = String(normalized.correct_option ?? '').trim();
      const expectedAnswer = String(normalized.expected_answer ?? '').trim() || correctOptionRaw;
      const matchingRaw = String(normalized.matching_pairs ?? '').trim();
      const uddipok = String(normalized.uddipok ?? '').trim();
      const partK = String(normalized.part_k ?? '').trim();
      const ansK = String(normalized.ans_k ?? '').trim();
      const partKh = String(normalized.part_kh ?? '').trim();
      const ansKh = String(normalized.ans_kh ?? '').trim();
      const partG = String(normalized.part_g ?? '').trim();
      const ansG = String(normalized.ans_g ?? '').trim();
      const partGh = String(normalized.part_gh ?? '').trim();
      const ansGh = String(normalized.ans_gh ?? '').trim();
      const formula = String(normalized.formula ?? '').trim();
      const solutionSteps = String(normalized.solution_steps ?? '').trim();
      const difficultyRaw = String(normalized.difficulty ?? 'Easy').trim();
      const difficulty = ['Easy', 'Medium', 'Hard'].includes(difficultyRaw) ? difficultyRaw : 'Easy';
      const catRaw = String(normalized.category ?? 'practice').trim().toLowerCase();
      const bankCategory = ['practice', 'exam', 'previous_exam'].includes(catRaw) ? catRaw : 'practice';
      const marksRaw = normalized.marks;
      const marks = marksRaw === '' ? (questionType === 'creative' ? 10 : 1) : Number(marksRaw);
      const explanation = String(normalized.explanation ?? '').trim();

      const matchingPairs = matchingRaw
        ? matchingRaw
            .split('|')
            .map((pair) => pair.split('='))
            .filter((parts) => parts.length === 2 && parts[0].trim() && parts[1].trim())
            .map(([left, right]) => ({ left: left.trim(), right: right.trim() }))
        : [];

      const errors = [];
      if (!validTypes.has(questionType)) errors.push(`Unsupported question_type: ${questionType}`);
      if (!question && !uddipok) errors.push('Question text or uddipok is empty');
      if (!Number.isFinite(marks) || marks <= 0) errors.push('marks must be a positive number');

      let correctOption = correctOptionRaw;
      if (questionType !== 'mcq') {
        errors.push('Only MCQ questions are allowed');
      }
      if (!optionA) errors.push('Option A is missing');
      if (!optionB) errors.push('Option B is missing');
      if (!optionC) errors.push('Option C is missing');
      if (!optionD) errors.push('Option D is missing');
      if (new Set([optionA, optionB, optionC, optionD].filter(Boolean).map((v) => v.toLowerCase())).size !== 4) {
        errors.push('All four options must be different');
      }
      correctOption = correctOptionRaw.toUpperCase();
      if (!['A', 'B', 'C', 'D'].includes(correctOption)) {
        errors.push('correct_option must be exactly A, B, C, or D');
      }

      if (errors.length > 0) {
        invalidRows.push({
          rowNumber,
          question: question || uddipok || '(empty)',
          errors
        });
      } else {
        validRows.push({
          rowNumber,
          questionType,
          question: question || uddipok.slice(0, 80),
          optionA,
          optionB,
          optionC,
          optionD,
          correctOption,
          expectedAnswer,
          matchingPairs,
          uddipok,
          partK,
          ansK,
          partKh,
          ansKh,
          partG,
          ansG,
          partGh,
          ansGh,
          formula,
          solutionSteps,
          difficulty,
          bankCategory,
          marks,
          explanation
        });
      }
    });

    return {
      canceled: false,
      fileName: path.basename(filePath),
      totalRows: rawRows.length,
      validRows,
      invalidRows
    };
  });

  handle('excel:confirmImport', (_e, { classId, subjectId, chapterId = null, topicId = null, validRows }) => {
    requireAdmin();
    if (!classId || !subjectId) {
      throw new Error('Class and Subject must be selected.');
    }
    if (!Array.isArray(validRows) || validRows.length === 0) {
      throw new Error('No valid questions to import.');
    }

    backupService.createAutoBackup('excel_import');
    const questions = storage.read('questions');
    const existingKeys = new Set(questions.map((q) =>
      `${q.classId}::${q.subjectId}::${q.chapterId || ''}::${normalizeDuplicateText(q.question)}`
    ));
    let importedCount = 0;
    let duplicateCount = 0;

    for (const row of validRows) {
      const validated = validateQuestionPayload({
        classId,
        subjectId,
        chapterId,
        topicId,
        questionType: row.questionType || 'mcq',
        difficulty: row.difficulty || 'Easy',
        bankCategory: row.bankCategory || 'practice',
        question: row.question,
        optionA: row.optionA,
        optionB: row.optionB,
        optionC: row.optionC,
        optionD: row.optionD,
        matchingPairs: row.matchingPairs || [],
        uddipok: row.uddipok,
        partK: row.partK,
        ansK: row.ansK,
        partKh: row.partKh,
        ansKh: row.ansKh,
        partG: row.partG,
        ansG: row.ansG,
        partGh: row.partGh,
        ansGh: row.ansGh,
        formula: row.formula,
        solutionSteps: row.solutionSteps,
        correctOption: row.correctOption,
        expectedAnswer: row.expectedAnswer,
        marks: row.marks,
        explanation: row.explanation
      });
      const key = `${classId}::${subjectId}::${chapterId || ''}::${normalizeDuplicateText(validated.question)}`;
      if (existingKeys.has(key)) {
        duplicateCount++;
        continue;
      }
      existingKeys.add(key);
      questions.push({
        id: storage.generateId('qst'),
        ...validated,
        createdAt: new Date().toISOString()
      });
      importedCount++;
    }

    storage.write('questions', questions);
    return { importedCount, duplicateCount };
  });

  // ---------------- EXAMS ----------------
  handle('exams:list', () => {
    const user = requireAuth();
    let exams = storage.read('exams');
    const classesArr = storage.read('classes');
    const subjectsArr = storage.read('subjects');

    if (user.role === 'student') {
      const cls = classesArr.find((c) => c.id === user.classId);
      const allowedSubIds = new Set(
        subjectsArr
          .filter((s) => {
            if (s.classId !== user.classId) return false;
            if (cls && cls.hasGroups) {
              return user.groupId && (!Array.isArray(s.groupIds) || s.groupIds.length === 0 || s.groupIds.includes(user.groupId));
            }
            return true;
          })
          .map((s) => s.id)
      );
      exams = exams.filter((e) => e.classId === user.classId && e.status === 'Active' && allowedSubIds.has(e.subjectId));
    }
    const classes = new Map(classesArr.map((c) => [c.id, c.name]));
    const subjects = new Map(subjectsArr.map((s) => [s.id, s.name]));
    const chapters = new Map(storage.read('chapters').map((c) => [c.id, c.title]));
    const attempts = storage.read('attempts');

    return exams.map((e) => ({
      ...e,
      className: classes.get(e.classId) || 'Unknown',
      subjectName: subjects.get(e.subjectId) || 'Unknown',
      chapterTitle: e.chapterId ? (chapters.get(e.chapterId) || 'Selected Chapter') : 'All Chapters',
      attemptCount: attempts.filter((a) => a.examId === e.id && a.status === 'completed').length
    }));
  });

  handle('exams:create', (_e, payload) => {
    requireAdmin();
    return examService.createExam(payload || {});
  });

  handle('exams:update', (_e, { id, ...payload }) => {
    requireAdmin();
    return examService.updateExam(id, payload);
  });

  handle('exams:delete', (_e, id) => {
    requireAdmin();
    backupService.createAutoBackup('delete_exam');
    const exams = storage.read('exams').filter((e) => e.id !== id);
    storage.write('exams', exams);
    return true;
  });

  // ---------------- STUDENT EXAM SESSION ----------------
  handle('examSession:getActive', () => {
    const student = requireStudent();
    return examService.getActiveAttemptForStudent(student.id);
  });

  handle('examSession:start', (_e, examId) => {
    const student = requireStudent();
    return examService.startOrResumeAttempt(student, examId);
  });

  handle('examSession:saveAnswer', (_e, { attemptId, questionId, selectedOption, answerValue }) => {
    const student = requireStudent();
    return examService.saveAnswer(
      student.id,
      attemptId,
      questionId,
      answerValue !== undefined ? answerValue : selectedOption
    );
  });

  handle('examSession:submit', (_e, { attemptId, autoSubmitted }) => {
    const student = requireStudent();
    return examService.submitAttempt(student.id, attemptId, autoSubmitted);
  });

  // ---------------- RESULTS & PERFORMANCE ----------------
  handle('results:list', (_e, filters = {}) => {
    const user = requireAuth();
    if (user.role === 'student') {
      return resultService.getAllResults({ ...filters, studentId: user.id });
    }
    return resultService.getAllResults(filters);
  });

  handle('results:getDetail', (_e, attemptId) => {
    const user = requireAuth();
    const all = resultService.getAllResults();
    const found = all.find((r) => r.id === attemptId);
    if (!found) throw new Error('Result not found.');
    if (user.role === 'student' && found.studentId !== user.id) {
      throw new Error('Access denied.');
    }
    if (user.role === 'student' && found.result && found.result.showCorrectAnswers === false) {
      return {
        ...found,
        result: {
          ...found.result,
          breakdown: (found.result.breakdown || []).map((b) => ({
            ...b,
            correctOption: 'Hidden by exam settings',
            explanation: ''
          }))
        }
      };
    }
    return found;
  });

  handle('results:exportCsv', async (_e, filters = {}) => {
    requireAdmin();
    const results = resultService.getAllResults(filters);
    const { canceled, filePath } = await dialog.showSaveDialog(mainWindow, {
      title: 'Export Exam Results CSV',
      defaultPath: `exam-results-${new Date().toISOString().slice(0, 10)}.csv`,
      filters: [{ name: 'CSV File', extensions: ['csv'] }]
    });
    if (canceled || !filePath) return { canceled: true };
    const csv = resultService.toCsv(results);
    fs.writeFileSync(filePath, csv, 'utf8');
    return { canceled: false, filePath, count: results.length };
  });

  handle('performance:student', (_e, filters = {}) => {
    const user = requireAuth();
    const targetStudentId =
      user.role === 'admin' && filters && filters.studentId ? filters.studentId : user.id;
    return resultService.getStudentPerformance(targetStudentId, filters);
  });

  handle('performance:admin', (_e, filters = {}) => {
    requireAdmin();
    return resultService.getAdminPerformanceOverview(filters);
  });

  // ---------------- BACKUP & RESTORE ----------------
  handle('backup:export', async () => {
    requireAdmin();
    const { canceled, filePath } = await dialog.showSaveDialog(mainWindow, {
      title: 'Export Full Application Backup',
      defaultPath: `smart-quiz-backup-${new Date().toISOString().slice(0, 10)}.json`,
      filters: [{ name: 'JSON Backup', extensions: ['json'] }]
    });
    if (canceled || !filePath) return { canceled: true };
    const bundle = backupService.exportBundle();
    fs.writeFileSync(filePath, JSON.stringify(bundle, null, 2), 'utf8');
    return { canceled: false, filePath };
  });

  handle('backup:restore', async () => {
    requireAdmin();
    const { canceled, filePaths } = await dialog.showOpenDialog(mainWindow, {
      title: 'Select Backup File to Restore',
      properties: ['openFile'],
      filters: [{ name: 'JSON Backup', extensions: ['json'] }]
    });
    if (canceled || !filePaths || filePaths.length === 0) {
      return { canceled: true };
    }
    const raw = fs.readFileSync(filePaths[0], 'utf8');
    const bundle = JSON.parse(raw);
    backupService.restoreBundle(bundle);
    currentSessionToken = null;
    authService.clearAllMemorySessions();
    return { canceled: false };
  });

  handle('backup:listAuto', () => {
    requireAdmin();
    return backupService.listAutoBackups();
  });

  handle('backup:restoreAuto', (_e, filename) => {
    requireAdmin();
    const safeName = path.basename(String(filename || ''));
    const fullPath = path.join(storage.backupDir, safeName);
    if (!fs.existsSync(fullPath)) {
      throw new Error('Backup file not found.');
    }
    const bundle = JSON.parse(fs.readFileSync(fullPath, 'utf8'));
    backupService.restoreBundle(bundle);
    currentSessionToken = null;
    authService.clearAllMemorySessions();
    return true;
  });
}

function validateQuestionPayload(payload) {
  const classId = String((payload && payload.classId) || '').trim();
  const subjectId = String((payload && payload.subjectId) || '').trim();
  const chapterId = payload && payload.chapterId ? String(payload.chapterId).trim() : null;
  const topicId = payload && payload.topicId ? String(payload.topicId).trim() : null;
  const questionType = 'mcq';
  const difficulty = ['Easy', 'Medium', 'Hard'].includes(payload && payload.difficulty)
    ? payload.difficulty
    : 'Easy';
  const bankCategory = ['practice', 'exam', 'previous_exam'].includes(payload && payload.bankCategory)
    ? payload.bankCategory
    : 'practice';

  const question = String((payload && payload.question) || '').trim();
  const uddipok = String((payload && payload.uddipok) || '').trim();
  const partK = String((payload && payload.partK) || '').trim();
  const ansK = String((payload && payload.ansK) || '').trim();
  const partKh = String((payload && payload.partKh) || '').trim();
  const ansKh = String((payload && payload.ansKh) || '').trim();
  const partG = String((payload && payload.partG) || '').trim();
  const ansG = String((payload && payload.ansG) || '').trim();
  const partGh = String((payload && payload.partGh) || '').trim();
  const ansGh = String((payload && payload.ansGh) || '').trim();
  const formula = String((payload && payload.formula) || '').trim();
  const solutionSteps = String((payload && payload.solutionSteps) || '').trim();

  const optionA = String((payload && payload.optionA) || '').trim();
  const optionB = String((payload && payload.optionB) || '').trim();
  const optionC = String((payload && payload.optionC) || '').trim();
  const optionD = String((payload && payload.optionD) || '').trim();
  const rawCorrect = String((payload && payload.correctOption) || '').trim();
  const expectedAnswer = String((payload && payload.expectedAnswer) || '').trim();
  const marks = Number((payload && payload.marks) ?? 1);
  const explanation = String((payload && payload.explanation) || '').trim();

  let imageDataUrl = '';
  if (payload && payload.imageDataUrl) {
    const imgStr = String(payload.imageDataUrl).trim();
    if (imgStr) {
      if (!/^data:image\/(png|jpeg|jpg|gif|webp);base64,[A-Za-z0-9+/=]+$/.test(imgStr) || imgStr.length > 2 * 1024 * 1024) {
        throw new Error('Question image must be a valid PNG/JPEG/WEBP image under 1.5 MB.');
      }
      imageDataUrl = imgStr;
    }
  }

  let attachmentDataUrl = '';
  let attachmentName = '';
  if (payload && payload.attachmentDataUrl) {
    const attStr = String(payload.attachmentDataUrl).trim();
    if (attStr) {
      if (!/^data:(image\/(png|jpeg|jpg|gif|webp)|application\/pdf|text\/plain);base64,[A-Za-z0-9+/=]+$/.test(attStr) || attStr.length > 3 * 1024 * 1024) {
        throw new Error('Question attachment must be an image, PDF, or text file under 2 MB.');
      }
      attachmentDataUrl = attStr;
      attachmentName = String(payload.attachmentName || 'question-paper').trim().slice(0, 120);
    }
  }

  const matchingPairs = [];

  if (!classId) throw new Error('Class is required.');
  if (!subjectId) throw new Error('Subject is required.');
  const validClasses = storage.read('classes');
  const validSubjects = storage.read('subjects');
  const validChapters = storage.read('chapters');
  const validTopics = storage.read('topics');
  const cls = validClasses.find((item) => item.id === classId);
  const sub = validSubjects.find((item) => item.id === subjectId && item.classId === classId);
  if (!cls) throw new Error('Selected class does not exist.');
  if (!sub) throw new Error('Selected subject does not belong to the selected class.');
  if (chapterId) {
    const chapter = validChapters.find((item) =>
      item.id === chapterId &&
      item.subjectId === subjectId &&
      (!item.classId || item.classId === classId)
    );
    if (!chapter) throw new Error('Selected chapter does not belong to the selected class and subject.');
  }
  if (topicId) {
    const topic = validTopics.find((item) => item.id === topicId && item.chapterId === chapterId);
    if (!topic) throw new Error('Selected topic does not belong to the selected chapter.');
  }
  if (!question) {
    throw new Error('Question text is required.');
  }
  if (!Number.isFinite(marks) || marks <= 0) {
    throw new Error('Marks must be a positive number.');
  }
  if (!explanation) {
    throw new Error('Explanation is required for every MCQ.');
  }

  let correctOption = rawCorrect;
  if (!optionA || !optionB || !optionC || !optionD) {
    throw new Error('All four options (A, B, C, D) are required for MCQ.');
  }
  const distinctOptions = new Set([optionA, optionB, optionC, optionD].map((v) => v.toLowerCase()));
  if (distinctOptions.size !== 4) {
    throw new Error('All four MCQ options must be different.');
  }
  correctOption = rawCorrect.toUpperCase();
  if (!['A', 'B', 'C', 'D'].includes(correctOption)) {
    throw new Error('Correct option must be exactly A, B, C, or D.');
  }

  return {
    classId,
    subjectId,
    chapterId,
    topicId,
    difficulty,
    bankCategory,
    questionType,
    question: question || uddipok.slice(0, 80),
    uddipok: questionType === 'creative' ? uddipok : '',
    partK: questionType === 'creative' ? partK : '',
    ansK: questionType === 'creative' ? ansK : '',
    partKh: questionType === 'creative' ? partKh : '',
    ansKh: questionType === 'creative' ? ansKh : '',
    partG: questionType === 'creative' ? partG : '',
    ansG: questionType === 'creative' ? ansG : '',
    partGh: questionType === 'creative' ? partGh : '',
    ansGh: questionType === 'creative' ? ansGh : '',
    formula: questionType === 'math' ? formula : '',
    solutionSteps: questionType === 'math' ? solutionSteps : '',
    imageDataUrl,
    attachmentDataUrl,
    attachmentName,
    optionA: questionType === 'mcq' ? optionA : '',
    optionB: questionType === 'mcq' ? optionB : '',
    optionC: questionType === 'mcq' ? optionC : '',
    optionD: questionType === 'mcq' ? optionD : '',
    matchingPairs,
    correctOption,
    expectedAnswer,
    marks,
    explanation
  };
}

function importStructuredJsonBank(raw) {
  backupService.createAutoBackup('nctb_json_import');
  const classes = storage.read('classes');
  const subjects = storage.read('subjects');
  const chapters = storage.read('chapters');
  const questions = storage.read('questions');

  const items = [];
  if (Array.isArray(raw)) {
    items.push(...raw);
  } else if (raw && Array.isArray(raw.chapters)) {
    for (const chObj of raw.chapters) {
      for (const q of chObj.questions || []) {
        items.push({
          ...q,
          class: q.class ?? raw.class,
          subject: q.subject ?? raw.subject,
          chapter: q.chapter ?? chObj.chapter
        });
      }
    }
  } else {
    throw new Error('Unrecognized JSON question-bank structure.');
  }

  let imported = 0;
  let skippedDuplicates = 0;
  let flagged = 0;
  const now = new Date().toISOString();

  const existingKeys = new Set(
    questions.map((q) =>
      `${q.classId}::${q.subjectId}::${q.chapterId || ''}::${normalizeDuplicateText(q.question)}`
    )
  );

  for (const item of items) {
    const classLabel = typeof item.class === 'number' ? `Class ${item.class}` : String(item.class || '').trim();
    const cls = classes.find(
      (c) => c.name.toLowerCase() === classLabel.toLowerCase() || String(c.order) === String(item.class)
    );
    if (!cls) {
      flagged++;
      continue;
    }

    const subName = String(item.subject || '').trim();
    const sub = subjects.find(
      (s) => s.classId === cls.id && s.name.toLowerCase() === subName.toLowerCase()
    );
    if (!sub) {
      flagged++;
      continue;
    }

    const chTitle = String(item.chapter || '').trim();
    if (!chTitle) {
      flagged++;
      continue;
    }
    let ch = chapters.find(
      (c) => c.classId === cls.id && c.subjectId === sub.id && c.title.toLowerCase() === chTitle.toLowerCase()
    );
    if (!ch) {
      flagged++;
      continue;
    }

    const qText = String(item.question || '').trim();
    const opts = item.options || {};
    const optA = String(opts.A ?? item.option_a ?? item.optionA ?? '').trim();
    const optB = String(opts.B ?? item.option_b ?? item.optionB ?? '').trim();
    const optC = String(opts.C ?? item.option_c ?? item.optionC ?? '').trim();
    const optD = String(opts.D ?? item.option_d ?? item.optionD ?? '').trim();
    const correct = String(item.correct_answer ?? item.correct_option ?? item.correctOption ?? '').trim().toUpperCase();
    const explanation = String(item.explanation || '').trim();
    const difficulty = ['Easy', 'Medium', 'Hard'].includes(item.difficulty) ? item.difficulty : 'Medium';

    const dedupKey = `${cls.id}::${sub.id}::${ch.id}::${normalizeDuplicateText(qText)}`;
    if (existingKeys.has(dedupKey)) {
      skippedDuplicates++;
      continue;
    }

    const options = [optA, optB, optC, optD];
    const isValid =
      Boolean(qText && explanation) &&
      options.every((value) => Boolean(value)) &&
      new Set(options.map((value) => value.toLowerCase())).size === 4 &&
      ['A', 'B', 'C', 'D'].includes(correct);
    if (!isValid) {
      flagged++;
      continue;
    }

    existingKeys.add(dedupKey);
    questions.push({
      id: storage.generateId('qst'),
      classId: cls.id,
      subjectId: sub.id,
      chapterId: ch.id,
      topicId: null,
      difficulty: ['Easy', 'Medium', 'Hard'].includes(item.difficulty) ? item.difficulty : 'Medium',
      bankCategory: 'practice',
      questionType: 'mcq',
      question: qText || '(Missing question text)',
      optionA: optA,
      optionB: optB,
      optionC: optC,
      optionD: optD,
      correctOption: ['A', 'B', 'C', 'D'].includes(correct) ? correct : 'A',
      marks: Number(item.marks) > 0 ? Number(item.marks) : 1,
      explanation,
      reviewStatus: 'approved',
      reviewNote: '',
      createdAt: now
    });
    imported++;
  }

  storage.write('chapters', chapters);
  storage.write('questions', questions);
  return { imported, skippedDuplicates, flagged, totalProcessed: items.length };
}

app.whenReady().then(() => {
  const userDataPath = app.getPath('userData');
  storage = new StorageService(userDataPath);
  const existingUsers = storage.read('users');
  const cleanedUsers = existingUsers
    .filter((u) => u.role === 'admin' || u.role === 'student')
    .map((u) => {
      const cleaned = { ...u };
      if (typeof cleaned.email === 'string') {
        cleaned.email = cleaned.email
          .replace(/@student\.school\.local$/i, '@education.local')
          .replace(/@school\.local$/i, '@education.local');
      }
      delete cleaned.teacherCode;
      delete cleaned.assignedClassIds;
      delete cleaned.assignedSubjectIds;
      delete cleaned.department;
      delete cleaned.qualification;
      return cleaned;
    });
  if (cleanedUsers.length !== existingUsers.length || JSON.stringify(cleanedUsers) !== JSON.stringify(existingUsers)) {
    storage.write('users', cleanedUsers);
  }
  const existingQuestions = storage.read('questions').map((q) => ({
    ...q,
    explanation: typeof q.explanation === 'string'
      ? q.explanation.replace(/ আদর্শ সৃজনশীল/g, ' সৃজনশীল')
      : q.explanation
  }));
  const mcqQuestions = existingQuestions.filter((q) => {
    if ((q.questionType || 'mcq') !== 'mcq') return false;
    const options = [q.optionA, q.optionB, q.optionC, q.optionD].map((v) => String(v || '').trim());
    if (options.some((v) => !v)) return false;
    if (new Set(options.map((v) => v.toLowerCase())).size !== 4) return false;
    return ['A', 'B', 'C', 'D'].includes(String(q.correctOption || '').toUpperCase());
  });
  storage.write('questions', mcqQuestions);
  if (mcqQuestions.length !== existingQuestions.length) {
    storage.write('questions', mcqQuestions);
    const mcqIds = new Set(mcqQuestions.map((q) => q.id));
    const exams = storage.read('exams').map((exam) => ({
      ...exam,
      fixedQuestionIds: Array.isArray(exam.fixedQuestionIds)
        ? exam.fixedQuestionIds.filter((id) => mcqIds.has(id))
        : []
    }));
    storage.write('exams', exams);
  }
  const exams = storage.read('exams').map((exam) => ({
    ...exam,
    schoolName: 'Smart Quiz & Exam Practice System'
  }));
  storage.write('exams', exams);
  const attempts = storage.read('attempts').map((attempt) => {
    const cleaned = { ...attempt };
    if (cleaned.result && Array.isArray(cleaned.result.breakdown)) {
      cleaned.result = {
        ...cleaned.result,
        breakdown: cleaned.result.breakdown.map((item) => ({
          ...item,
          explanation: typeof item.explanation === 'string'
            ? item.explanation.replace(/ আদর্শ সৃজনশীল/g, ' সৃজনশীল')
            : item.explanation
        }))
      };
    }
    return cleaned;
  });
  storage.write('attempts', attempts);
  const rememberedUserIds = new Set(cleanedUsers.map((u) => u.id));
  storage.write('sessions', storage.read('sessions').filter((s) => rememberedUserIds.has(s.userId)));
  const settings = storage.read('settings');
  settings.rememberedToken = null;
  settings.appName = 'Smart Quiz & Exam Practice System';
  storage.write('settings', settings);
  curriculumService = new CurriculumService(storage);
  curriculumService.seedIfEmpty();
  const seededQuestions = storage.read('questions');
  const strictMcqQuestions = seededQuestions.filter((q) => {
    if ((q.questionType || 'mcq') !== 'mcq') return false;
    const options = [q.optionA, q.optionB, q.optionC, q.optionD].map((v) => String(v || '').trim());
    return options.every(Boolean) &&
      new Set(options.map((v) => v.toLowerCase())).size === 4 &&
      ['A', 'B', 'C', 'D'].includes(String(q.correctOption || '').toUpperCase());
  });
  if (strictMcqQuestions.length !== seededQuestions.length) {
    storage.write('questions', strictMcqQuestions);
  }
  authService = new AuthService(storage);
  examService = new ExamService(storage);
  resultService = new ResultService(storage);
  backupService = new BackupService(storage);
  practiceService = new PracticeService(storage);
  aiQuestionService = new AiQuestionService(storage);
  duplicateService = new DuplicateService();

  registerIpcHandlers();
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
