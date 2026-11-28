const { contextBridge, ipcRenderer } = require('electron');

const ALLOWED_CHANNELS = new Set([
  'auth:isFirstRun',
  'auth:setupAdmin',
  'auth:login',
  'auth:register',
  'auth:registerStudent',
  'auth:verifyEmail',
  'auth:resendVerification',
  'auth:requestPasswordReset',
  'auth:resetPasswordWithCode',
  'auth:getOutbox',
  'auth:getPublicCurriculum',
  'auth:logout',
  'auth:getSession',
  'database:getStatus',
  'auth:updateProfile',
  'auth:changePassword',
  'auth:changeAdminPassword',
  'admin:getDashboard',
  'student:getDashboard',
  'student:selectClassGroup',
  'curriculum:browse',
  'subject:getPracticeWorkspace',
  'practice:checkAnswer',
  'practice:saveHistory',
  'practice:submitSet',
  'practice:start20',
  'practice:save20Answer',
  'practice:submit20',
  'practice:history20',
  'questions:removeDuplicates',
  'questions:setReviewStatus',
  'questions:exportPdf',
  'nctb:seedClass6Math',
  'nctb:importJsonFile',
  'chapters:list',
  'chapters:create',
  'chapters:update',
  'chapters:delete',
  'topics:list',
  'topics:create',
  'topics:update',
  'topics:delete',
  'textbooks:list',
  'textbooks:upload',
  'textbooks:delete',
  'textbooks:open',
  'textbooks:setVerified',
  'mcqGeneration:status',
  'mcqGeneration:preview',
  'mcqGeneration:generateAndSave',
  'mcqGeneration:save',
  'users:list',
  'users:create',
  'users:update',
  'users:setStatus',
  'users:delete',
  'users:resetPassword',
  'classes:list',
  'classes:seedDefault',
  'classes:create',
  'classes:update',
  'classes:delete',
  'groups:list',
  'groups:create',
  'groups:update',
  'groups:delete',
  'groups:assignSubjects',
  'subjects:list',
  'subjects:create',
  'subjects:update',
  'subjects:delete',
  'students:list',
  'students:create',
  'students:update',
  'students:delete',
  'students:resetPassword',
  'students:getHistory',
  'questions:list',
  'questions:create',
  'questions:update',
  'questions:delete',
  'excel:downloadTemplate',
  'excel:parseFile',
  'excel:confirmImport',
  'exams:list',
  'exams:create',
  'exams:update',
  'exams:delete',
  'examSession:getActive',
  'examSession:start',
  'examSession:saveAnswer',
  'examSession:submit',
  'results:list',
  'results:getDetail',
  'results:exportCsv',
  'performance:student',
  'performance:admin',
  'backup:export',
  'backup:restore',
  'backup:listAuto',
  'backup:restoreAuto'
]);

async function callApi(channel, payload) {
  if (!ALLOWED_CHANNELS.has(channel)) {
    throw new Error(`Disallowed IPC channel: ${channel}`);
  }
  const res = await ipcRenderer.invoke(channel, payload);
  if (!res || res.ok === false) {
    throw new Error((res && res.error) || 'Operation failed.');
  }
  return res.data;
}

contextBridge.exposeInMainWorld('api', {
  database: {
    status: () => callApi('database:getStatus')
  },
  auth: {
    isFirstRun: () => callApi('auth:isFirstRun'),
    setupAdmin: (data) => callApi('auth:setupAdmin', data),
    login: (data) => callApi('auth:login', data),
    register: (data) => callApi('auth:register', data),
    registerStudent: (data) => callApi('auth:registerStudent', data),
    verifyEmail: (data) => callApi('auth:verifyEmail', data),
    resendVerification: (email) => callApi('auth:resendVerification', email),
    requestPasswordReset: (email) => callApi('auth:requestPasswordReset', email),
    resetPasswordWithCode: (data) => callApi('auth:resetPasswordWithCode', data),
    getOutbox: (email) => callApi('auth:getOutbox', email),
    getPublicCurriculum: () => callApi('auth:getPublicCurriculum'),
    logout: () => callApi('auth:logout'),
    getSession: () => callApi('auth:getSession'),
    updateProfile: (data) => callApi('auth:updateProfile', data),
    changePassword: (data) => callApi('auth:changePassword', data),
    changeAdminPassword: (data) => callApi('auth:changeAdminPassword', data)
  },
  dashboard: {
    getAdmin: () => callApi('admin:getDashboard'),
    getStudent: () => callApi('student:getDashboard'),
    selectClassGroup: (data) => callApi('student:selectClassGroup', data)
  },
  users: {
    list: (filters) => callApi('users:list', filters),
    create: (data) => callApi('users:create', data),
    update: (data) => callApi('users:update', data),
    setStatus: (data) => callApi('users:setStatus', data),
    delete: (id) => callApi('users:delete', id),
    resetPassword: (data) => callApi('users:resetPassword', data)
  },
  curriculum: {
    browse: (filters) => callApi('curriculum:browse', filters),
    getSubjectWorkspace: (payload) => callApi('subject:getPracticeWorkspace', payload),
    checkPracticeAnswer: (data) => callApi('practice:checkAnswer', data),
    savePracticeHistory: (data) => callApi('practice:saveHistory', data),
    submitPracticeSet: (data) => callApi('practice:submitSet', data),
    start20: (data) => callApi('practice:start20', data),
    save20Answer: (data) => callApi('practice:save20Answer', data),
    submit20: (data) => callApi('practice:submit20', data),
    history20: () => callApi('practice:history20')
  },
  nctb: {
    seedClass6Math: () => callApi('nctb:seedClass6Math'),
    importJsonFile: () => callApi('nctb:importJsonFile')
  },
  mcqGeneration: {
    status: (data) => callApi('mcqGeneration:status', data),
    preview: (data) => callApi('mcqGeneration:preview', data),
    generateAndSave: (data) => callApi('mcqGeneration:generateAndSave', data),
    save: (data) => callApi('mcqGeneration:save', data)
  },
  chapters: {
    list: (filters) => callApi('chapters:list', filters),
    create: (data) => callApi('chapters:create', data),
    update: (data) => callApi('chapters:update', data),
    delete: (id) => callApi('chapters:delete', id)
  },
  topics: {
    list: (filters) => callApi('topics:list', filters),
    create: (data) => callApi('topics:create', data),
    update: (data) => callApi('topics:update', data),
    delete: (id) => callApi('topics:delete', id)
  },
  textbooks: {
    list: (filters) => callApi('textbooks:list', filters),
    upload: (data) => callApi('textbooks:upload', data),
    delete: (id) => callApi('textbooks:delete', id),
    open: (id) => callApi('textbooks:open', id),
    setVerified: (data) => callApi('textbooks:setVerified', data)
  },
  classes: {
    list: () => callApi('classes:list'),
    seedDefault: () => callApi('classes:seedDefault'),
    create: (data) => callApi('classes:create', data),
    update: (data) => callApi('classes:update', data),
    delete: (id) => callApi('classes:delete', id)
  },
  groups: {
    list: () => callApi('groups:list'),
    create: (data) => callApi('groups:create', data),
    update: (data) => callApi('groups:update', data),
    delete: (id) => callApi('groups:delete', id),
    assignSubjects: (data) => callApi('groups:assignSubjects', data)
  },
  subjects: {
    list: (filters) => callApi('subjects:list', filters),
    create: (data) => callApi('subjects:create', data),
    update: (data) => callApi('subjects:update', data),
    delete: (id) => callApi('subjects:delete', id)
  },
  students: {
    list: (filters) => callApi('students:list', filters),
    create: (data) => callApi('students:create', data),
    update: (data) => callApi('students:update', data),
    delete: (id) => callApi('students:delete', id),
    resetPassword: (data) => callApi('students:resetPassword', data),
    getHistory: (id) => callApi('students:getHistory', id)
  },
  questions: {
    list: (filters) => callApi('questions:list', filters),
    create: (data) => callApi('questions:create', data),
    update: (data) => callApi('questions:update', data),
    delete: (id) => callApi('questions:delete', id),
    removeDuplicates: () => callApi('questions:removeDuplicates'),
    setReviewStatus: (data) => callApi('questions:setReviewStatus', data),
    exportPdf: (data) => callApi('questions:exportPdf', data)
  },
  excel: {
    downloadTemplate: () => callApi('excel:downloadTemplate'),
    parseFile: () => callApi('excel:parseFile'),
    confirmImport: (data) => callApi('excel:confirmImport', data)
  },
  exams: {
    list: () => callApi('exams:list'),
    create: (data) => callApi('exams:create', data),
    update: (data) => callApi('exams:update', data),
    delete: (id) => callApi('exams:delete', id)
  },
  examSession: {
    getActive: () => callApi('examSession:getActive'),
    start: (examId) => callApi('examSession:start', examId),
    saveAnswer: (data) => callApi('examSession:saveAnswer', data),
    submit: (data) => callApi('examSession:submit', data)
  },
  results: {
    list: (filters) => callApi('results:list', filters),
    getDetail: (id) => callApi('results:getDetail', id),
    exportCsv: (filters) => callApi('results:exportCsv', filters)
  },
  performance: {
    student: (filters) => callApi('performance:student', filters),
    admin: (filters) => callApi('performance:admin', filters)
  },
  backup: {
    export: () => callApi('backup:export'),
    restore: () => callApi('backup:restore'),
    listAuto: () => callApi('backup:listAuto'),
    restoreAuto: (filename) => callApi('backup:restoreAuto', filename)
  }
});
