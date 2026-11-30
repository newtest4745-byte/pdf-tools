const fs = require('fs');
const path = require('path');

const DEFAULT_SCHEDULE = [
  {
    id: 'CLS_01',
    teacher: 'Anil Sir',
    subject: 'English',
    batches: ['Class 6th'],
    is_combined: false,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '15:30',
    display_time: '3:30 PM'
  },
  {
    id: 'CLS_02',
    teacher: 'Kapil Sir',
    subject: 'Maths',
    batches: ['RMS Class 6th', 'Maths + Reasoning 6th'],
    is_combined: true,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '16:30',
    display_time: '4:30 PM'
  },
  {
    id: 'CLS_03',
    teacher: 'Nitin Sir',
    subject: 'Maths',
    batches: ['RIMC Yodha', 'RIMC Fateh', 'RIMC Arambh'],
    is_combined: true,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '16:30',
    display_time: '4:30 PM'
  },
  {
    id: 'CLS_04',
    teacher: 'Anil Sir',
    subject: 'English',
    batches: ['Class 9th'],
    is_combined: false,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '16:30',
    display_time: '4:30 PM'
  },
  {
    id: 'CLS_05',
    teacher: 'Surendra Sir',
    subject: 'SST',
    batches: ['Class 9th'],
    is_combined: false,
    days: ['Saturday'],
    start_time: '17:30',
    display_time: '5:30 PM'
  },
  {
    id: 'CLS_06',
    teacher: 'Surendra Sir',
    subject: 'GK/GS',
    batches: ['Class 6th'],
    is_combined: false,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '18:00',
    display_time: '6:00 PM'
  },
  {
    id: 'CLS_07',
    teacher: 'Apurve Sir',
    subject: 'Maths',
    batches: ['Class 9th'],
    is_combined: false,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '18:00',
    display_time: '6:00 PM'
  },
  {
    id: 'CLS_08',
    teacher: "Sheena Ma'am",
    subject: 'English',
    batches: ['RIMC Fateh', 'RIMC Yodha'],
    is_combined: true,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '18:15',
    display_time: '6:15 PM'
  },
  {
    id: 'CLS_09',
    teacher: 'Nikhil Sir',
    subject: 'Science',
    batches: ['Class 9th'],
    is_combined: false,
    days: ['Monday', 'Wednesday', 'Friday'],
    start_time: '19:00',
    display_time: '7:00 PM'
  },
  {
    id: 'CLS_10',
    teacher: 'Surendra Sir',
    subject: 'SST',
    batches: ['Class 9th'],
    is_combined: false,
    days: ['Tuesday', 'Thursday'],
    start_time: '19:00',
    display_time: '7:00 PM'
  },
  {
    id: 'CLS_11',
    teacher: 'Surendra Sir',
    subject: 'GK/GS/SST',
    batches: ['RIMC Fateh', 'RIMC Yodha'],
    is_combined: true,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '20:00',
    display_time: '8:00 PM'
  },
  {
    id: 'CLS_12',
    teacher: 'Kapil Sir',
    subject: 'Maths',
    batches: ['RIMC Yodha', 'RIMC Fateh', 'RIMC Arambh'],
    is_combined: true,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '21:00',
    display_time: '9:00 PM'
  },
  {
    id: 'CLS_13',
    teacher: 'Rohit Sir',
    subject: 'Reasoning',
    batches: [
      'Class 6th',
      'Class 9th',
      'Maths + Reasoning 6th',
      'Maths + Reasoning 9th'
    ],
    is_combined: true,
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    start_time: '21:00',
    display_time: '9:00 PM'
  }
];

function formatDisplayTime(startTime) {
  if (!startTime || typeof startTime !== 'string' || !startTime.includes(':')) {
    return startTime || '';
  }
  const [hStr, mStr] = startTime.split(':');
  const h = parseInt(hStr, 10);
  const m = parseInt(mStr, 10);
  if (Number.isNaN(h) || Number.isNaN(m)) return startTime;
  const period = h >= 12 ? 'PM' : 'AM';
  const h12 = h % 12 === 0 ? 12 : h % 12;
  return `${h12}:${String(m).padStart(2, '0')} ${period}`;
}

function createThumbnailStore(dataDir = path.join(__dirname, '..', 'data')) {
  const schedulePath = path.join(dataDir, 'schedule.json');
  const topicsPath = path.join(dataDir, 'teacherTopics.json');
  const dailyStatusPath = path.join(dataDir, 'dailyStatus.json');

  function ensureDataFiles() {
    if (!fs.existsSync(dataDir)) {
      fs.mkdirSync(dataDir, { recursive: true });
    }
    if (!fs.existsSync(schedulePath)) {
      fs.writeFileSync(schedulePath, JSON.stringify({ schedule: DEFAULT_SCHEDULE }, null, 2), 'utf8');
    }
    if (!fs.existsSync(topicsPath)) {
      fs.writeFileSync(topicsPath, JSON.stringify({ teachers: {} }, null, 2), 'utf8');
    }
    if (!fs.existsSync(dailyStatusPath)) {
      fs.writeFileSync(dailyStatusPath, JSON.stringify({ dates: {} }, null, 2), 'utf8');
    }
  }

  function readScheduleData() {
    ensureDataFiles();
    try {
      const parsed = JSON.parse(fs.readFileSync(schedulePath, 'utf8'));
      const list = Array.isArray(parsed.schedule) ? parsed.schedule : [];
      return { schedule: list };
    } catch (err) {
      return { schedule: [...DEFAULT_SCHEDULE] };
    }
  }

  function writeScheduleData(schedule) {
    ensureDataFiles();
    fs.writeFileSync(schedulePath, JSON.stringify({ schedule }, null, 2), 'utf8');
  }

  function getSchedule() {
    const { schedule } = readScheduleData();
    const sorted = [...schedule].sort((a, b) => (a.start_time || '').localeCompare(b.start_time || ''));
    return { schedule: sorted };
  }

  function buildNextClassId(schedule) {
    let maxNum = 0;
    for (const item of schedule) {
      const m = /^CLS_(\d+)$/i.exec(item.id || '');
      if (m) {
        const n = parseInt(m[1], 10);
        if (n > maxNum) maxNum = n;
      }
    }
    return `CLS_${String(maxNum + 1).padStart(2, '0')}`;
  }

  function normalizeSchedulePayload(payload, existingId) {
    const teacher = String(payload.teacher || '').trim();
    const subject = String(payload.subject || '').trim();
    const startTime = String(payload.start_time || payload.startTime || '').trim();
    const specificDate = payload.specific_date ? String(payload.specific_date).trim() : null;

    let batches = [];
    if (Array.isArray(payload.batches)) {
      batches = payload.batches.map((b) => String(b).trim()).filter(Boolean);
    } else if (typeof payload.batches === 'string') {
      batches = payload.batches.split(',').map((b) => b.trim()).filter(Boolean);
    }

    const days = Array.isArray(payload.days)
      ? payload.days.map((d) => String(d).trim()).filter(Boolean)
      : [];

    if (!teacher) throw new Error('Teacher name is required.');
    if (!subject) throw new Error('Subject is required.');
    if (!/^\d{2}:\d{2}$/.test(startTime)) throw new Error('Start time must be in HH:MM format.');
    if (days.length === 0 && !specificDate) {
      throw new Error('Select at least one day of week or a specific date.');
    }

    const item = {
      id: existingId,
      teacher,
      subject,
      batches: batches.length > 0 ? batches : ['General'],
      is_combined: payload.is_combined !== undefined ? Boolean(payload.is_combined) : batches.length > 1,
      days,
      start_time: startTime,
      display_time: payload.display_time || formatDisplayTime(startTime)
    };

    if (specificDate) {
      item.specific_date = specificDate;
    }
    return item;
  }

  function addScheduleItem(payload) {
    const { schedule } = readScheduleData();
    const id = buildNextClassId(schedule);
    const item = normalizeSchedulePayload(payload, id);
    schedule.push(item);
    writeScheduleData(schedule);
    return item;
  }

  function updateScheduleItem(id, payload) {
    const { schedule } = readScheduleData();
    const idx = schedule.findIndex((c) => c.id === id);
    if (idx === -1) return null;
    const updated = normalizeSchedulePayload(payload, id);
    schedule[idx] = updated;
    writeScheduleData(schedule);
    return updated;
  }

  function deleteScheduleItem(id) {
    const { schedule } = readScheduleData();
    const next = schedule.filter((c) => c.id !== id);
    if (next.length === schedule.length) return false;
    writeScheduleData(next);
    return true;
  }

  function readTeacherTopics() {
    ensureDataFiles();
    try {
      const parsed = JSON.parse(fs.readFileSync(topicsPath, 'utf8'));
      return { teachers: parsed.teachers && typeof parsed.teachers === 'object' ? parsed.teachers : {} };
    } catch (err) {
      return { teachers: {} };
    }
  }

  function recordTeacherTopic({ teacherId, teacherName, topic, classId = null, subject = null, date = null }) {
    const cleanTopic = String(topic || '').trim().toUpperCase();
    const cleanName = String(teacherName || '').trim();
    const cleanId = String(teacherId || cleanName.toLowerCase().replace(/[^a-z0-9]+/g, '-')).trim();
    if (!cleanId || !cleanTopic) {
      throw new Error('teacherId/teacherName and topic are required.');
    }

    const data = readTeacherTopics();
    const existing = data.teachers[cleanId] || {};
    const nowIso = new Date().toISOString();
    const recordDate = date || nowIso.slice(0, 10);

    data.teachers[cleanId] = {
      teacherId: cleanId,
      teacherName: cleanName || existing.teacherName || cleanId,
      lastTopic: cleanTopic,
      lastDate: recordDate,
      lastClassId: classId || existing.lastClassId || null,
      lastSubject: subject || existing.lastSubject || null,
      updatedAt: nowIso
    };

    fs.writeFileSync(topicsPath, JSON.stringify(data, null, 2), 'utf8');
    return data.teachers[cleanId];
  }

  function readDailyStatus() {
    ensureDataFiles();
    try {
      const parsed = JSON.parse(fs.readFileSync(dailyStatusPath, 'utf8'));
      return { dates: parsed.dates && typeof parsed.dates === 'object' ? parsed.dates : {} };
    } catch (err) {
      return { dates: {} };
    }
  }

  function setDailyStatus({ date, classId, created }) {
    const cleanDate = String(date || '').trim();
    const cleanClassId = String(classId || '').trim();
    if (!cleanDate || !cleanClassId) {
      throw new Error('date and classId are required.');
    }
    const data = readDailyStatus();
    if (!data.dates[cleanDate] || typeof data.dates[cleanDate] !== 'object') {
      data.dates[cleanDate] = {};
    }
    if (created) {
      data.dates[cleanDate][cleanClassId] = true;
    } else {
      delete data.dates[cleanDate][cleanClassId];
    }
    fs.writeFileSync(dailyStatusPath, JSON.stringify(data, null, 2), 'utf8');
    return data;
  }

  return {
    DEFAULT_SCHEDULE,
    schedulePath,
    topicsPath,
    dailyStatusPath,
    ensureDataFiles,
    getSchedule,
    addScheduleItem,
    updateScheduleItem,
    deleteScheduleItem,
    getTeacherTopics: readTeacherTopics,
    recordTeacherTopic,
    getDailyStatus: readDailyStatus,
    setDailyStatus
  };
}

module.exports = {
  DEFAULT_SCHEDULE,
  formatDisplayTime,
  createThumbnailStore
};
