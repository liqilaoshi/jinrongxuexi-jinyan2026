/**
 * 芝麻开门 · 一对一学习档案（Google Apps Script 网页应用）
 * 数据保存在 Google 表格里：Students / State / Attempts / Sessions / Comments / Games
 * 首次使用：运行一次 setup()，再按 README 部署为网页应用。
 */
const LESSON_ID = 'L2';
const LESSON_TITLE = '第二课 芝麻开门';

const SHEETS = {
  Students: ['id', 'name', 'salt', 'pinHash', 'created', 'active', 'note'],
  State: ['studentId', 'lessonId', 'json', 'updated'],
  Attempts: ['ts', 'studentId', 'lessonId', 'setId', 'score', 'total', 'detail'],
  Sessions: ['studentId', 'lessonId', 'date', 'section', 'seconds'],
  Comments: ['studentId', 'lessonId', 'itemId', 'text', 'ts', 'seen'],
  Games: ['ts', 'studentId', 'lessonId', 'game', 'studentScore', 'teacherScore']
};
const SKILLS = { vocab: '词汇运用', colloc: '词语搭配', listen: '听力理解', read: '阅读理解', grammar: '语法辨析', pattern: '句型造句' };
const SETS = {
  v: ['语境选词', 'vocab'], m: ['动词搭配', 'colloc'], l: ['听力判断', 'listen'], f: ['听力填表', 'listen'],
  s: ['阅读找词', 'vocab'], r: ['阅读判断', 'read'], g: ['语法改错', 'grammar'],
  pat1: ['句型：分别', 'pattern'], pat2: ['句型：受……影响', 'pattern'], pat3: ['句型：从……至……', 'pattern'], pat4: ['句型：高于……个百分点', 'pattern']
};
const QUIZ_SETS = ['v', 'm', 'l', 'f', 's', 'r', 'g'];
const SECTIONS = ['导入', '生词', '听力', '阅读', '句型', '讨论总结'];
const WRITING_IDS = [['w1', '导入问题1'], ['w2', '导入问题2'], ['r1', '阅读问答1'], ['r2', '阅读问答2'], ['r3', '阅读问答3'],
  ['p1', '句型：分别'], ['p2', '句型：受……影响'], ['p3', '句型：从……至……'], ['p4', '句型：高于……个百分点'],
  ['z1', '自由造句一'], ['z2', '自由造句二'], ['z3', '自由造句三'], ['d1', '数据描述'], ['d2', '讨论：利率变化'], ['d3', '今日总结'], ['d4', '课后邮件']];
const TIPS = {
  vocab: '词汇运用偏弱：建议每天用“收藏”的生词各造一个句子，下次课前做5分钟闪卡复习。',
  colloc: '动词搭配不稳：建议整理“动词+名词”搭配卡，课上用口头接力练习（老师说名词，学生说动词）。',
  listen: '听力理解偏弱：建议把录音分句慢速听写，先抓数字、账号、时间，再做判断题。',
  read: '阅读理解偏弱：建议先找每段的关键词和因果连接词，再用自己的话复述。',
  grammar: '语法辨析偏弱：建议集中做“改病句”，让学生先说出错在哪个位置，再重写。',
  pattern: '句型运用偏弱：每个句型按“模仿、替换、自由造句”三步练习，每天一句。'
};

/* ───────── 网页入口 ───────── */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('芝麻开门 · 学习档案')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function include(name) { return HtmlService.createHtmlOutputFromFile(name).getContent(); }

/* ───────── 初始化 ───────── */
function setup() {
  const ss = ss_();
  Object.keys(SHEETS).forEach(function (n) {
    const sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) sh.appendRow(SHEETS[n]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), SHEETS[n].length).setNumberFormat('@'); // 全部按文本保存，避免日期被自动转换
  });
  const P = PropertiesService.getScriptProperties();
  if (!P.getProperty('TEACHER_CODE')) {
    P.setProperty('TEACHER_CODE', randomCode_(8));
    Logger.log('已生成老师口令，请在“项目设置 > 脚本属性”中查看或修改 TEACHER_CODE。');
  }
  return '完成';
}

/* ───────── 登录 ───────── */
function api_login(role, name, pin) {
  const cache = CacheService.getScriptCache();
  name = String(name || '').trim();
  pin = String(pin || '');
  const failKey = 'fail_' + role + '_' + name.toLowerCase();
  if (num_(cache.get(failKey)) >= 5) return { ok: false, error: '尝试次数过多，请10分钟后再试。' };
  let sid = '', sname = '';
  if (role === 'teacher') {
    const code = PropertiesService.getScriptProperties().getProperty('TEACHER_CODE') || '';
    if (!code || !safeEq_(pin, code)) return fail_(cache, failKey);
  } else if (role === 'student') {
    const s = rows_('Students').find(function (r) { return String(r.name).toLowerCase() === name.toLowerCase() && String(r.active) !== 'FALSE'; });
    if (!s || !safeEq_(hash_(s.salt, pin), String(s.pinHash))) return fail_(cache, failKey);
    sid = s.id; sname = s.name;
  } else return { ok: false, error: '未知身份' };
  cache.remove(failKey);
  const token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('tok_' + token, JSON.stringify({ role: role, sid: sid }), 21600);
  return { ok: true, token: token, role: role, student: { id: sid, name: sname } };
}
function fail_(cache, key) {
  cache.put(key, String(num_(cache.get(key)) + 1), 600);
  return { ok: false, error: '名字或密码不正确。' };
}
function auth_(token, role) {
  const cache = CacheService.getScriptCache();
  const raw = token && cache.get('tok_' + token);
  if (!raw) throw new Error('SESSION_EXPIRED');
  const o = JSON.parse(raw);
  if (role && o.role !== role) throw new Error('FORBIDDEN');
  cache.put('tok_' + token, raw, 21600); // 每次使用后续期
  return o;
}

/* ───────── 学生接口 ───────── */
function api_load(token) {
  const a = auth_(token, 'student');
  const all = loadAll_();
  const stu = all.students.find(function (s) { return s.id === a.sid; });
  if (!stu) throw new Error('SESSION_EXPIRED');
  const st = all.states.find(function (x) { return x.studentId === a.sid; });
  return { state: parse_(st && st.json, {}), comments: commentsFor_(a.sid, all), progress: analyze_(stu, all).progress };
}

function api_sync(token, b) {
  const a = auth_(token, 'student');
  const sid = a.sid;
  b = b || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const now = new Date(), ts = now.toISOString();
    if (b.state) {
      if (String(b.state).length > 49000) throw new Error('笔记太长，请精简后再保存。');
      const hit = rows_('State').find(function (r) { return r.studentId === sid && r.lessonId === LESSON_ID; });
      const obj = { studentId: sid, lessonId: LESSON_ID, json: String(b.state), updated: ts };
      if (hit) update_('State', hit._row, obj); else append_('State', obj);
    }
    (b.attempts || []).slice(0, 50).forEach(function (x) {
      append_('Attempts', {
        ts: String(x.ts || ts), studentId: sid, lessonId: LESSON_ID, setId: String(x.setId).slice(0, 16),
        score: num_(x.score), total: num_(x.total),
        detail: JSON.stringify((x.detail || []).slice(0, 40).map(function (d) { return { k: String(d.k).slice(0, 30), ok: d.ok ? 1 : 0 }; }))
      });
    });
    if ((b.sessions || []).length) {
      const today = fmtDate_(now, 'yyyy-MM-dd');
      const srows = rows_('Sessions');
      b.sessions.slice(0, 10).forEach(function (x) {
        const sec = Math.min(num_(x.seconds), 900);
        const sect = String(x.section).slice(0, 10);
        if (sec <= 0) return;
        const hit = srows.find(function (r) { return r.studentId === sid && r.lessonId === LESSON_ID && r.date === today && r.section === sect; });
        if (hit) {
          hit.seconds = num_(hit.seconds) + sec;
          update_('Sessions', hit._row, hit);
        } else {
          const row = { studentId: sid, lessonId: LESSON_ID, date: today, section: sect, seconds: sec };
          row._row = append_('Sessions', row);
          srows.push(row);
        }
      });
    }
    (b.games || []).slice(0, 5).forEach(function (g) {
      append_('Games', { ts: ts, studentId: sid, lessonId: LESSON_ID, game: String(g.game).slice(0, 10), studentScore: num_(g.s), teacherScore: num_(g.t) });
    });
  } finally { lock.releaseLock(); }
  const all = loadAll_();
  const stu = all.students.find(function (s) { return s.id === sid; });
  return { ok: true, saved: new Date().toISOString(), progress: analyze_(stu, all).progress, comments: commentsFor_(sid, all) };
}

/* ───────── 老师接口 ───────── */
function api_students(token) {
  auth_(token, 'teacher');
  const all = loadAll_();
  return all.students.map(function (s) {
    const a = analyze_(s, all);
    return {
      id: s.id, name: s.name, active: s.active, created: s.created,
      lastActive: a.totals.lastActive, daysSince: a.totals.daysSince, minutes7: a.totals.minutes7,
      progress: a.progress.overall, mastery: a.mastery, alerts: a.advice.filter(function (x) { return x.level === 'warn'; }).length
    };
  });
}
function api_report(token, studentId) {
  auth_(token, 'teacher');
  const all = loadAll_();
  const stu = all.students.find(function (s) { return s.id === studentId; });
  if (!stu) throw new Error('找不到这位学生');
  return analyze_(stu, all);
}
function api_createStudent(token, name, pin) {
  auth_(token, 'teacher');
  name = String(name || '').trim();
  if (!name) throw new Error('请填写学生姓名');
  if (name.length > 20) throw new Error('姓名太长');
  if (rows_('Students').some(function (r) { return String(r.name).toLowerCase() === name.toLowerCase(); })) throw new Error('这个名字已经有账号了');
  pin = String(pin || '').trim() || String(Math.floor(100000 + Math.random() * 900000));
  if (pin.length < 6) throw new Error('密码至少6位');
  const salt = Utilities.getUuid().slice(0, 12), id = 'S' + Utilities.getUuid().slice(0, 8);
  append_('Students', { id: id, name: name, salt: salt, pinHash: hash_(salt, pin), created: new Date().toISOString(), active: 'TRUE', note: '' });
  return { id: id, name: name, pin: pin };
}
function api_resetPin(token, studentId, pin) {
  auth_(token, 'teacher');
  pin = String(pin || '').trim() || String(Math.floor(100000 + Math.random() * 900000));
  if (pin.length < 6) throw new Error('密码至少6位');
  const s = rows_('Students').find(function (r) { return r.id === studentId; });
  if (!s) throw new Error('找不到这位学生');
  s.salt = Utilities.getUuid().slice(0, 12);
  s.pinHash = hash_(s.salt, pin);
  update_('Students', s._row, s);
  return { pin: pin };
}
function api_setActive(token, studentId, active) {
  auth_(token, 'teacher');
  const s = rows_('Students').find(function (r) { return r.id === studentId; });
  if (!s) throw new Error('找不到这位学生');
  s.active = active ? 'TRUE' : 'FALSE';
  update_('Students', s._row, s);
  return { ok: true };
}
function api_comment(token, studentId, itemId, text) {
  auth_(token, 'teacher');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const hit = rows_('Comments').find(function (r) { return r.studentId === studentId && r.lessonId === LESSON_ID && r.itemId === itemId; });
    const obj = { studentId: studentId, lessonId: LESSON_ID, itemId: String(itemId).slice(0, 20), text: String(text || '').slice(0, 1000), ts: new Date().toISOString(), seen: 'FALSE' };
    if (hit) update_('Comments', hit._row, obj); else append_('Comments', obj);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/* ───────── 可选：每周邮件摘要（在触发器里定时运行 weeklyDigest）───────── */
function weeklyDigest() {
  const to = PropertiesService.getScriptProperties().getProperty('TEACHER_EMAIL');
  if (!to) return;
  const all = loadAll_();
  const lines = all.students.filter(function (s) { return s.active; }).map(function (s) {
    const a = analyze_(s, all);
    const flag = a.advice.filter(function (x) { return x.level === 'warn'; }).map(function (x) { return x.title; }).join('；');
    return s.name + '：近7天 ' + a.totals.minutes7 + ' 分钟，进度 ' + a.progress.overall + '%，综合正确率 ' + (a.mastery == null ? '无' : Math.round(a.mastery * 100) + '%') + (flag ? '。需要关注：' + flag : '');
  });
  MailApp.sendEmail(to, '芝麻开门 学习周报', lines.join('\n') || '暂无学生。');
}

/* ───────── 分析 ───────── */
function analyze_(stu, all) {
  const sid = stu.id, now = new Date();
  const at = all.attempts.filter(function (a) { return a.studentId === sid; }).sort(function (a, b) { return a.ts < b.ts ? -1 : 1; });
  const se = all.sessions.filter(function (x) { return x.studentId === sid; });
  const st = all.states.find(function (x) { return x.studentId === sid; });
  const state = parse_(st && st.json, {});
  const games = all.games.filter(function (g) { return g.studentId === sid; });

  // 学习时间
  const dayMap = {}, secMap = {};
  se.forEach(function (x) { dayMap[x.date] = (dayMap[x.date] || 0) + x.seconds; secMap[x.section] = (secMap[x.section] || 0) + x.seconds; });
  const byDay = [];
  for (let i = 13; i >= 0; i--) {
    const d = fmtDate_(new Date(now.getTime() - i * 864e5), 'yyyy-MM-dd');
    byDay.push({ date: d, minutes: min1_(dayMap[d] || 0) });
  }
  const totalSec = se.reduce(function (a, x) { return a + x.seconds; }, 0);
  const minutes7 = min1_(byDay.slice(7).reduce(function (a, x) { return a + (dayMap[x.date] || 0); }, 0));
  let streak = 0;
  for (let i = (dayMap[byDay[13].date] ? 0 : 1); i < 60; i++) {
    const d = fmtDate_(new Date(now.getTime() - i * 864e5), 'yyyy-MM-dd');
    if (dayMap[d]) streak++; else break;
  }
  const stamps = [];
  if (st && st.updated) stamps.push(String(st.updated));
  if (at.length) stamps.push(at[at.length - 1].ts);
  const lastActive = stamps.sort().pop() || (Object.keys(dayMap).sort().pop() || '');
  const daysSince = lastActive ? Math.max(0, Math.floor((now.getTime() - new Date(lastActive).getTime()) / 864e5)) : null;
  const sectionMin = SECTIONS.concat(['游戏']).map(function (s) { return { section: s, minutes: min1_(secMap[s] || 0) }; });

  // 各套练习与技能
  const bySet = {};
  at.forEach(function (a) { (bySet[a.setId] = bySet[a.setId] || []).push(a); });
  const pct = function (s, t) { return t ? s / t : null; };
  const sets = Object.keys(SETS).filter(function (k) { return bySet[k]; }).map(function (k) {
    const arr = bySet[k], f = arr[0], l = arr[arr.length - 1];
    let best = 0; arr.forEach(function (x) { best = Math.max(best, pct(x.score, x.total) || 0); });
    return { setId: k, label: SETS[k][0], skill: SETS[k][1], attempts: arr.length, first: pct(f.score, f.total), latest: pct(l.score, l.total), best: best };
  });
  const sk = {};
  Object.keys(bySet).forEach(function (k) {
    if (!SETS[k]) return;
    const arr = bySet[k], key = SETS[k][1];
    const o = sk[key] = sk[key] || { skill: key, label: SKILLS[key], ls: 0, lt: 0, fs: 0, ft: 0, n: 0 };
    o.n += arr.length;
    if (key === 'pattern') { arr.forEach(function (x) { o.ls += x.score; o.lt += x.total; }); }
    else { const f = arr[0], l = arr[arr.length - 1]; o.ls += l.score; o.lt += l.total; o.fs += f.score; o.ft += f.total; }
  });
  const skills = Object.keys(sk).map(function (k) {
    const o = sk[k], m = pct(o.ls, o.lt), f = pct(o.fs, o.ft);
    return { skill: k, label: o.label, attempts: o.n, mastery: m, first: f, delta: (m != null && f != null && o.n > 1) ? m - f : null };
  });
  let ls = 0, lt = 0;
  Object.keys(sk).forEach(function (k) { ls += sk[k].ls; lt += sk[k].lt; });
  const mastery = lt ? ls / lt : null;

  // 易错项与句型
  const miss = {};
  at.forEach(function (a) {
    if (a.setId.indexOf('pat') === 0) return;
    a.detail.forEach(function (d) { const o = miss[d.k] = miss[d.k] || { key: d.k, set: SETS[a.setId] ? SETS[a.setId][0] : a.setId, miss: 0, total: 0 }; o.total++; if (!d.ok) o.miss++; });
  });
  const weakItems = Object.keys(miss).map(function (k) { return miss[k]; }).filter(function (o) { return o.miss > 0 && o.miss / o.total >= 0.5; })
    .sort(function (a, b) { return b.miss - a.miss; }).slice(0, 12);
  const patterns = ['pat1', 'pat2', 'pat3', 'pat4'].map(function (k) {
    const arr = bySet[k] || [], pass = arr.reduce(function (a, x) { return a + x.score; }, 0);
    return { setId: k, label: SETS[k][0], tries: arr.length, pass: pass, rate: arr.length ? pass / arr.length : null };
  });

  // 笔记与造句
  const labels = state._lab || {};
  const comments = all.comments.filter(function (c) { return c.studentId === sid; });
  const cmt = function (id) { const c = comments.find(function (x) { return x.itemId === id; }); return c ? { text: c.text, ts: c.ts } : null; };
  const writings = WRITING_IDS.map(function (w) {
    return { id: w[0], label: String(labels[w[0]] || w[1]).slice(0, 60), text: String(state[w[0]] || ''), comment: cmt(w[0]) };
  });
  const filled = writings.filter(function (w) { return w.text.trim(); }).length;

  // 进度
  const doneSets = QUIZ_SETS.filter(function (k) { return bySet[k]; }).length;
  const visited = SECTIONS.filter(function (s) { return secMap[s] > 0; }).length;
  const overall = Math.round(doneSets / QUIZ_SETS.length * 45 + filled / WRITING_IDS.length * 35 + visited / SECTIONS.length * 20);
  const progress = { overall: overall, sets: doneSets, setsTotal: QUIZ_SETS.length, writings: filled, writingsTotal: WRITING_IDS.length, sections: visited, sectionsTotal: SECTIONS.length };

  const out = {
    student: { id: sid, name: stu.name, active: stu.active, created: stu.created },
    lesson: LESSON_TITLE,
    totals: { minutes: min1_(totalSec), minutes7: minutes7, activeDays: Object.keys(dayMap).length, streak: streak, lastActive: lastActive, daysSince: daysSince },
    byDay: byDay, sectionMin: sectionMin, progress: progress, mastery: mastery,
    skills: skills, sets: sets, weakItems: weakItems, patterns: patterns,
    notes: String(state.free || ''), stars: state.stars || [], prizes: state.prizes || [],
    writings: writings, lessonRemark: cmt('_lesson'),
    games: { played: games.length, wins: games.filter(function (g) { return g.studentScore > g.teacherScore; }).length },
    attempts: at.slice(-60).reverse().map(function (a) { return { ts: a.ts, label: SETS[a.setId] ? SETS[a.setId][0] : a.setId, score: a.score, total: a.total }; }),
    sessions: se.slice().sort(function (a, b) { return a.date < b.date ? 1 : -1; }).slice(0, 40).map(function (x) { return { date: x.date, section: x.section, minutes: min1_(x.seconds) }; })
  };
  out.advice = advice_(out, state);
  return out;
}

function advice_(a, state) {
  const list = [];
  const add = function (level, title, text) { list.push({ level: level, title: title, text: text }); };
  if (!a.totals.lastActive) { add('info', '尚未开始学习', '这位学生还没有学习记录。可以先发送账号，并约定第一次课后的复习时间。'); return list; }
  if (a.totals.daysSince >= 4) add('warn', '已经 ' + a.totals.daysSince + ' 天没有登录', '建议发消息提醒，并布置一个10分钟的小任务（复习收藏的生词或完成一道造句）。');
  if (a.totals.minutes7 < 60) add('warn', '近7天学习时间偏少（' + a.totals.minutes7 + ' 分钟）', '成人学生课后至少每周复习60到90分钟，效果才明显。可以把任务拆成每天15分钟。');
  else add('good', '近7天学习 ' + a.totals.minutes7 + ' 分钟', a.totals.streak >= 3 ? '已连续学习 ' + a.totals.streak + ' 天，保持得很好。' : '学习时间足够，可以提醒学生尽量每天都学一点。');
  const weak = a.skills.filter(function (s) { return s.mastery != null && s.mastery < 0.7; }).sort(function (x, y) { return x.mastery - y.mastery; });
  weak.forEach(function (s) { add('warn', s.label + '正确率 ' + Math.round(s.mastery * 100) + '%', TIPS[s.skill]); });
  a.patterns.filter(function (p) { return p.tries >= 2 && p.rate < 0.6; }).forEach(function (p) {
    add('warn', p.label + ' 造句通过率 ' + Math.round(p.rate * 100) + '%', '这个句型多次没有写出正确结构。建议下节课先口头模仿三个例句，再让学生替换成自己的工作场景。');
  });
  const repeat = a.weakItems.filter(function (w) { return w.miss >= 2; }).slice(0, 6);
  if (repeat.length) add('warn', '反复答错的项目', repeat.map(function (w) { return w.key + '（错' + w.miss + '次）'; }).join('、') + '。建议下节课开头用这些词语做3分钟热身。');
  if (a.progress.writings < Math.ceil(a.progress.writingsTotal / 2)) add('info', '书面输出还不够', '目前只完成了 ' + a.progress.writings + '/' + a.progress.writingsTotal + ' 项写作或造句。造句是巩固语法最直接的方式，建议每天至少写一句。');
  const grown = a.skills.filter(function (s) { return s.delta != null && s.delta >= 0.15; });
  grown.forEach(function (s) { add('good', s.label + '有进步', '从 ' + Math.round(s.first * 100) + '% 提高到 ' + Math.round(s.mastery * 100) + '%。可以在课上表扬，并适当提高难度。'); });
  if (a.stars.length) add('info', '已收藏 ' + a.stars.length + ' 个生词', a.stars.slice(0, 12).join('、') + (a.stars.length > 12 ? ' 等' : '') + '。下节课可以抽查这些词。');
  if (a.progress.overall >= 80 && a.mastery != null && a.mastery >= 0.8) add('good', '可以进入下一课', '进度和正确率都达到80%以上，建议开始新课，并在开头回顾本课两个句型。');
  else if (a.progress.overall >= 40) add('info', '下一课前的准备', weak.length ? '建议先巩固“' + weak[0].label + '”，再进入下一课。' : '继续完成未做的练习，再进入下一课。');
  return list;
}

/* ───────── 数据读写 ───────── */
function loadAll_() {
  return {
    students: rows_('Students').map(function (r) { return { id: r.id, name: r.name, created: r.created, active: String(r.active) !== 'FALSE' }; }),
    attempts: rows_('Attempts').map(function (r) { return { ts: String(r.ts), studentId: r.studentId, setId: String(r.setId), score: num_(r.score), total: num_(r.total), detail: parse_(r.detail, []) }; }),
    sessions: rows_('Sessions').map(function (r) { return { studentId: r.studentId, date: String(r.date), section: String(r.section), seconds: num_(r.seconds) }; }),
    states: rows_('State').map(function (r) { return { studentId: r.studentId, json: r.json, updated: String(r.updated) }; }),
    comments: rows_('Comments').map(function (r) { return { studentId: r.studentId, itemId: String(r.itemId), text: String(r.text), ts: String(r.ts) }; }),
    games: rows_('Games').map(function (r) { return { studentId: r.studentId, studentScore: num_(r.studentScore), teacherScore: num_(r.teacherScore) }; })
  };
}
function commentsFor_(sid, all) {
  return all.comments.filter(function (c) { return c.studentId === sid && c.text; }).map(function (c) { return { itemId: c.itemId, text: c.text, ts: c.ts }; });
}
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('缺少工作表 ' + name + '，请先运行 setup()');
  return sh;
}
function rows_(name) {
  const v = sheet_(name).getDataRange().getValues();
  const h = v.shift() || [];
  const out = [];
  v.forEach(function (r, i) {
    if (r[0] === '' || r[0] === undefined) return;
    const o = { _row: i + 2 };
    h.forEach(function (k, j) { o[k] = r[j] === undefined ? '' : r[j]; });
    out.push(o);
  });
  return out;
}
function append_(name, obj) {
  const sh = sheet_(name);
  sh.appendRow(SHEETS[name].map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
  return sh.getLastRow();
}
function update_(name, row, obj) {
  sheet_(name).getRange(row, 1, 1, SHEETS[name].length).setValues([SHEETS[name].map(function (k) { return obj[k] === undefined ? '' : obj[k]; })]);
}
function fmtDate_(d, f) { return Utilities.formatDate(d, Session.getScriptTimeZone(), f); }
function min1_(sec) { return Math.round(sec / 6) / 10; }
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function parse_(s, def) { try { return JSON.parse(s); } catch (e) { return def; } }
function hash_(salt, pin) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function safeEq_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
function randomCode_(n) {
  const c = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let s = '';
  for (let i = 0; i < n; i++) s += c.charAt(Math.floor(Math.random() * c.length));
  return s;
}