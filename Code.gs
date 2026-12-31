/**
 * تقييم مشاريع التخرج - الخادم (Google Apps Script)
 * شغّل الدالة setup مرة واحدة، ثم انشر المشروع كتطبيق ويب (راجع README).
 * كل الصلاحيات تُفرض هنا، وليس في صفحة الويب.
 */
var SH = {
  sup: { name: 'المشرفون', head: ['email', 'name', 'dept'] },
  vew: { name: 'المطلعون', head: ['email', 'name', 'title', 'dept'] }, // العميد: كل الأقسام. رئيس القسم: القسم المكتوب في dept فقط
  dep: { name: 'الأقسام', head: ['name'] },
  prj: { name: 'المشاريع', head: ['id', 'stage', 'title', 'term', 'supEmail', 'supName', 'students', 'members', 'created', 'prevId', 'dept'] },
  evl: { name: 'التقييمات', head: ['projectId', 'role', 'email', 'status', 'marks', 'notes', 'updated'] },
  pwd: { name: 'كلمات السر', head: ['email', 'salt', 'hash', 'by', 'updated'] }, // مشفّرة، لا يمكن قراءتها
  log: { name: 'السجل', head: ['time', 'email', 'action', 'projectId'] }
};
var MAX_STUDENTS = 10;
var DEPTS = ['علم الحاسوب', 'نظم المعلومات', 'الذكاء الاصطناعي']; // تُضاف مرة واحدة عند أول إعداد
var DRAFT = 'مسودة', FINAL = 'نهائي';

var RUBRIC = {
  1: {
    sup: [
      ['s1', 'الالتزام والتقدم', 'حضور الاجتماعات، وتسليم المهام في موعدها، والأخذ بالملاحظات', 15],
      ['s2', 'المساهمة الفردية', 'حجم عمل الطالب وجودته، مدعومًا بسجل عمل أو مسودات', 15],
      ['s3', 'العمل الجماعي والأمانة العلمية', 'التعاون، وتوثيق المصادر، والإفصاح عن استخدام أدوات الذكاء الاصطناعي', 10]
    ],
    team: [
      ['t1', 'المشكلة والمتطلبات', 'مشكلة واضحة، ونطاق محدد، ومتطلبات قابلة للقياس وموثقة المصدر', 10],
      ['t2', 'التحليل والتصميم', 'مخططات صحيحة، وقاعدة بيانات وواجهات تغطي المتطلبات، واتساق بين الفصول', 15],
      ['t3', 'خطة العمل والاختبار', 'جدول زمني واقعي للمرحلة الثانية، وتوزيع مهام، ومخاطر، وحالات اختبار', 10],
      ['t4', 'التقرير والمراجع', 'تنظيم ولغة سليمة، ودراسات سابقة كافية، وتوثيق صحيح', 10]
    ],
    ind: [
      ['i1', 'العرض', 'الوضوح وإدارة الوقت', 5],
      ['i2', 'الإجابة عن الأسئلة', 'فهم جزئه، وتبرير قرارات التصميم، ومعرفة أجزاء زملائه', 10]
    ]
  },
  2: {
    sup: [
      ['s1', 'الالتزام والتقدم', 'تنفيذ خطة مشروع التخرج (1)، وحضور الاجتماعات، والأخذ بالملاحظات', 15],
      ['s2', 'المساهمة الفردية', 'حجم عمل الطالب البرمجي أو التقني وجودته، مدعومًا بسجل المستودع', 15],
      ['s3', 'العمل الجماعي والأمانة العلمية', 'التعاون، والتصريح بالشيفرة المنقولة وبأدوات الذكاء الاصطناعي المستخدمة', 10]
    ],
    team: [
      ['t1', 'التصميم ومطابقته للتنفيذ', 'النظام يطابق التصميم المعتمد، والتغييرات عنه مبررة وموثقة', 15],
      ['t2', 'عمل النظام', 'الوظائف الأساسية مكتملة وتعمل مباشرة، والواجهة سهلة الاستخدام', 12],
      ['t3', 'الاختبار والجودة', 'نتائج اختبار موثقة، ومعالجة الأخطاء، وحماية البيانات والصلاحيات', 8],
      ['t4', 'التقرير والمراجع', 'تقرير محدّث يصف ما نُفّذ فعلًا، مع دليل استخدام ومراجع موثقة', 10]
    ],
    ind: [
      ['i1', 'العرض', 'الوضوح وإدارة الوقت وعرض النظام عمليًا', 5],
      ['i2', 'الإجابة عن الأسئلة', 'شرح الشيفرة أو الجزء الذي نفّذه، ومعرفة أجزاء زملائه', 10]
    ]
  }
};

/**
 * معايير ورقة كل دور: per لكل طالب، team موحدة للفريق.
 * مشروع التخرج (1): المشرف وحده يقيّم من 100. مشروع التخرج (2): المشرف 40 واللجنة 60.
 */
function crit_(stage, role) {
  var r = RUBRIC[stage];
  if (role === 'mem') return { per: r.ind, team: r.team };
  return stage === 1 ? { per: r.sup.concat(r.ind), team: r.team } : { per: r.sup, team: [] };
}

/* ---------- الإعداد ---------- */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SH).forEach(function (k) {
    var s = ss.getSheetByName(SH[k].name);
    if (!s) {
      ss.insertSheet(SH[k].name).appendRow(SH[k].head);
      if (k === 'dep') DEPTS.forEach(function (d) { append_('dep', { name: d }); });
    }
    else s.getRange(1, 1, 1, SH[k].head.length).setValues([SH[k].head]); // تحديث العناوين فقط
  });
  var me = norm_(Session.getEffectiveUser().getEmail());
  if (!rows_('sup').some(function (r) { return norm_(r.email) === me; })) append_('sup', { email: me, name: 'مشرف' });
  MailApp.getRemainingDailyQuota(); // لطلب إذن إرسال البريد الآن
}

function doGet() { return ContentService.createTextOutput('الخادم يعمل'); }

function doPost(e) {
  var out;
  memo_ = {};
  try {
    var q = JSON.parse(e.postData.contents);
    var pub = { requestCode: requestCode_, login: login_, loginPw: loginPw_ };
    var priv = { list: list_, project: project_, report: report_, saveProject: saveProject_, deleteProject: deleteProject_, saveEval: saveEval_, users: users_, setUser: setUser_, addDept: addDept_, logout: logout_ };
    if (pub.hasOwnProperty(q.action)) out = pub[q.action](q);
    else if (priv.hasOwnProperty(q.action)) {
      var email = session_(q.token);
      if (!email) out = { error: 'انتهت الجلسة. سجّل الدخول من جديد.', auth: true };
      else out = priv[q.action](q, email);
    } else fail_('طلب غير معروف');
  } catch (err) {
    out = { error: err && err.user ? err.message : 'حدث خطأ في الخادم. حاول مرة أخرى.' };
    if (!(err && err.user)) console.error(err);
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- الدخول برمز يصل بالبريد ---------- */
function requestCode_(q) {
  var email = norm_(q.email), c = CacheService.getScriptCache();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) fail_('اكتب بريدًا إلكترونيًا صحيحًا.');
  if (known_(email) && !c.get('wait_' + email)) {
    var code = String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 900000 + 100000);
    c.put('otp_' + email, code, 600);
    c.put('try_' + email, '0', 600);
    c.put('wait_' + email, '1', 60);
    MailApp.sendEmail(email, 'رمز الدخول - تقييم مشاريع التخرج', 'رمز الدخول: ' + code + '\nصالح لمدة 10 دقائق. لا تعطه لأي شخص.');
  }
  return { ok: true };
}

function login_(q) {
  return locked_(function () {
    var email = norm_(q.email), c = CacheService.getScriptCache();
    var code = c.get('otp_' + email), tries = Number(c.get('try_' + email) || 0);
    if (!code || tries >= 5) fail_('الرمز غير صالح أو انتهت مدته. اطلب رمزًا جديدًا.');
    if (code !== String(q.code || '').trim()) {
      c.put('try_' + email, String(tries + 1), 600);
      fail_('الرمز غير صحيح.');
    }
    c.remove('otp_' + email);
    return open_(email, 'دخول برمز البريد');
  });
}

function open_(email, how) {
  var token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, Date.now() + '|' + email, 21600);
  log_(email, how, '');
  return { token: token };
}
/** بريد صاحب الجلسة، أو فراغ إن انتهت أو تغيّرت كلمة السر بعد فتحها. */
function session_(token) {
  var c = CacheService.getScriptCache(), v = c.get('tok_' + String(token || ''));
  if (!v) return '';
  var i = v.indexOf('|'), email = v.slice(i + 1);
  return Number(v.slice(0, i)) < Number(c.get('rev_' + email) || 0) ? '' : email;
}

/* ---------- كلمات السر الثابتة ---------- */
function hash_(pw, salt) {
  var h = salt + pw;
  for (var i = 0; i < 200; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + h, Utilities.Charset.UTF_8));
  return h;
}
function loginPw_(q) {
  var email = norm_(q.email), pw = String(q.password || '').slice(0, 100), c = CacheService.getScriptCache();
  return locked_(function () {
    var tries = Number(c.get('ptry_' + email) || 0);
    if (tries >= 8) fail_('محاولات كثيرة. انتظر 15 دقيقة، أو ادخل برمز البريد.');
    var r = rows_('pwd').filter(function (x) { return x.email === email; })[0];
    if (!r || !known_(email) || hash_(pw, r.salt) !== r.hash) {
      c.put('ptry_' + email, String(tries + 1), 900);
      fail_('البريد أو كلمة السر غير صحيحة.');
    }
    c.remove('ptry_' + email);
    return open_(email, 'دخول بكلمة السر');
  });
}
function owner_() { return norm_(Session.getEffectiveUser().getEmail()); }
/** المسؤولون: مالك الجدول ورئيس القسم والعميد. */
function admin_(email) { return email === owner_() || !!viewer_(email); }

/** نطاق المشاهدة: all للعميد، أو قسم واحد لرئيس القسم، أو فراغ لمن لم يُحدد نطاقه. */
function scope_(email) {
  var v = rows_('vew').filter(function (r) { return norm_(r.email) === email; })[0];
  if (!v) return { all: false, dept: '' };
  if (v.dept) return { all: false, dept: dept_(v.dept) };
  return { all: email === owner_() || v.title.indexOf('عميد') >= 0, dept: '' };
}
/** من يدير كل الأقسام: مشرف النظام والعميد. */
function chief_(email) { return email === owner_() || scope_(email).all; }

function users_(q, email) {
  if (!admin_(email)) fail_('هذه الصفحة للمسؤولين فقط.');
  var all = chief_(email), mine = scope_(email).dept, u = {}, add = function (e, name, role, dept, show) {
    e = norm_(e);
    u[e] = u[e] || { email: e, name: '', roles: [], dept: '', show: false };
    u[e].name = u[e].name || name;
    u[e].show = u[e].show || all || !!show;
    if (u[e].roles.indexOf(role) < 0) u[e].roles.push(role);
    if (dept) u[e].dept = dept;
  };
  add(owner_(), '', 'مشرف النظام');
  rows_('sup').forEach(function (r) { var d = dept_(r.dept); add(r.email, r.name, 'مشرف', d, d && d === mine); });
  rows_('vew').forEach(function (r) { add(r.email, r.name, r.title || 'مطلع', dept_(r.dept), norm_(r.email) === email); });
  projects_().forEach(function (p) { p.members.forEach(function (m) { add(m.email, m.name, 'عضو لجنة', '', p.dept && p.dept === mine); }); });
  rows_('pwd').forEach(function (r) { if (u[r.email]) { u[r.email].updated = r.updated; u[r.email].by = r.by; } });
  return {
    users: Object.keys(u).map(function (e) { return u[e]; }).filter(function (x) { return x.show; }).map(function (x) { x.canSet = canSet_(email, x.email); x.isAdmin = admin_(x.email); return x; }),
    all: all, owner: email === owner_(), dept: mine, depts: depts_()
  };
}
/**
 * من يحدد كلمة السر: مشرف النظام للجميع، والعميد لغير المسؤولين،
 * ورئيس القسم لمحاضري قسمه ولأعضاء لجان خارجيين لا يشاركون إلا في قسمه.
 */
function canSet_(by, target) {
  if (by === owner_()) return true;
  if (admin_(target)) return false;
  var s = scope_(by);
  if (s.all) return true;
  if (!s.dept) return false;
  var sup = rows_('sup').filter(function (r) { return norm_(r.email) === target; })[0];
  if (sup) return dept_(sup.dept) === s.dept;
  return projects_().every(function (p) { return !role_(p, target) || p.dept === s.dept; });
}

function setUser_(q, email) {
  if (!admin_(email)) fail_('هذه الصفحة للمسؤولين فقط.');
  var t = norm_(q.email), pw = String(q.password || ''), name = text_(q.name, 100), role = String(q.role || ''), me = scope_(email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(t)) fail_('اكتب بريدًا إلكترونيًا صحيحًا.');
  if (pw && (pw.length < 8 || pw.length > 100)) fail_('كلمة السر 8 أحرف على الأقل.');
  if (['', 'sup', 'head', 'dean'].indexOf(role) < 0) fail_('صفة غير معروفة.');
  if (!pw && !role) fail_('اختر صفة أو اكتب كلمة سر.');
  if ((role === 'head' || role === 'dean') && email !== owner_()) fail_('تعيين رئيس القسم والعميد لمشرف النظام فقط.');
  if (!canSet_(email, t)) fail_(admin_(t) ? 'بيانات هذا المسؤول يغيّرها مشرف النظام فقط.' : 'هذا المستخدم ليس من قسمك. يغيّر بياناته العميد أو مشرف النظام.');
  var dept = chief_(email) ? dept_(q.dept) : me.dept;
  return locked_(function () {
    if (role) {
      var k = role === 'sup' ? 'sup' : 'vew';
      var old = rows_(k).filter(function (r) { return norm_(r.email) === t; })[0];
      if (!name && !old) fail_('اكتب الاسم.');
      if (role !== 'dean' && !dept) fail_('اختر القسم.');
      var rec = { email: t, name: name || old.name, dept: role === 'dean' ? '' : dept };
      if (k === 'vew') rec.title = role === 'dean' ? 'العميد' : 'رئيس القسم';
      if (old) update_(k, old._row, rec); else append_(k, rec);
      log_(email, { sup: 'محاضر مشرف', head: 'رئيس قسم', dean: 'عميد' }[role] + (rec.dept ? ' (' + rec.dept + ')' : '') + ': ' + t, '');
    }
    if (!pw) return { ok: true };
    if (!known_(t)) fail_('هذا البريد غير مسجل. اختر صفته، أو أضفه إلى لجنة مشروع أولًا.');
    var salt = Utilities.getUuid(), p = { email: t, salt: salt, hash: hash_(pw, salt), by: email, updated: new Date().toISOString() };
    var oldPw = rows_('pwd').filter(function (r) { return r.email === t; })[0];
    if (oldPw) update_('pwd', oldPw._row, p); else append_('pwd', p);
    var c = CacheService.getScriptCache();
    c.put('rev_' + t, String(Date.now()), 21600); // إنهاء الجلسات المفتوحة
    c.remove('ptry_' + t);
    log_(email, 'تحديد كلمة سر: ' + t, '');
    return { ok: true };
  });
}

function logout_(q) { CacheService.getScriptCache().remove('tok_' + q.token); return { ok: true }; }

/* ---------- الأقسام ---------- */
function deptKey_(s) { return String(s || '').trim().replace(/^قسم\s+/, '').replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/\s+/g, ' '); }
function depts_() { return rows_('dep').map(function (r) { return r.name.trim().replace(/^قسم\s+/, ''); }); }
/** الاسم المعتمد للقسم، أو فراغ إن لم يكن في القائمة. */
function dept_(s) { var k = deptKey_(s); return k ? depts_().filter(function (d) { return deptKey_(d) === k; })[0] || '' : ''; }
function addDept_(q, email) {
  if (!chief_(email)) fail_('إضافة الأقسام للعميد ومشرف النظام فقط.');
  var name = text_(q.name, 80).replace(/^قسم\s+/, '').replace(/\s+/g, ' ');
  if (name.length < 2) fail_('اكتب اسم القسم.');
  return locked_(function () {
    if (dept_(name)) fail_('هذا القسم موجود.');
    append_('dep', { name: name });
    log_(email, 'إضافة قسم: ' + name, '');
    return { ok: true };
  });
}

/* ---------- القراءة ---------- */
function list_(q, email) {
  var ev = evals_();
  var items = projects_().map(function (p) {
    var role = access_(p, email, ev);
    if (!role) return null;
    var mine = ev.filter(function (r) { return r.projectId === p.id && r.role === (role === 'view' ? 'sup' : role) && (role === 'view' || norm_(r.email) === email); })[0];
    var it = { id: p.id, stage: p.stage, title: p.title, term: p.term, dept: p.dept, role: role, status: mine ? mine.status : '' };
    if (role !== 'mem') {
      it.supName = p.supName;
      it.members = p.members.length;
      it.done = ev.filter(function (r) { return r.projectId === p.id && r.role === 'mem' && r.status === FINAL; }).length;
    }
    return it;
  }).filter(Boolean);
  return { email: email, canCreate: isSup_(email), viewer: viewer_(email), scope: scope_(email), depts: depts_(), myDept: myDept_(email), admin: admin_(email), pwd: rows_('pwd').filter(function (r) { return r.email === email; }).map(function (r) { return { by: r.by, updated: r.updated }; })[0] || null, maxStudents: MAX_STUDENTS, projects: items };
}

function project_(q, email) {
  var p = find_(q.id), ev = evals_(p.id), role = access_(p, email, ev), full = role !== 'mem';
  if (!role) fail_('لا تملك صلاحية على هذا المشروع.');
  // من يشاهد كل شيء (المشرف والمطلع) يستلم ورقة المشرف، وعضو اللجنة يستلم ورقته
  var mine = ev.filter(function (r) { return full ? r.role === 'sup' : r.role === 'mem' && r.email === email; })[0];
  var rub = RUBRIC[p.stage];
  var out = {
    id: p.id, stage: p.stage, title: p.title, term: p.term, dept: p.dept, depts: role === 'sup' ? depts_() : [], supName: p.supName, students: p.students, role: role, maxStudents: MAX_STUDENTS,
    rubric: full ? (p.stage === 1 ? rub : { sup: rub.sup }) : { team: rub.team, ind: rub.ind },
    mine: mine ? { status: mine.status, marks: mine.marks, notes: mine.notes } : null
  };
  // عضو اللجنة يستلم ورقته فقط. علامات المشرف وبقية الأعضاء لا تُرسل إليه أصلًا.
  if (full) {
    out.memRubric = { team: rub.team, ind: rub.ind };
    out.members = p.members.map(function (m) {
      var r = ev.filter(function (x) { return x.role === 'mem' && x.email === m.email; })[0];
      return { name: m.name, email: m.email, status: r ? r.status : '', marks: r ? r.marks : null, notes: r ? r.notes : '',
        totals: r && r.status === FINAL ? totals_(p, 'mem', r.marks) : null };
    });
    out.canEdit = role === 'sup' && !ev.some(function (r) { return r.role === 'mem'; });
    out.result = result_(p, mine, out.members);
    var next = next_(p.id);
    out.prevId = p.prevId;
    out.nextId = next ? next.id : '';
    out.canPromote = role === 'sup' && p.stage === 1 && !next && out.result.every(function (r) { return r.final !== null; });
  }
  return out;
}

/** بيانات تقرير الطباعة لعدة مشاريع: للمشرف على مشاريعه، ولرئيس القسم والعميد. */
function report_(q, email) {
  var ids = Array.isArray(q.ids) ? q.ids.slice(0, 300) : [], ok = {};
  var ev = evals_();
  projects_().forEach(function (p) { var r = access_(p, email, ev); ok[p.id] = r === 'sup' || r === 'view'; });
  return { projects: ids.filter(function (id) { return ok[id] === true; }).map(function (id) { return project_({ id: id }, email); }) };
}

function result_(p, mine, members) {
  var sup = mine && mine.status === FINAL ? totals_(p, 'sup', mine.marks) : null;
  if (p.stage === 1) return p.students.map(function (s, i) { return { sup: null, avg: null, final: sup ? sup[i] : null }; });
  var all = members.length > 0 && members.every(function (m) { return m.totals; });
  return p.students.map(function (s, i) {
    var avg = all ? members.reduce(function (a, m) { return a + m.totals[i]; }, 0) / members.length : null;
    return { sup: sup ? sup[i] : null, avg: avg === null ? null : Math.round(avg * 100) / 100,
      final: sup && all ? Math.round(sup[i] + avg) : null };
  });
}

function totals_(p, role, marks) {
  var cr = crit_(p.stage, role);
  return p.students.map(function (s, i) {
    var t = 0;
    cr.per.forEach(function (c) { t += marks[c[0]][i]; });
    cr.team.forEach(function (c) { t += marks[c[0]]; });
    return t;
  });
}

/* ---------- الكتابة ---------- */
function saveProject_(q, email) {
  if (!isSup_(email)) fail_('إضافة المشاريع للمشرفين فقط.');
  var d = q.data || {};
  var students = (d.students || []).map(function (s) { return { name: text_(s.name, 100), no: text_(s.no, 30) }; }).filter(function (s) { return s.name; });
  var members = (d.members || []).map(function (m) { return { name: text_(m.name, 100), email: norm_(m.email) }; }).filter(function (m) { return m.name || m.email; });
  var title = text_(d.title, 300), stage = Number(d.stage);
  if (stage === 1) members = []; // لا لجنة في مشروع التخرج (1)
  if (!title) fail_('اكتب عنوان المشروع.');
  if (stage !== 1 && stage !== 2) fail_('اختر مرحلة المشروع.');
  if (students.length < 1 || students.length > MAX_STUDENTS) fail_('أدخل من طالب واحد إلى ' + MAX_STUDENTS + ' طلاب.');
  if (stage === 2 && members.length < 1 || members.length > 3) fail_('أدخل من عضو إلى ثلاثة أعضاء لجنة.');
  var dept = dept_(d.dept);
  if (!dept && depts_().length) fail_('اختر قسم المشروع.');
  var seen = {};
  members.forEach(function (m) {
    if (!m.name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(m.email)) fail_('أدخل اسم كل عضو لجنة وبريدًا صحيحًا له.');
    if (m.email === email) fail_('لا يمكن أن يكون المشرف عضوًا في لجنة مشروعه.');
    if (seen[m.email]) fail_('بريد عضو اللجنة مكرر.');
    seen[m.email] = true;
  });
  return locked_(function () {
    var rec = { stage: stage, title: title, dept: dept, term: text_(d.term, 60), students: JSON.stringify(students), members: JSON.stringify(members) };
    if (d.id) {
      var p = find_(d.id);
      if (role_(p, email) !== 'sup') fail_('لا تملك صلاحية على هذا المشروع.');
      var ev = evals_(p.id);
      if (ev.some(function (r) { return r.role === 'mem'; })) fail_('بدأت اللجنة التقييم، فلا يمكن تعديل بيانات المشروع.');
      if (p.stage !== stage && (p.prevId || next_(p.id))) fail_('المشروع مرتبط بمرحلته الأخرى، فلا يمكن تغيير المرحلة.');
      if (ev.length) { // للمشرف مسودة أو ورقة معتمدة
        if (p.stage !== stage) fail_('بدأت رصد العلامات، فلا يمكن تغيير المرحلة.');
        // العلامات محفوظة بترتيب الطلاب، فلا يُحذف طالب سابق من مكانه
        if (p.students.some(function (s, i) { return !text_((d.students[i] || {}).name, 100); })) fail_('بدأت رصد العلامات، فلا يمكن حذف طالب. يمكنك إضافة طلاب فقط.');
        if (students.length > p.students.length && ev[0].status === FINAL) fail_('اعتمدت تقييمك نهائيًا، فلا يمكن إضافة طلاب.');
      }
      update_('prj', p._row, rec);
      log_(email, 'تعديل مشروع', p.id);
      return { id: p.id };
    }
    if (d.prevId) { // ترحيل من مشروع التخرج (1) إلى (2)
      if (stage !== 2) fail_('الترحيل يكون إلى مشروع التخرج (2).');
      if (!project_({ id: d.prevId }, email).canPromote) fail_('يمكن الترحيل مرة واحدة، بعد اعتماد تقييم مشروع التخرج (1).');
      rec.prevId = d.prevId;
    }
    rec.id = Utilities.getUuid();
    rec.supEmail = email;
    rec.supName = rows_('sup').filter(function (r) { return norm_(r.email) === email; })[0].name;
    rec.created = new Date().toISOString();
    append_('prj', rec);
    log_(email, rec.prevId ? 'ترحيل إلى مشروع التخرج (2)' : 'إضافة مشروع', rec.id);
    return { id: rec.id };
  });
}

function deleteProject_(q, email) {
  return locked_(function () {
    var p = find_(q.id);
    if (role_(p, email) !== 'sup') fail_('لا تملك صلاحية على هذا المشروع.');
    if (evals_(p.id).length) fail_('لا يمكن حذف مشروع رُصدت له علامات.');
    sheet_('prj').deleteRow(p._row);
    delete memo_.prj;
    log_(email, 'حذف مشروع', p.id);
    return { ok: true };
  });
}

/** يحفظ ورقة صاحب الجلسة فقط: الدور والبريد من الجلسة، لا من الطلب. */
function saveEval_(q, email) {
  return locked_(function () {
    var p = find_(q.id), role = role_(p, email);
    if (!role) fail_('لا تملك صلاحية على هذا المشروع.');
    var old = evals_(p.id).filter(function (r) { return r.role === role && r.email === email; })[0];
    if (old && old.status === FINAL) fail_('اعتمدت هذا التقييم نهائيًا، فلا يمكن تعديله.');
    var final = q.final === true, src = q.marks || {}, cr = crit_(p.stage, role), marks = {};
    var one = function (v, c) {
      if (v === '' || v === null || v === undefined) {
        if (final) fail_('أكمل كل العلامات قبل الاعتماد. الناقص: ' + c[1]);
        return null;
      }
      if (typeof v !== 'number' || Math.floor(v) !== v || v < 0 || v > c[3]) fail_('علامة "' + c[1] + '" يجب أن تكون عددًا صحيحًا من 0 إلى ' + c[3] + '.');
      return v;
    };
    cr.per.forEach(function (c) {
      var a = Array.isArray(src[c[0]]) ? src[c[0]] : [];
      marks[c[0]] = p.students.map(function (s, i) { return one(a[i], c); });
    });
    cr.team.forEach(function (c) { marks[c[0]] = one(src[c[0]], c); });
    var rec = { projectId: p.id, role: role, email: email, status: final ? FINAL : DRAFT, marks: JSON.stringify(marks), notes: text_(q.notes, 2000), updated: new Date().toISOString() };
    if (old) update_('evl', old._row, rec); else append_('evl', rec);
    log_(email, final ? 'اعتماد نهائي' : 'حفظ مسودة', p.id);
    return { ok: true };
  });
}

/* ---------- أدوات ---------- */
function fail_(m) { var e = new Error(m); e.user = true; throw e; }
function norm_(s) { return String(s || '').trim().toLowerCase(); }
function text_(s, n) { return String(s === null || s === undefined ? '' : s).trim().slice(0, n); }
function isSup_(email) { return rows_('sup').some(function (r) { return norm_(r.email) === email; }); }
function known_(email) { return email === owner_() || isSup_(email) || !!viewer_(email) || projects_().some(function (p) { return role_(p, email); }); }
function role_(p, email) {
  if (norm_(p.supEmail) === email) return 'sup';
  return p.members.some(function (m) { return m.email === email; }) ? 'mem' : '';
}
function viewer_(email) {
  var v = rows_('vew').filter(function (r) { return norm_(r.email) === email; })[0];
  return v ? (v.title || v.name || 'مطلع') : '';
}
/** صلاحية المشاهدة. إن كان المطلع عضوًا في لجنة المشروع، فلا يرى علامات غيره إلا بعد اعتماد ورقته. */
function access_(p, email, ev) {
  var r = role_(p, email);
  if (r === 'sup') return r;
  var s = scope_(email);
  if (!s.all && !(s.dept && s.dept === p.dept)) return r;
  if (r === 'mem' && !ev.some(function (x) { return x.projectId === p.id && x.role === 'mem' && norm_(x.email) === email && x.status === FINAL; })) return r;
  return 'view';
}
function myDept_(email) { var r = rows_('sup').filter(function (x) { return norm_(x.email) === email; })[0]; return r ? dept_(r.dept) : ''; }
function projects_() {
  var d = {}, sup = {};
  // قسم المشروع يختاره المشرف حسب طلابه. المشاريع القديمة بلا قسم تتبع قسم مشرفها.
  var canon = function (x) { return d[x] === undefined ? (d[x] = dept_(x)) : d[x]; };
  rows_('sup').forEach(function (r) { sup[norm_(r.email)] = canon(r.dept); });
  return rows_('prj').map(function (r) { r.stage = Number(r.stage); r.dept = r.dept ? canon(r.dept) : sup[norm_(r.supEmail)] || ''; r.students = JSON.parse(r.students); r.members = r.stage === 1 ? [] : JSON.parse(r.members); return r; });
}
function next_(id) { return projects_().filter(function (x) { return x.prevId === id; })[0]; }
function find_(id) {
  var p = projects_().filter(function (x) { return x.id === id; })[0];
  if (!p) fail_('المشروع غير موجود.');
  return p;
}
function evals_(id) {
  var stage = {};
  projects_().forEach(function (p) { stage[p.id] = p.stage; });
  return rows_('evl').filter(function (r) { return stage[r.projectId] && (!id || r.projectId === id) && !(stage[r.projectId] === 1 && r.role === 'mem'); }).map(function (r) {
    r.email = norm_(r.email); r.marks = JSON.parse(r.marks);
    // ورقة قديمة لمشروع التخرج (1) اعتُمدت من 40 فقط: تعود مسودة ليكملها المشرف
    if (stage[r.projectId] === 1 && r.status === FINAL && r.marks.t1 === undefined) r.status = DRAFT;
    return r;
  });
}
function sheet_(k) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH[k].name); }
var memo_ = {}; // قراءة كل ورقة مرة واحدة في الطلب الواحد
function rows_(k) {
  if ((k === 'vew' || k === 'pwd' || k === 'dep') && !sheet_(k)) return []; // قبل إعادة تشغيل setup
  var v = memo_[k] || (memo_[k] = sheet_(k).getDataRange().getValues()), h = SH[k].head;
  return v.slice(1).map(function (r, i) {
    var o = { _row: i + 2 };
    h.forEach(function (c, j) { o[c] = String(r[j] === undefined ? '' : r[j]); });
    return o;
  }).filter(function (o) { return o[h[0]]; });
}
// الفاصلة العليا تجعل القيمة نصًا، فلا تُنفَّذ كمعادلة في الجدول
function cells_(k, o) { return SH[k].head.map(function (c) { return "'" + (o[c] === undefined ? '' : o[c]); }); }
function append_(k, o) { sheet_(k).appendRow(cells_(k, o)); delete memo_[k]; }
function update_(k, row, o) {
  var cur = rows_(k).filter(function (r) { return r._row === row; })[0];
  Object.keys(o).forEach(function (c) { cur[c] = o[c]; });
  sheet_(k).getRange(row, 1, 1, SH[k].head.length).setValues([cells_(k, cur)]);
  delete memo_[k];
}
function log_(email, action, id) { append_('log', { time: new Date().toISOString(), email: email, action: action, projectId: id }); }
function locked_(fn) {
  var l = LockService.getScriptLock();
  if (!l.tryLock(15000)) fail_('الخادم مشغول. حاول بعد لحظات.');
  memo_ = {};
  try { var r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); }
}
