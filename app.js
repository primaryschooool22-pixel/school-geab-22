/* =====================================================================
   إشعارات وأعذار الغياب — منصة مدرسة واحدة
   ملفات ثابتة (HTML/CSS/JS) تعمل مع Supabase مباشرة، وتُنشر على Render Static Site.

   ▼▼▼ الإعداد الوحيد المطلوب: رابط مشروع Supabase والمفتاح العام (Publishable key) ▼▼▼
   من Supabase: Project Settings ← API Keys. لا تضع Secret key أو service_role هنا أبدًا.
   ===================================================================== */
const CONFIG = Object.assign(
  {
    SUPABASE_URL: 'https://hfbfzrthifrajckmdqjs.supabase.co',
    SUPABASE_PUBLISHABLE_KEY: 'sb_publishable_USxn7HY1E88mBtseQ_ocbQ_4iBFIygT',
  },
  window.APP_CONFIG || {},
);
/* ▲▲▲ نهاية الإعداد ▲▲▲ */

(() => {
  'use strict';

  // مكتبة Excel تُحمّل عند الحاجة فقط — إصدار ثابت مع بصمة تحقق (SRI)
  const EXCELJS = {
    src: 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js',
    integrity: 'sha384-Pqp51FUN2/qzfxZxBCtF0stpc9ONI6MYZpVqmo8m20SoaQCzf+arZvACkLkirlPz',
  };
  const TZ = 'Asia/Riyadh';
  const MAX_FILE = 5 * 1024 * 1024;
  const STAFF_KEY = 'abs_staff_token';
  const GENERIC = 'حدث خطأ غير متوقع، يرجى المحاولة مرة أخرى.';
  const NETWORK = 'تعذر الاتصال بالخادم. تحقق من الإنترنت ثم حاول مرة أخرى.';

  const STATUS = { pending: 'قيد المراجعة', approved: 'مقبول', rejected: 'مرفوض' };
  const TYPES = [
    ['sick_leave', 'إجازة مرضية'],
    ['companion_leave', 'إجازة مرافقة'],
    ['bereavement', 'إجازة وفاة لأحد الأقارب حتى الدرجة الثالثة'],
    ['hospital_visit', 'مراجعة مستشفى أو مركز صحي'],
    ['government_visit', 'مراجعة دائرة حكومية'],
    ['competition', 'المشاركة في مسابقات محلية أو دولية'],
    ['qiyas_test', 'اختبار قياس'],
    ['disaster', 'حدوث كارثة، مثل الحريق أو غيره'],
    ['health_conditions', 'ظروف صحية'],
    ['other', 'أخرى'],
  ];
  const TYPE_LABEL = Object.fromEntries(TYPES);
  const typeText = (t, other) => (t === 'other' && other ? `أخرى: ${other}` : TYPE_LABEL[t] || t || '—');
  const RELATIONS = ['الأب', 'الأم', 'الأخ', 'الأخت', 'الجد', 'الجدة', 'أخرى'];

  // المراحل الدراسية والصفوف التي تُبنى تلقائيًا منها
  const KG = ['المستوى الأول (روضة)', 'المستوى الثاني (روضة)', 'المستوى الثالث (روضة)'];
  const STAGES = [
    ['kindergarten', 'رياض الأطفال', KG],
    ['early_childhood', 'الطفولة المبكرة', [...KG, 'الأول الابتدائي', 'الثاني الابتدائي', 'الثالث الابتدائي']],
    ['primary', 'الابتدائية', ['الأول الابتدائي', 'الثاني الابتدائي', 'الثالث الابتدائي', 'الرابع الابتدائي', 'الخامس الابتدائي', 'السادس الابتدائي']],
    ['intermediate', 'المتوسطة', ['الأول المتوسط', 'الثاني المتوسط', 'الثالث المتوسط']],
    ['secondary', 'الثانوية', ['الأول الثانوي', 'الثاني الثانوي', 'الثالث الثانوي']],
  ];
  const ORDINALS = ['الأول', 'الثاني', 'الثالث', 'الرابع', 'الخامس', 'السادس'];

  // كلمات تتغير حسب نوع المدرسة (بنين/بنات)
  const WORDS = {
    girls: {
      student: 'الطالبة', students: 'الطالبات', aStudent: 'طالبة', child: 'ابنتكم', present: 'حاضرة', absent: 'غائبة',
      principal: 'مديرة المدرسة', staff: 'الموظفات', aStaff: 'موظفة', school: 'مدرسة بنات',
    },
    boys: {
      student: 'الطالب', students: 'الطلاب', aStudent: 'طالب', child: 'ابنكم', present: 'حاضر', absent: 'غائب',
      principal: 'مدير المدرسة', staff: 'الموظفين', aStaff: 'موظف', school: 'مدرسة بنين',
    },
  };

  let settings = { school_name: '', directorate: '', gender: 'girls', stages: ['primary'], logo_url: null, whatsapp: null, has_principal: true };
  const W = (k) => WORDS[settings.gender === 'boys' ? 'boys' : 'girls'][k];
  const gradesList = () => {
    const out = [];
    for (const [k, , g] of STAGES) if ((settings.stages || []).includes(k)) for (const x of g) if (!out.includes(x)) out.push(x);
    return out;
  };

  // =====================================================================
  // أدوات DOM — كل النصوص تُضاف بـ textContent (لا innerHTML لأي نص)
  // =====================================================================
  function h(tag, props, ...kids) {
    const el = document.createElement(tag);
    if (props) {
      for (const [k, v] of Object.entries(props)) {
        if (v === null || v === undefined || v === false) continue;
        if (k === 'class') el.className = v;
        else if (k === 'text') el.textContent = v;
        else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
        else if (k === 'value') el.value = v;
        else if (['checked', 'disabled', 'selected', 'hidden', 'required', 'multiple'].includes(k)) el[k] = !!v;
        else el.setAttribute(k, v === true ? '' : String(v));
      }
    }
    add(el, kids);
    return el;
  }
  function add(el, ...kids) {
    for (const c of kids.flat(Infinity)) {
      if (c === null || c === undefined || c === false) continue;
      el.append(c instanceof Node ? c : document.createTextNode(String(c)));
    }
    return el;
  }
  function fill(el, ...kids) {
    el.replaceChildren();
    return add(el, ...kids);
  }
  function mount(node) {
    document.querySelectorAll('.modal-bg').forEach((m) => m.remove());
    document.getElementById('app').replaceChildren(node);
    window.scrollTo(0, 0);
  }
  const spinner = () => h('span', { class: 'spinner', 'aria-hidden': 'true' });
  const loading = (t = 'جارٍ التحميل...') => h('div', { class: 'center-box' }, spinner(), h('span', { text: t }));
  const alertBox = (kind, ...kids) => h('div', { class: `alert alert-${kind}`, role: kind === 'error' ? 'alert' : 'status' }, ...kids);
  const empty = (t) => h('div', { class: 'empty', text: t });
  const badge = (cls, t) => h('span', { class: `badge b-${cls}`, text: t });
  const statusBadge = (s) => (s ? badge(s, STATUS[s] || s) : badge('none', 'لا يوجد عذر'));

  let toastTimer;
  function toast(msg, kind = '') {
    const t = document.getElementById('toast');
    t.textContent = msg;
    t.className = `toast ${kind}`;
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => (t.hidden = true), 3500);
  }
  function field(label, input, { req = false, hint = null } = {}) {
    const id = input.id || `f${Math.random().toString(36).slice(2, 9)}`;
    input.id = id;
    return h('div', { class: 'field' }, h('label', { for: id }, label, req ? h('span', { class: 'req', text: '*' }) : null), input, hint ? h('div', { class: 'hint', text: hint }) : null);
  }
  function selectEl(options, value, props = {}) {
    const s = h('select', { class: 'select', ...props });
    for (const [v, t] of options) s.append(h('option', { value: v, text: t, selected: String(v) === String(value ?? '') }));
    return s;
  }
  function busy(btn, on, label) {
    btn.disabled = on;
    fill(btn, ...(on ? [spinner(), ' '] : []), label);
  }
  function modal(title, body, { wide = false } = {}) {
    const close = () => {
      bg.remove();
      document.removeEventListener('keydown', onKey);
    };
    const onKey = (e) => e.key === 'Escape' && close();
    const bg = h('div', { class: 'modal-bg', onmousedown: (e) => e.target === bg && close() },
      h('div', { class: `modal${wide ? ' wide' : ''}`, role: 'dialog', 'aria-modal': 'true', 'aria-label': title },
        h('div', { class: 'modal-head' }, h('h2', { text: title }), h('button', { class: 'btn btn-sm', type: 'button', onclick: close, 'aria-label': 'إغلاق', text: '✕' })),
        body));
    document.addEventListener('keydown', onKey);
    document.body.append(bg);
    const first = bg.querySelector('input, select, textarea');
    if (first) setTimeout(() => first.focus(), 30);
    return close;
  }
  function confirmBox(msg, okLabel = 'تأكيد', danger = false) {
    return new Promise((resolve) => {
      let done = false;
      const ok = h('button', { class: `btn ${danger ? 'btn-danger' : 'btn-primary'}`, text: okLabel });
      const cancel = h('button', { class: 'btn', text: 'إلغاء' });
      const close = modal('تأكيد', h('div', {}, h('p', { class: 'pre', text: msg }), h('div', { class: 'actions' }, ok, cancel)));
      ok.onclick = () => { done = true; close(); resolve(true); };
      cancel.onclick = () => { close(); resolve(false); };
      setTimeout(() => { if (!done && !document.body.contains(ok)) resolve(false); }, 60000);
    });
  }
  async function copyText(t) {
    try {
      await navigator.clipboard.writeText(t);
      toast('تم النسخ', 'success');
    } catch {
      toast('تعذر النسخ تلقائيًا، انسخ النص يدويًا', 'error');
    }
  }

  // =====================================================================
  // التواريخ والأرقام
  // =====================================================================
  function todayISO() {
    const p = new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(new Date());
    const g = (t) => p.find((x) => x.type === t).value;
    return `${g('year')}-${g('month')}-${g('day')}`;
  }
  const addDays = (iso, n) => {
    const d = new Date(`${iso}T12:00:00Z`);
    d.setUTCDate(d.getUTCDate() + n);
    return d.toISOString().slice(0, 10);
  };
  const isISO = (s) => /^\d{4}-\d{2}-\d{2}$/.test(String(s || ''));
  function fmtDate(iso, weekday = false) {
    if (!iso) return '—';
    const d = new Date(`${String(iso).slice(0, 10)}T12:00:00Z`);
    if (Number.isNaN(d.getTime())) return '—';
    return new Intl.DateTimeFormat('ar-SA-u-ca-gregory-nu-latn', { timeZone: 'UTC', ...(weekday ? { weekday: 'long' } : {}), year: 'numeric', month: 'long', day: 'numeric' }).format(d);
  }
  function fmtTime(ts) {
    if (!ts) return '';
    return new Intl.DateTimeFormat('ar-SA-u-ca-gregory-nu-latn', { timeZone: TZ, hour: 'numeric', minute: '2-digit', day: 'numeric', month: 'short' }).format(new Date(ts));
  }
  const toLatin = (s) => String(s ?? '').replace(/[٠-٩]/g, (d) => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[۰-۹]/g, (d) => '۰۱۲۳۴۵۶۷۸۹'.indexOf(d));
  const digits = (s) => toLatin(s).replace(/\D/g, '');
  function phoneIntl(s) {
    let d = digits(s);
    if (/^009665\d{8}$/.test(d)) d = d.slice(2);
    if (/^05\d{8}$/.test(d)) d = `966${d.slice(1)}`;
    if (/^5\d{8}$/.test(d)) d = `966${d}`;
    return /^9665\d{8}$/.test(d) ? d : null;
  }
  const phoneLocal = (p) => (p && /^9665\d{8}$/.test(p) ? `0${p.slice(3)}` : p || '');
  const classLabel = (g, s) => `${g} — فصل ${s}`;

  // =====================================================================
  // Supabase
  // =====================================================================
  const configured = /^https?:\/\/.+/.test(CONFIG.SUPABASE_URL) && !CONFIG.SUPABASE_URL.includes('YOUR-PROJECT-REF') && !String(CONFIG.SUPABASE_PUBLISHABLE_KEY).includes('REPLACE_ME');
  const sb = configured && window.supabase
    ? window.supabase.createClient(CONFIG.SUPABASE_URL, CONFIG.SUPABASE_PUBLISHABLE_KEY, {
        auth: { persistSession: true, autoRefreshToken: true, detectSessionInUrl: false, storageKey: 'abs-principal-auth' },
      })
    : null;

  const session = { mode: null, token: null, me: null };
  class AppError extends Error {
    constructor(msg, code) {
      super(msg);
      this.code = code;
    }
  }
  function errText(e) {
    if (!e) return GENERIC;
    const m = String(e.message || '');
    if (/Failed to fetch|NetworkError|Load failed|fetch/i.test(m) && !/[؀-ۿ]/.test(m)) return NETWORK;
    if (/[؀-ۿ]/.test(m)) return m;
    if (/Invalid login credentials/i.test(m)) return 'البريد أو كلمة المرور غير صحيحة.';
    if (/Email not confirmed/i.test(m)) return 'لم يتم تفعيل البريد بعد. افتح رسالة التفعيل في بريدك ثم سجّل الدخول.';
    if (/already registered|already exists/i.test(m)) return 'هذا البريد مسجل مسبقًا، استخدم تسجيل الدخول.';
    if (/Password should be|weak/i.test(m)) return 'كلمة المرور ضعيفة، استخدم 8 أحرف على الأقل.';
    if (/exceeded the maximum|too large|413/i.test(m)) return 'حجم الملف أكبر من المسموح.';
    if (/mime|415/i.test(m)) return 'نوع الملف غير مسموح.';
    if (/rate limit|too many/i.test(m)) return 'محاولات كثيرة، يرجى الانتظار قليلًا ثم المحاولة.';
    return GENERIC;
  }
  // الدوال التي تحتاج رمز جلسة الموظف (أو حساب المدير)
  const SCOPED = new Set(['abs_me', 'abs_classes', 'abs_students', 'abs_day', 'abs_mark', 'abs_mark_rest_present', 'abs_notified', 'abs_excuses_list', 'abs_report', 'abs_dashboard']);
  async function rpc(fn, args = {}) {
    if (!sb) throw new AppError('لم يتم إعداد الاتصال بقاعدة البيانات بعد.');
    const params = SCOPED.has(fn) ? { p_token: session.mode === 'staff' ? session.token : null, ...args } : args;
    let res;
    try {
      res = await sb.rpc(fn, params);
    } catch (e) {
      throw new AppError(errText(e));
    }
    if (res.error) {
      if (res.error.code === '28000' && session.mode) {
        endSession(true);
        throw new AppError(res.error.message, '28000');
      }
      throw new AppError(errText(res.error), res.error.code);
    }
    if (res.data && typeof res.data === 'object' && !Array.isArray(res.data) && res.data.error) throw new AppError(res.data.error);
    return res.data;
  }

  async function loadSettings() {
    const s = await rpc('abs_public');
    if (s) settings = { ...settings, ...s };
    document.title = settings.school_name ? `إشعارات وأعذار الغياب — ${settings.school_name}` : 'إشعارات وأعذار الغياب';
  }

  function endSession(expired = false) {
    if (session.mode === 'staff' && session.token && !expired) rpc('abs_logout', { p_token: session.token }).catch(() => {});
    if (session.mode === 'principal' && sb) sb.auth.signOut().catch(() => {});
    localStorage.removeItem(STAFF_KEY);
    session.mode = null;
    session.token = null;
    session.me = null;
    if (expired) toast('انتهت الجلسة، يرجى تسجيل الدخول مرة أخرى', 'error');
    go('#/');
  }

  async function restoreSession() {
    const tok = localStorage.getItem(STAFF_KEY);
    if (tok) {
      session.mode = 'staff';
      session.token = tok;
      try {
        session.me = await rpc('abs_me');
        return true;
      } catch {
        localStorage.removeItem(STAFF_KEY);
        session.mode = null;
        session.token = null;
      }
    }
    if (sb) {
      const { data } = await sb.auth.getSession();
      if (data && data.session) {
        try {
          await rpc('abs_claim', { p_name: data.session.user?.user_metadata?.full_name || null });
          session.mode = 'principal';
          session.me = await rpc('abs_me');
          return true;
        } catch {
          await sb.auth.signOut().catch(() => {});
          session.mode = null;
        }
      }
    }
    return false;
  }

  // =====================================================================
  // الهوية البصرية
  // =====================================================================
  function brand(compact = false) {
    return h('div', { class: compact ? 'side-brand' : 'brand' },
      settings.logo_url ? h('img', { class: 'brand-logo', src: settings.logo_url, alt: 'شعار المدرسة' }) : h('div', { class: 'brand-mark', 'aria-hidden': 'true', text: '🏫' }),
      settings.directorate ? h('p', { class: 'brand-dir', text: settings.directorate }) : null,
      h(compact ? 'strong' : 'p', { class: compact ? null : 'brand-school', text: settings.school_name || 'اسم المدرسة' }));
  }

  // =====================================================================
  // التوجيه (Hash routing)
  // =====================================================================
  function parseHash() {
    const raw = location.hash.replace(/^#/, '') || '/';
    const [path, qs] = raw.split('?');
    return { path, query: new URLSearchParams(qs || '') };
  }
  function go(hash) {
    if (location.hash === hash) render();
    else location.hash = hash;
  }
  window.addEventListener('hashchange', () => render());

  async function render() {
    const { path, query } = parseHash();
    if (!configured) return mount(setupNeeded());
    if (path === '/guardian') return guardianPage(query);
    if (path.startsWith('/app')) {
      if (!session.mode) return go('#/');
      const page = path.split('/')[2] || 'home';
      return appShell(page, query);
    }
    if (session.mode) return go('#/app/home');
    return loginPage(query);
  }

  function setupNeeded() {
    return h('div', { class: 'login-wrap' }, h('div', { class: 'card-main' },
      h('h1', { class: 'portal-title', text: 'إعداد المنصة' }),
      alertBox('warning', 'لم يتم ربط المنصة بقاعدة البيانات بعد. ضع رابط مشروع Supabase والمفتاح العام (Publishable key) في أعلى ملف app.js ثم أعد رفعه.')));
  }

  // =====================================================================
  // صفحة الدخول: الموظفون برمز، والمدير ببريد وكلمة مرور
  // =====================================================================
  function loginPage(query) {
    const tabs = h('div', { class: 'tabs', role: 'tablist' });
    const body = h('div');
    const tabBtn = (key, label) => h('button', { class: 'tab', type: 'button', role: 'tab', 'data-tab': key, text: label, onclick: () => show(key) });
    const show = (key) => {
      tabs.querySelectorAll('.tab').forEach((b) => b.classList.toggle('active', b.dataset.tab === key));
      fill(body, key === 'staff' ? staffLoginForm() : principalForm());
    };
    add(tabs, tabBtn('staff', 'دخول برمز'), tabBtn('principal', `دخول ${W('principal')}`));
    const card = h('div', { class: 'card-main' }, brand(),
      h('h1', { class: 'portal-title', text: 'إشعارات وأعذار الغياب' }),
      h('p', { class: 'portal-sub', text: 'متابعة الحضور والغياب وإشعار أولياء الأمور ومراجعة الأعذار' }),
      tabs, body,
      h('div', { class: 'portal-links' }, h('a', { class: 'btn btn-sm', href: '#/guardian', text: '👨‍👩‍👧 بوابة ولي الأمر' })));
    mount(h('div', { class: 'login-wrap' }, card));
    show(query.get('as') === 'principal' || !settings.has_principal ? 'principal' : 'staff');
  }

  function staffLoginForm() {
    const msg = h('div');
    const code = h('input', { class: 'input code-input', autocomplete: 'one-time-code', maxlength: '12', inputmode: 'text', placeholder: 'مثال: K7M2P9QA', dir: 'ltr', spellcheck: 'false' });
    const btn = h('button', { class: 'btn btn-primary btn-block', type: 'submit', text: 'دخول' });
    const form = h('form', { novalidate: true }, msg,
      field('رمز الدخول', code, { req: true, hint: `الرمز يصدره ${W('principal')} من صفحة ${W('staff')}.` }), btn);
    form.onsubmit = async (e) => {
      e.preventDefault();
      fill(msg);
      const c = code.value.replace(/[^A-Za-z0-9]/g, '');
      if (c.length !== 8) return fill(msg, alertBox('error', 'رمز الدخول يتكون من 8 أحرف وأرقام.'));
      busy(btn, true, 'جارٍ الدخول...');
      try {
        const r = await rpc('abs_staff_login', { p_code: c });
        session.mode = 'staff';
        session.token = r.token;
        localStorage.setItem(STAFF_KEY, r.token);
        session.me = await rpc('abs_me');
        go('#/app/home');
      } catch (err) {
        session.mode = null;
        session.token = null;
        fill(msg, alertBox('error', err.message));
        busy(btn, false, 'دخول');
      }
    };
    return form;
  }

  // mode: 'signup' (إنشاء أول حساب) أو 'login'. قبل حفظ المدير يمكن التبديل بينهما،
  // لأن الحساب قد يُنشأ من Supabase مباشرة أو يحتاج تفعيل البريد قبل أول دخول.
  function principalForm(mode, notice, presetEmail = '') {
    const msg = h('div');
    if (!mode) mode = settings.has_principal ? 'login' : 'signup';
    const signup = mode === 'signup';
    const swap = h('div');
    if (!settings.has_principal) {
      swap.append(h('p', { class: 'small swap-link' },
        signup ? 'لديك حساب بالفعل؟ ' : 'أول مرة؟ ',
        h('button', { class: 'btn-link', type: 'button', text: signup ? 'تسجيل الدخول' : `إنشاء حساب ${W('principal')}`, onclick: () => form.replaceWith(principalForm(signup ? 'login' : 'signup')) })));
    }
    const name = h('input', { class: 'input', autocomplete: 'name', maxlength: '120' });
    const email = h('input', { class: 'input ltr', type: 'email', autocomplete: 'email', dir: 'ltr', value: presetEmail });
    const pass = h('input', { class: 'input ltr', type: 'password', autocomplete: signup ? 'new-password' : 'current-password', dir: 'ltr' });
    const pass2 = h('input', { class: 'input ltr', type: 'password', autocomplete: 'new-password', dir: 'ltr' });
    const label = signup ? `إنشاء حساب ${W('principal')}` : 'دخول';
    const btn = h('button', { class: 'btn btn-primary btn-block', type: 'submit', text: label });
    const form = h('form', { novalidate: true },
      notice || null,
      signup ? alertBox('info', `أول حساب يُسجَّل هنا يُحفظ حساب ${W('principal')}، ولا يمكن لأي حساب آخر أن يصبح مديرًا بعده.`) : null,
      !signup && !settings.has_principal ? alertBox('info', `أول حساب يسجّل الدخول هنا يُحفظ حساب ${W('principal')} تلقائيًا.`) : null,
      msg,
      signup ? field('الاسم', name, { req: true }) : null,
      field('البريد الإلكتروني', email, { req: true }),
      field('كلمة المرور', pass, { req: true, hint: signup ? '8 أحرف على الأقل' : null }),
      signup ? field('تأكيد كلمة المرور', pass2, { req: true }) : null,
      btn, swap);
    form.onsubmit = async (e) => {
      e.preventDefault();
      fill(msg);
      const em = email.value.trim();
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) return fill(msg, alertBox('error', 'يرجى كتابة بريد إلكتروني صحيح.'));
      if (pass.value.length < (signup ? 8 : 1)) return fill(msg, alertBox('error', signup ? 'كلمة المرور 8 أحرف على الأقل.' : 'يرجى كتابة كلمة المرور.'));
      if (signup && name.value.trim().length < 2) return fill(msg, alertBox('error', 'يرجى كتابة الاسم.'));
      if (signup && pass.value !== pass2.value) return fill(msg, alertBox('error', 'كلمتا المرور غير متطابقتين.'));
      busy(btn, true, 'جارٍ التحقق...');
      try {
        let res;
        if (signup) {
          res = await sb.auth.signUp({ email: em, password: pass.value, options: { data: { full_name: name.value.trim() }, emailRedirectTo: `${location.origin}${location.pathname}#/?as=principal` } });
          if (res.error) throw res.error;
          if (!res.data.session) {
            // Supabase يطلب تفعيل البريد: نعرض نموذج الدخول مباشرة مع التعليمات
            return form.replaceWith(principalForm('login', alertBox('success', `تم إنشاء الحساب. افتح رسالة التفعيل التي وصلت إلى ${em} واضغط رابط التأكيد، ثم سجّل الدخول هنا بالبريد وكلمة المرور.`), em));
          }
        } else {
          res = await sb.auth.signInWithPassword({ email: em, password: pass.value });
          if (res.error) throw res.error;
        }
        const meta = res.data.session.user?.user_metadata || {};
        try {
          await rpc('abs_claim', { p_name: signup ? name.value.trim() : meta.full_name || null });
        } catch (err) {
          await sb.auth.signOut().catch(() => {});
          throw err;
        }
        session.mode = 'principal';
        session.me = await rpc('abs_me');
        await loadSettings();
        go(settings.stages && settings.school_name !== 'اسم المدرسة' ? '#/app/home' : '#/app/settings');
      } catch (err) {
        session.mode = null;
        fill(msg, alertBox('error', err instanceof AppError ? err.message : errText(err)));
        busy(btn, false, label);
      }
    };
    return form;
  }

  // =====================================================================
  // الإطار العام للوحة
  // =====================================================================
  const isPrincipal = () => session.mode === 'principal';
  function navItems() {
    const items = [
      ['home', '🏠', 'الرئيسية'],
      ['attendance', '✅', 'الحضور والغياب'],
      ['excuses', '📄', 'الأعذار'],
      ['students', '🎓', W('students')],
      ['reports', '📊', 'التقارير'],
    ];
    if (isPrincipal()) items.push(['staff', '👥', `${W('staff')} والصلاحيات`], ['settings', '⚙️', 'الإعدادات']);
    return items;
  }
  function scopeText(me) {
    if (!me) return '';
    if (me.role === 'principal' || me.all_classes) return 'جميع الصفوف والفصول';
    const byGrade = {};
    for (const s of me.scopes || []) (byGrade[s.grade] ||= []).push(s.section);
    const parts = Object.entries(byGrade).map(([g, secs]) => (secs.includes(null) ? `${g} (كل الفصول)` : `${g} (${secs.join('، ')})`));
    return parts.length ? parts.join('، ') : 'لم تُحدد فصول بعد';
  }

  const PAGES = {};
  async function appShell(page, query) {
    if (!PAGES[page] || ((page === 'staff' || page === 'settings') && !isPrincipal())) return go('#/app/home');
    const content = h('div', { class: 'content' }, loading());
    const nav = h('nav', { class: 'nav', 'aria-label': 'القائمة' },
      navItems().map(([k, icon, label]) => h('a', { href: `#/app/${k}`, class: k === page ? 'active' : null, onclick: (e) => { if (location.hash === `#/app/${k}`) { e.preventDefault(); render(); } } }, h('span', { 'aria-hidden': 'true', text: icon }), label)));
    const who = h('div', { class: 'who' },
      h('strong', { text: session.me?.name || '' }),
      h('span', { class: 'muted small', text: isPrincipal() ? W('principal') : scopeText(session.me) }));
    mount(h('div', { class: 'admin' },
      h('aside', { class: 'sidebar no-print' }, brand(true), nav),
      h('div', { class: 'main' },
        h('header', { class: 'topbar no-print' }, who,
          h('div', { class: 'muted small', text: fmtDate(todayISO(), true) }),
          h('button', { class: 'btn btn-sm', type: 'button', text: 'تسجيل الخروج', onclick: () => endSession(false) })),
        content)));
    try {
      await PAGES[page](content, query);
    } catch (e) {
      if (e.code !== '28000') fill(content, alertBox('error', e.message || GENERIC));
    }
  }
  const pageHead = (title, ...actions) => h('div', { class: 'page-head' }, h('h1', { text: title }), h('div', { class: 'actions no-print' }, ...actions));
  const printHead = (title, sub) => h('div', { class: 'print-only print-head' },
    h('div', { class: 'small', text: settings.directorate || '' }), h('strong', { text: settings.school_name }),
    h('h2', { text: title }), sub ? h('div', { class: 'small', text: sub }) : null);

  let classesCache = null;
  async function getClasses(force = false) {
    if (!classesCache || force) classesCache = await rpc('abs_classes');
    return classesCache;
  }
  function classSelect(classes, value, { all = true } = {}) {
    const opts = all ? [['', 'كل الفصول']] : [];
    for (const c of classes) opts.push([`${c.grade}||${c.section}`, `${classLabel(c.grade, c.section)} (${c.count})`]);
    return selectEl(opts, value);
  }
  const splitClass = (v) => {
    const [g, s] = String(v || '').split('||');
    return { grade: g || null, section: s || null };
  };

  // ---------------------------------------------------------------------
  // الرئيسية
  // ---------------------------------------------------------------------
  PAGES.home = async (el) => {
    const day = todayISO();
    const d = await rpc('abs_dashboard', { p_day: day });
    const unrec = Math.max(0, d.students - d.present - d.absent);
    const stat = (cls, num, lbl, href) => h(href ? 'a' : 'div', { class: `stat ${cls}`, href }, h('div', { class: 'num', text: String(num) }), h('div', { class: 'lbl', text: lbl }));
    const rows = d.classes.map((c) => h('tr', {},
      h('td', { 'data-label': 'الفصل', text: classLabel(c.grade, c.section) }),
      h('td', { 'data-label': `عدد ${W('students')}`, text: String(c.total) }),
      h('td', { 'data-label': W('present'), text: String(c.present) }),
      h('td', { 'data-label': W('absent') }, c.absent ? badge('absent', String(c.absent)) : '0'),
      h('td', { 'data-label': 'لم يُرصد', text: String(c.total - c.present - c.absent) }),
      h('td', { class: 'cell-actions' }, h('a', { class: 'btn btn-sm', href: `#/app/attendance?c=${encodeURIComponent(`${c.grade}||${c.section}`)}`, text: 'رصد الحضور' }))));
    fill(el,
      pageHead(`مرحبًا ${session.me?.name || ''}`),
      !isPrincipal() ? alertBox('info', `صلاحياتك: ${scopeText(session.me)}`) : null,
      isPrincipal() && !d.students ? alertBox('warning', `لا يوجد ${W('students')} بعد. ابدأ من الإعدادات ثم استيراد ${W('students')} من صفحة «${W('students')}».`) : null,
      h('div', { class: 'stats' },
        stat('', d.students, `${W('students')}`),
        stat('green', d.present, `${W('present')} اليوم`),
        stat('red', d.absent, `${W('absent')} اليوم`),
        stat('blue', `${d.notified}/${d.absent}`, 'تم إشعار ولي الأمر'),
        stat('', unrec, 'لم يُرصد اليوم'),
        stat('orange', d.pending_excuses, 'أعذار قيد المراجعة', '#/app/excuses')),
      h('div', { class: 'card' }, h('h2', { text: `حضور اليوم — ${fmtDate(day, true)}` }),
        d.classes.length ? h('div', { class: 'table-wrap' }, h('table', { class: 'table responsive' },
          h('thead', {}, h('tr', {}, ['الفصل', `عدد ${W('students')}`, W('present'), W('absent'), 'لم يُرصد', ''].map((t) => h('th', { text: t })))),
          h('tbody', {}, rows))) : empty('لا توجد فصول ضمن صلاحياتك.')),
      isPrincipal() ? linksCard() : null);
  };

  const portalUrl = (day) => `${location.origin}${location.pathname}#/guardian${day ? `?d=${day}` : ''}`;
  const staffUrl = () => `${location.origin}${location.pathname}#/`;
  function linksCard() {
    const row = (label, url) => h('div', { class: 'link-row' }, h('div', {}, h('strong', { text: label }), h('div', { class: 'track-link', text: url })),
      h('button', { class: 'btn btn-sm', type: 'button', text: 'نسخ', onclick: () => copyText(url) }));
    return h('div', { class: 'card' }, h('h2', { text: 'روابط المنصة' }),
      row('بوابة ولي الأمر (تُرسل تلقائيًا في رسالة الغياب)', portalUrl()),
      row(`دخول ${W('staff')} برمز`, staffUrl()),
      row(`دخول ${W('principal')}`, `${staffUrl()}?as=principal`));
  }

  // ---------------------------------------------------------------------
  // الحضور والغياب
  // ---------------------------------------------------------------------
  function absenceMessage(name, day) {
    return [
      'السلام عليكم ورحمة الله وبركاته',
      `ولي أمر ${W('student')}/ ${name}`,
      `نفيدكم بغياب ${W('child')} عن المدرسة يوم ${fmtDate(day, true)}.`,
      'نأمل تقديم العذر عبر بوابة ولي الأمر:',
      portalUrl(day),
      settings.school_name,
    ].join('\n');
  }
  const waLink = (phone, text) => `https://wa.me/${phone}?text=${encodeURIComponent(text)}`;

  PAGES.attendance = async (el, query) => {
    const classes = await getClasses(true);
    if (!classes.length) return fill(el, pageHead('الحضور والغياب'), empty(isPrincipal() ? `لا يوجد ${W('students')} بعد. استورد ${W('students')} أولًا.` : 'لا توجد فصول ضمن صلاحياتك.'));
    const today = todayISO();
    const saved = localStorage.getItem('abs_last_class');
    let current = query.get('c') || (classes.some((c) => `${c.grade}||${c.section}` === saved) ? saved : `${classes[0].grade}||${classes[0].section}`);
    const date = h('input', { class: 'input', type: 'date', value: isISO(query.get('d')) ? query.get('d') : today, max: today, min: addDays(today, -60) });
    const cls = classSelect(classes, current, { all: false });
    const summary = h('div', { class: 'actions' });
    const list = h('div', {}, loading());
    const restBtn = h('button', { class: 'btn btn-primary', type: 'button', text: `تسجيل الباقين ${W('present')}` });
    fill(el,
      pageHead('الحضور والغياب'),
      h('div', { class: 'card no-print' }, h('div', { class: 'filters' }, field('التاريخ', date), field('الفصل', cls))),
      h('div', { class: 'notice' }, 'زر واتساب يفتح محادثة ولي الأمر برسالة جاهزة فيها رابط بوابة الأعذار، ثم اضغط «إرسال» في واتساب.'),
      h('div', { class: 'card' }, h('div', { class: 'page-head' }, summary, restBtn), list));

    let rows = [];
    const draw = () => {
      const p = rows.filter((r) => r.status === 'present').length;
      const a = rows.filter((r) => r.status === 'absent').length;
      const n = rows.filter((r) => r.status === 'absent' && r.notified_at).length;
      fill(summary, badge('present', `${W('present')}: ${p}`), badge('absent', `${W('absent')}: ${a}`), badge('none', `لم يُرصد: ${rows.length - p - a}`), badge('opened', `تم الإشعار: ${n}/${a}`));
      restBtn.disabled = !rows.some((r) => !r.status);
    };
    const rowEl = (r, i) => {
      const tr = h('tr', { class: r.status === 'absent' ? 'is-absent' : null });
      const state = h('div', { class: 'save-state' });
      const mk = (st) => h('button', { class: `att-btn ${st}${r.status === st ? ' on' : ''}`, type: 'button', 'aria-pressed': String(r.status === st), text: W(st) });
      const bP = mk('present');
      const bA = mk('absent');
      const set = async (st) => {
        const next = r.status === st ? null : st;
        bP.disabled = bA.disabled = true;
        fill(state, spinner());
        try {
          await rpc('abs_mark', { p_student: r.id, p_day: date.value, p_status: next });
          r.status = next;
          if (next !== 'absent') r.notified_at = null;
          tr.replaceWith(rowEl(r, i));
          draw();
        } catch (e) {
          bP.disabled = bA.disabled = false;
          fill(state, h('span', { class: 'save-err', text: e.message }));
        }
      };
      bP.onclick = () => set('present');
      bA.onclick = () => set('absent');
      let wa = '—';
      if (r.status === 'absent') {
        if (!r.guardian_phone) wa = h('span', { class: 'small save-err', text: 'لا يوجد جوال لولي الأمر' });
        else {
          const link = h('a', { class: 'btn btn-wa btn-sm', href: waLink(r.guardian_phone, absenceMessage(r.full_name, date.value)), target: '_blank', rel: 'noopener noreferrer', text: r.notified_at ? 'إعادة الإرسال' : 'إشعار ولي الأمر' });
          link.onclick = () => {
            rpc('abs_notified', { p_student: r.id, p_day: date.value }).then(() => {
              r.notified_at = new Date().toISOString();
              r.notified_by = session.me?.name;
              setTimeout(() => { tr.replaceWith(rowEl(r, i)); draw(); }, 300);
            }).catch((e) => toast(e.message, 'error'));
          };
          wa = h('div', {}, link, r.notified_at ? h('div', { class: 'small save-ok', text: `✓ تم الإشعار ${fmtTime(r.notified_at)}${r.notified_by ? ` — ${r.notified_by}` : ''}` }) : null);
        }
      }
      add(tr,
        h('td', { 'data-label': '#', text: String(i + 1) }),
        h('td', { 'data-label': W('student') }, h('strong', { text: r.full_name })),
        h('td', { 'data-label': 'الحالة' }, h('div', { class: 'att-toggle' }, bP, bA), state),
        h('td', { 'data-label': 'العذر' }, r.status === 'absent' || r.excuse ? statusBadge(r.excuse) : '—'),
        h('td', { 'data-label': 'إشعار ولي الأمر', class: 'cell-actions' }, wa));
      return tr;
    };
    const load = async () => {
      current = cls.value;
      localStorage.setItem('abs_last_class', current);
      const { grade, section } = splitClass(current);
      fill(list, loading());
      try {
        rows = await rpc('abs_day', { p_day: date.value, p_grade: grade, p_section: section });
        draw();
        if (!rows.length) return fill(list, empty(`لا يوجد ${W('students')} في هذا الفصل.`));
        fill(list, h('div', { class: 'table-wrap' }, h('table', { class: 'table responsive' },
          h('thead', {}, h('tr', {}, ['#', W('student'), 'الحالة', 'العذر', 'إشعار ولي الأمر'].map((t) => h('th', { text: t })))),
          h('tbody', {}, rows.map(rowEl)))));
      } catch (e) {
        fill(list, alertBox('error', e.message));
      }
    };
    restBtn.onclick = async () => {
      const left = rows.filter((r) => !r.status).length;
      if (!(await confirmBox(`تسجيل ${left} ${W('aStudent')} غير مرصود بحالة «${W('present')}»؟`))) return;
      busy(restBtn, true, 'جارٍ الحفظ...');
      try {
        const { grade, section } = splitClass(cls.value);
        const n = await rpc('abs_mark_rest_present', { p_day: date.value, p_grade: grade, p_section: section });
        toast(`تم تسجيل ${n} حضور`, 'success');
        await load();
      } catch (e) {
        toast(e.message, 'error');
      }
      busy(restBtn, false, `تسجيل الباقين ${W('present')}`);
    };
    date.onchange = load;
    cls.onchange = load;
    await load();
  };

  // ---------------------------------------------------------------------
  // الأعذار
  // ---------------------------------------------------------------------
  PAGES.excuses = async (el) => {
    const classes = await getClasses();
    const status = selectEl([['', 'كل الحالات'], ...Object.entries(STATUS)], isPrincipal() ? 'pending' : '');
    const cls = classSelect(classes, '');
    const from = h('input', { class: 'input', type: 'date' });
    const to = h('input', { class: 'input', type: 'date' });
    const list = h('div', {}, loading());
    const exportBtn = h('button', { class: 'btn', type: 'button', text: '⬇️ تصدير Excel' });
    let rows = [];
    fill(el,
      pageHead('الأعذار', exportBtn),
      !isPrincipal() ? alertBox('info', `عرض الأعذار متاح لك حسب فصولك، ومراجعتها (قبول أو رفض) من صلاحيات ${W('principal')}.`) : null,
      h('div', { class: 'card no-print' }, h('div', { class: 'filters' }, field('الحالة', status), field('الفصل', cls), field('من تاريخ', from), field('إلى تاريخ', to))),
      h('div', { class: 'card' }, list));
    const load = async () => {
      fill(list, loading());
      try {
        rows = await rpc('abs_excuses_list', { p_status: status.value || null, p_from: from.value || null, p_to: to.value || null, p_grade: splitClass(cls.value).grade, p_section: splitClass(cls.value).section });
        if (!rows.length) return fill(list, empty('لا توجد أعذار مطابقة.'));
        fill(list, h('div', { class: 'table-wrap' }, h('table', { class: 'table responsive' },
          h('thead', {}, h('tr', {}, ['رقم الطلب', W('student'), 'الفصل', 'الفترة', 'نوع العذر', 'الحالة', 'تاريخ التقديم'].map((t) => h('th', { text: t })))),
          h('tbody', {}, rows.map((r) => h('tr', { class: 'click', tabindex: '0', onclick: () => excuseModal(r, load), onkeydown: (e) => e.key === 'Enter' && excuseModal(r, load) },
            h('td', { 'data-label': 'رقم الطلب' }, h('span', { class: 'ref', text: r.ref })),
            h('td', { 'data-label': W('student'), text: r.student }),
            h('td', { 'data-label': 'الفصل', text: classLabel(r.grade, r.section) }),
            h('td', { 'data-label': 'الفترة', text: r.date_from === r.date_to ? fmtDate(r.date_from) : `${fmtDate(r.date_from)} — ${fmtDate(r.date_to)}` }),
            h('td', { 'data-label': 'نوع العذر', text: typeText(r.excuse_type, r.other_text) }),
            h('td', { 'data-label': 'الحالة' }, statusBadge(r.status)),
            h('td', { 'data-label': 'تاريخ التقديم', text: fmtTime(r.created_at) })))))),
          h('div', { class: 'pager', text: `العدد: ${rows.length}` }));
      } catch (e) {
        fill(list, alertBox('error', e.message));
      }
    };
    exportBtn.onclick = () => exportXlsx(`excuses-${todayISO()}.xlsx`, 'الأعذار',
      ['رقم الطلب', W('student'), 'الصف', 'الفصل', 'من', 'إلى', 'نوع العذر', 'توضيح العذر', 'التفاصيل', 'مقدم العذر', 'الصلة', 'الجوال', 'الحالة', 'ملاحظة المراجعة', 'تاريخ التقديم'],
      rows.map((r) => [r.ref, r.student, r.grade, r.section, r.date_from, r.date_to, TYPE_LABEL[r.excuse_type] || r.excuse_type, r.other_text || '', r.details || '', r.submitter_name, r.relation, phoneLocal(r.phone), STATUS[r.status], r.review_note || '', fmtTime(r.created_at)]));
    [status, cls, from, to].forEach((x) => (x.onchange = load));
    await load();
  };

  function excuseModal(r, reload) {
    const kv = (k, v, full = false) => h('div', { class: full ? 'full' : null }, h('div', { class: 'k', text: k }), h('div', { class: 'v pre', text: v || '—' }));
    const body = h('div', {},
      h('div', { class: 'detail-grid' },
        kv('رقم الطلب', r.ref), kv('الحالة', STATUS[r.status]),
        kv(W('student'), r.student), kv('الفصل', classLabel(r.grade, r.section)),
        kv('الفترة', r.date_from === r.date_to ? fmtDate(r.date_from, true) : `${fmtDate(r.date_from)} — ${fmtDate(r.date_to)}`),
        kv('نوع العذر', TYPE_LABEL[r.excuse_type] || r.excuse_type),
        r.excuse_type === 'other' ? kv('توضيح العذر', r.other_text, true) : null,
        kv('التفاصيل', r.details, true),
        kv('مقدم العذر', `${r.submitter_name} (${r.relation})`), kv('الجوال', phoneLocal(r.phone)),
        kv('تاريخ التقديم', fmtTime(r.created_at)),
        r.reviewed_at ? kv('المراجعة', `${r.reviewed_by || ''} — ${fmtTime(r.reviewed_at)}`) : null,
        r.review_note ? kv('ملاحظة المراجعة', r.review_note, true) : null));
    const actions = h('div', { class: 'actions', style: 'margin-top:16px' });
    if (r.has_file) {
      if (isPrincipal()) {
        const fb = h('button', { class: 'btn', type: 'button', text: '📎 فتح المرفق' });
        fb.onclick = async () => {
          busy(fb, true, 'جارٍ الفتح...');
          const win = window.open('', '_blank');
          try {
            const path = await rpc('abs_excuse_file', { p_id: r.id });
            const { data, error } = await sb.storage.from('abs-files').createSignedUrl(path, 300);
            if (error) throw error;
            if (win) win.location.href = data.signedUrl;
            else location.href = data.signedUrl;
          } catch (e) {
            if (win) win.close();
            toast(errText(e), 'error');
          }
          busy(fb, false, '📎 فتح المرفق');
        };
        add(actions, fb);
      } else add(actions, badge('none', 'يوجد مرفق (يفتحه المدير)'));
    }
    if (r.phone) add(actions, h('a', { class: 'btn btn-wa', href: waLink(r.phone, `السلام عليكم، بخصوص طلب العذر رقم ${r.ref} لـ${W('student')} ${r.student}:\n`), target: '_blank', rel: 'noopener noreferrer', text: 'مراسلة مقدم العذر' }));
    add(body, actions);
    if (isPrincipal()) {
      const note = h('textarea', { class: 'textarea', maxlength: '500', placeholder: 'ملاحظة (إلزامية عند الرفض)' });
      note.value = r.review_note || '';
      const msg = h('div');
      const act = (st, label, cls) => {
        const b = h('button', { class: `btn ${cls}`, type: 'button', text: label });
        b.onclick = async () => {
          fill(msg);
          if (st === 'rejected' && note.value.trim().length < 2) return fill(msg, alertBox('error', 'يرجى كتابة سبب الرفض.'));
          busy(b, true, 'جارٍ الحفظ...');
          try {
            await rpc('abs_excuse_review', { p_id: r.id, p_status: st, p_note: note.value });
            toast('تم حفظ القرار', 'success');
            close();
            reload();
          } catch (e) {
            fill(msg, alertBox('error', e.message));
            busy(b, false, label);
          }
        };
        return b;
      };
      add(body, h('div', { class: 'review-box' }, h('h3', { text: 'قرار المراجعة' }), msg, field('ملاحظة', note),
        h('div', { class: 'actions' }, act('approved', '✔ قبول العذر', 'btn-primary'), act('rejected', '✖ رفض', 'btn-danger'), r.status !== 'pending' ? act('pending', 'إعادة لقيد المراجعة', '') : null)));
    }
    const close = modal(`طلب عذر ${r.ref}`, body, { wide: true });
  }

  // ---------------------------------------------------------------------
  // الطلاب
  // ---------------------------------------------------------------------
  PAGES.students = async (el) => {
    const classes = await getClasses(true);
    const cls = classSelect(classes, '');
    const q = h('input', { class: 'input', type: 'search', placeholder: 'الاسم أو آخر أرقام الهوية', maxlength: '60' });
    const arch = selectEl([['0', 'الحاليون'], ['1', 'المؤرشفون']], '0');
    const list = h('div', {}, loading());
    let rows = [];
    const addBtn = h('button', { class: 'btn btn-primary', type: 'button', text: `+ إضافة ${W('aStudent')}`, onclick: () => studentModal(null, load) });
    const impBtn = h('button', { class: 'btn', type: 'button', text: '⬆️ استيراد Excel', onclick: () => studentsImport(load) });
    const tplBtn = h('button', { class: 'btn', type: 'button', text: '⬇️ قالب الاستيراد', onclick: () => exportXlsx('students-template.xlsx', W('students'), ['الاسم', 'رقم الهوية', 'الصف', 'الفصل', 'جوال ولي الأمر'], [[`مثال: ${settings.gender === 'boys' ? 'فهد عبدالله القحطاني' : 'ريم عبدالله القحطاني'}`, '1000000000', gradesList()[0] || 'الأول الابتدائي', '1', '0551234567']]) });
    const expBtn = h('button', { class: 'btn', type: 'button', text: '⬇️ تصدير' });
    fill(el,
      pageHead(W('students'), ...(isPrincipal() ? [addBtn, impBtn, tplBtn] : []), expBtn),
      h('div', { class: 'card no-print' }, h('div', { class: 'filters' }, field('بحث', q), field('الفصل', cls), isPrincipal() ? field('العرض', arch) : null)),
      h('div', { class: 'card' }, list));
    let timer;
    const load = async () => {
      fill(list, loading());
      try {
        const { grade, section } = splitClass(cls.value);
        rows = await rpc('abs_students', { p_grade: grade, p_section: section, p_q: q.value.trim() || null, p_archived: arch.value === '1' });
        if (!rows.length) return fill(list, empty(`لا يوجد ${W('students')}.`));
        fill(list, h('div', { class: 'table-wrap' }, h('table', { class: 'table responsive' },
          h('thead', {}, h('tr', {}, ['الاسم', 'رقم الهوية', 'الفصل', 'جوال ولي الأمر', ...(isPrincipal() ? [''] : [])].map((t) => h('th', { text: t })))),
          h('tbody', {}, rows.map((r) => h('tr', {},
            h('td', { 'data-label': 'الاسم' }, h('strong', { text: r.full_name })),
            h('td', { 'data-label': 'رقم الهوية' }, h('span', { class: 'ref', text: r.national_id })),
            h('td', { 'data-label': 'الفصل', text: classLabel(r.grade, r.section) }),
            h('td', { 'data-label': 'جوال ولي الأمر' }, r.guardian_phone ? h('span', { class: 'ref', text: phoneLocal(r.guardian_phone) }) : h('span', { class: 'save-err small', text: 'لا يوجد' })),
            isPrincipal() ? h('td', { class: 'cell-actions' },
              h('button', { class: 'btn btn-sm', type: 'button', text: 'تعديل', onclick: () => studentModal(r, load) }),
              h('button', { class: 'btn btn-sm btn-danger', type: 'button', text: r.archived ? 'استعادة' : 'أرشفة', onclick: async () => {
                if (!r.archived && !(await confirmBox(`أرشفة ${r.full_name}؟ لن يظهر في كشوف الحضور، ويمكن استعادته لاحقًا.`, 'أرشفة', true))) return;
                try {
                  await rpc('abs_student_archive', { p_id: r.id, p_archived: !r.archived });
                  toast('تم', 'success');
                  load();
                } catch (e) { toast(e.message, 'error'); }
              } })) : null))))),
          h('div', { class: 'pager', text: `العدد: ${rows.length}` }));
      } catch (e) {
        fill(list, alertBox('error', e.message));
      }
    };
    expBtn.onclick = () => exportXlsx(`students-${todayISO()}.xlsx`, W('students'), ['الاسم', 'رقم الهوية', 'الصف', 'الفصل', 'جوال ولي الأمر'],
      rows.map((r) => [r.full_name, r.national_id, r.grade, r.section, phoneLocal(r.guardian_phone)]));
    q.oninput = () => { clearTimeout(timer); timer = setTimeout(load, 350); };
    cls.onchange = load;
    arch.onchange = load;
    await load();
  };

  function gradeOptions(extra) {
    const list = gradesList();
    if (extra && !list.includes(extra)) list.push(extra);
    return list.map((g) => [g, g]);
  }

  function studentModal(r, reload) {
    const msg = h('div');
    const name = h('input', { class: 'input', maxlength: '120', value: r?.full_name || '' });
    const nid = h('input', { class: 'input ltr', inputmode: 'numeric', maxlength: '10', dir: 'ltr', value: r?.national_id || '' });
    const grade = selectEl(gradeOptions(r?.grade), r?.grade || gradesList()[0]);
    const section = h('input', { class: 'input', maxlength: '20', value: r?.section || '1' });
    const phone = h('input', { class: 'input ltr', inputmode: 'tel', maxlength: '14', dir: 'ltr', placeholder: '05XXXXXXXX', value: phoneLocal(r?.guardian_phone) });
    const btn = h('button', { class: 'btn btn-primary', type: 'submit', text: 'حفظ' });
    const form = h('form', { novalidate: true }, msg, field('الاسم', name, { req: true }), field('رقم الهوية', nid, { req: true }),
      h('div', { class: 'row-2' }, field('الصف', grade, { req: true }), field('الفصل', section, { req: true })),
      field('جوال ولي الأمر (واتساب)', phone), btn);
    const close = modal(r ? `تعديل بيانات ${W('student')}` : `إضافة ${W('aStudent')}`, form);
    form.onsubmit = async (e) => {
      e.preventDefault();
      fill(msg);
      if (digits(nid.value).length !== 10) return fill(msg, alertBox('error', 'رقم الهوية يجب أن يكون 10 أرقام.'));
      if (phone.value.trim() && !phoneIntl(phone.value)) return fill(msg, alertBox('error', 'جوال ولي الأمر غير صحيح، مثال: 0551234567'));
      busy(btn, true, 'جارٍ الحفظ...');
      try {
        await rpc('abs_student_save', { p: { id: r?.id || null, full_name: name.value, national_id: digits(nid.value), grade: grade.value, section: toLatin(section.value), guardian_phone: phone.value } });
        toast('تم الحفظ', 'success');
        close();
        classesCache = null;
        reload();
      } catch (err) {
        fill(msg, alertBox('error', err.message));
        busy(btn, false, 'حفظ');
      }
    };
  }

  // مطابقة اسم الصف المكتوب في Excel مع صفوف المراحل المختارة
  function normalizeGrade(raw) {
    const s = toLatin(String(raw || '')).replace(/\s+/g, ' ').trim();
    if (!s) return '';
    const list = gradesList();
    if (list.includes(s)) return s;
    const bare = s.replace(/^(ال)?صف\s*/, '').trim();
    const n = /^\d$/.test(bare) ? Number(bare) : 0;
    const word = n >= 1 && n <= 6 ? ORDINALS[n - 1] : ORDINALS.find((o) => bare === o || bare === o.slice(2) || bare.startsWith(`${o} `) || bare.startsWith(`${o.slice(2)} `));
    if (word) {
      const stageHint = /متوسط/.test(s) ? 'المتوسط' : /ثانوي/.test(s) ? 'الثانوي' : /ابتدائي/.test(s) ? 'الابتدائي' : /روضة|مستوى/.test(s) ? 'روضة' : '';
      const hits = list.filter((g) => g.includes(word) && (!stageHint || g.includes(stageHint)));
      if (hits.length === 1) return hits[0];
      const primary = hits.find((g) => g.includes('الابتدائي'));
      if (!stageHint && primary && hits.every((g) => !g.includes('روضة') || g.includes('الابتدائي'))) return primary;
    }
    return s;
  }

  function pickColumn(headers, names) {
    const norm = (x) => String(x || '').replace(/[\s_()\-]/g, '').replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه');
    const want = names.map(norm);
    return headers.findIndex((hd) => want.some((w) => norm(hd) === w || norm(hd).includes(w)));
  }

  async function readSheet(file) {
    const XL = await loadExcel();
    const wb = new XL.Workbook();
    await wb.xlsx.load(await file.arrayBuffer());
    const ws = wb.worksheets[0];
    if (!ws) throw new AppError('الملف لا يحتوي ورقة بيانات.');
    const cell = (v) => {
      if (v === null || v === undefined) return '';
      if (typeof v === 'object') {
        if (v.richText) return v.richText.map((t) => t.text).join('');
        if (v.text !== undefined) return String(v.text);
        if (v.result !== undefined) return String(v.result);
        if (v instanceof Date) return v.toISOString().slice(0, 10);
      }
      return String(v);
    };
    const rows = [];
    ws.eachRow({ includeEmpty: false }, (row) => {
      const vals = [];
      row.eachCell({ includeEmpty: true }, (c, col) => (vals[col - 1] = cell(c.value).trim()));
      rows.push(vals);
    });
    return rows;
  }

  function importModal({ title, columns, validate, send, after, note }) {
    const msg = h('div');
    const input = h('input', { type: 'file', accept: '.xlsx' });
    const preview = h('div');
    const go = h('button', { class: 'btn btn-primary', type: 'button', text: 'استيراد', disabled: true });
    let ready = [];
    const body = h('div', {}, note ? alertBox('info', note) : null, msg,
      h('label', { class: 'file-drop' }, input, h('div', { text: '📂 اختر ملف Excel (xlsx)' }), h('div', { class: 'hint', text: `الأعمدة: ${columns.map((c) => c[1]).join('، ')}` })),
      preview, h('div', { class: 'actions', style: 'margin-top:12px' }, go));
    const close = modal(title, body, { wide: true });
    input.onchange = async () => {
      fill(msg);
      fill(preview, loading('جارٍ قراءة الملف...'));
      go.disabled = true;
      try {
        const f = input.files[0];
        if (!f) return fill(preview);
        if (f.size > 5 * 1024 * 1024) throw new AppError('حجم الملف أكبر من 5 ميجابايت.');
        const all = await readSheet(f);
        if (all.length < 2) throw new AppError('الملف فارغ أو لا يحتوي صفوفًا.');
        const headers = all[0];
        const idx = columns.map(([key, , aliases, required]) => ({ key, i: pickColumn(headers, aliases), required }));
        const missing = idx.filter((c) => c.required && c.i < 0).map((c) => columns.find((x) => x[0] === c.key)[1]);
        if (missing.length) throw new AppError(`أعمدة ناقصة: ${missing.join('، ')}. استخدم قالب الاستيراد.`);
        // صف المثال في القالب يُتجاهل تلقائيًا
        const parsed = all.slice(1).map((r, n) => ({ r, n })).filter(({ r }) => r.some((v) => v) && !r.some((v) => String(v || '').startsWith('مثال'))).map(({ r, n }) => {
          const o = { _row: n + 2 };
          for (const c of idx) o[c.key] = c.i >= 0 ? r[c.i] || '' : '';
          o._error = validate(o);
          return o;
        });
        ready = parsed.filter((o) => !o._error);
        const bad = parsed.length - ready.length;
        fill(preview,
          alertBox(bad ? 'warning' : 'success', `عدد الصفوف: ${parsed.length} — الجاهزة للاستيراد: ${ready.length}${bad ? ` — بها أخطاء: ${bad} (لن تُستورد)` : ''}`),
          h('div', { class: 'table-wrap preview-table' }, h('table', { class: 'table' },
            h('thead', {}, h('tr', {}, h('th', { text: 'الصف' }), columns.map((c) => h('th', { text: c[1] })), h('th', { text: 'الملاحظة' }))),
            h('tbody', {}, parsed.slice(0, 300).map((o) => h('tr', { class: o._error ? 'row-error' : null },
              h('td', { text: String(o._row) }), columns.map((c) => h('td', { text: o[c[0]] })), h('td', { text: o._error || '✓' })))))),
          parsed.length > 300 ? h('div', { class: 'hint', text: 'يُعرض أول 300 صف فقط.' }) : null);
        go.disabled = !ready.length;
        fill(go, `استيراد ${ready.length}`);
      } catch (e) {
        fill(preview);
        fill(msg, alertBox('error', e instanceof AppError ? e.message : 'تعذر قراءة الملف. تأكد أنه ملف Excel بصيغة xlsx.'));
      }
    };
    go.onclick = async () => {
      busy(go, true, 'جارٍ الاستيراد...');
      try {
        const result = await send(ready);
        close();
        after(result);
      } catch (e) {
        fill(msg, alertBox('error', e.message));
        busy(go, false, `استيراد ${ready.length}`);
      }
    };
  }

  function studentsImport(reload) {
    importModal({
      title: `استيراد ${W('students')} من Excel`,
      note: `الصفوف تُطابق تلقائيًا مع مراحل المدرسة المختارة في الإعدادات (${gradesList().length} صفًا). ${W('aStudent')} الموجود برقم الهوية نفسه تُحدَّث بياناته.`,
      columns: [
        ['full_name', 'الاسم', ['الاسم', 'اسم الطالب', 'اسم الطالبة', 'الاسم الكامل', 'name'], true],
        ['national_id', 'رقم الهوية', ['رقم الهوية', 'الهوية', 'السجل المدني', 'رقم السجل', 'الإقامة', 'national'], true],
        ['grade', 'الصف', ['الصف', 'grade'], true],
        ['section', 'الفصل', ['الفصل', 'الشعبة', 'section', 'class'], false],
        ['guardian_phone', 'جوال ولي الأمر', ['جوال ولي الأمر', 'رقم ولي الأمر', 'جوال', 'الجوال', 'رقم الجوال', 'phone', 'mobile'], false],
      ],
      validate: (o) => {
        o.national_id = digits(o.national_id);
        o.grade = normalizeGrade(o.grade);
        o.section = toLatin(o.section || '1').trim() || '1';
        if (String(o.full_name).trim().length < 2) return 'الاسم مفقود';
        if (o.national_id.length !== 10) return 'رقم الهوية يجب أن يكون 10 أرقام';
        if (!o.grade) return 'الصف مفقود';
        if (o.guardian_phone && !phoneIntl(o.guardian_phone)) return 'جوال ولي الأمر غير صحيح';
        return null;
      },
      send: async (rows) => {
        let ins = 0; let upd = 0; const errs = [];
        for (let i = 0; i < rows.length; i += 500) {
          const chunk = rows.slice(i, i + 500);
          const r = await rpc('abs_students_import', { p_rows: chunk.map(({ full_name, national_id, grade, section, guardian_phone }) => ({ full_name, national_id, grade, section, guardian_phone })) });
          ins += r.inserted; upd += r.updated;
          for (const e of r.errors || []) errs.push(`صف ${chunk[e.row - 1]?._row}: ${e.error}`);
        }
        return { ins, upd, errs };
      },
      after: ({ ins, upd, errs }) => {
        classesCache = null;
        toast(`تمت إضافة ${ins} وتحديث ${upd}`, 'success');
        if (errs.length) modal('صفوف لم تُستورد', h('ul', {}, errs.map((e) => h('li', { text: e }))));
        reload();
      },
    });
  }

  // ---------------------------------------------------------------------
  // الموظفون والصلاحيات (المدير)
  // ---------------------------------------------------------------------
  PAGES.staff = async (el) => {
    const list = h('div', {}, loading());
    const addBtn = h('button', { class: 'btn btn-primary', type: 'button', text: `+ إضافة ${W('aStaff')}` });
    const impBtn = h('button', { class: 'btn', type: 'button', text: '⬆️ استيراد Excel' });
    const tplBtn = h('button', { class: 'btn', type: 'button', text: '⬇️ قالب الاستيراد', onclick: () => exportXlsx('staff-template.xlsx', W('staff'), ['الاسم', 'الجوال', 'العمل'], [['مثال: نورة محمد', '0551234567', 'إدارية']]) });
    fill(el,
      pageHead(`${W('staff')} والصلاحيات`, addBtn, impBtn, tplBtn),
      alertBox('info', `أضف ${W('staff')} أو استوردهم، ثم حدّد لكل ${W('aStaff')} الصفوف والفصول التي يتابعها، وأصدر له رمز دخول. الرمز يظهر مرة واحدة ويمكن إرساله عبر واتساب، وإصدار رمز جديد يوقف الرمز السابق.`),
      h('div', { class: 'card' }, list));
    const load = async () => {
      fill(list, loading());
      try {
        const rows = await rpc('abs_staff_list');
        if (!rows.length) return fill(list, empty(`لا يوجد ${W('staff')} بعد.`));
        fill(list, h('div', { class: 'table-wrap' }, h('table', { class: 'table responsive' },
          h('thead', {}, h('tr', {}, ['الاسم', 'العمل', 'الجوال', 'الصفوف والفصول', 'رمز الدخول', 'الحالة', ''].map((t) => h('th', { text: t })))),
          h('tbody', {}, rows.map((s) => h('tr', {},
            h('td', { 'data-label': 'الاسم' }, h('strong', { text: s.full_name })),
            h('td', { 'data-label': 'العمل', text: s.job_title || '—' }),
            h('td', { 'data-label': 'الجوال' }, s.phone ? h('span', { class: 'ref', text: phoneLocal(s.phone) }) : '—'),
            h('td', { 'data-label': 'الصفوف والفصول', class: 'small', text: scopeText({ role: 'staff', all_classes: s.all_classes, scopes: s.scopes }) }),
            h('td', { 'data-label': 'رمز الدخول' }, s.has_code ? badge('approved', `صادر ${fmtDate(s.code_set_at)}`) : badge('none', 'لم يصدر')),
            h('td', { 'data-label': 'الحالة' }, s.active ? badge('present', 'نشط') : badge('rejected', 'موقوف')),
            h('td', { class: 'cell-actions' },
              h('button', { class: 'btn btn-sm', type: 'button', text: 'تعديل', onclick: () => staffModal(s, load) }),
              h('button', { class: 'btn btn-sm btn-primary', type: 'button', text: s.has_code ? 'رمز جديد' : 'إصدار رمز', onclick: () => issueCode(s, load) }),
              h('button', { class: 'btn btn-sm btn-danger', type: 'button', text: 'حذف', onclick: async () => {
                if (!(await confirmBox(`حذف ${s.full_name}؟ سيتوقف رمز دخوله فورًا. سجلات الحضور التي رصدها تبقى كما هي.`, 'حذف', true))) return;
                try { await rpc('abs_staff_delete', { p_id: s.id }); toast('تم الحذف', 'success'); load(); } catch (e) { toast(e.message, 'error'); }
              } }))))))));
      } catch (e) {
        fill(list, alertBox('error', e.message));
      }
    };
    addBtn.onclick = () => staffModal(null, load);
    impBtn.onclick = () => importModal({
      title: `استيراد ${W('staff')} من Excel`,
      note: `بعد الاستيراد حدّد صلاحيات كل ${W('aStaff')} من زر «تعديل»، ثم أصدر رمز الدخول.`,
      columns: [
        ['full_name', 'الاسم', ['الاسم', 'اسم الموظف', 'اسم الموظفة', 'name'], true],
        ['phone', 'الجوال', ['الجوال', 'رقم الجوال', 'جوال', 'phone', 'mobile'], false],
        ['job_title', 'العمل', ['العمل', 'الوظيفة', 'المسمى', 'المسمى الوظيفي', 'job'], false],
      ],
      validate: (o) => (String(o.full_name).trim().length < 2 ? 'الاسم مفقود' : o.phone && !phoneIntl(o.phone) ? 'الجوال غير صحيح' : null),
      send: (rows) => rpc('abs_staff_import', { p_rows: rows.map(({ full_name, phone, job_title }) => ({ full_name, phone, job_title })) }),
      after: (r) => { toast(`تمت إضافة ${r.inserted} وتحديث ${r.updated}`, 'success'); load(); },
    });
    await load();
  };

  async function staffModal(s, reload) {
    const classes = await getClasses(true).catch(() => []);
    const msg = h('div');
    const name = h('input', { class: 'input', maxlength: '120', value: s?.full_name || '' });
    const job = h('input', { class: 'input', maxlength: '80', value: s?.job_title || '', placeholder: 'مثال: إدارية، وكيلة، معلمة' });
    const phone = h('input', { class: 'input ltr', inputmode: 'tel', maxlength: '14', dir: 'ltr', placeholder: '05XXXXXXXX', value: phoneLocal(s?.phone) });
    const active = h('input', { type: 'checkbox', checked: s ? s.active : true });
    const allCls = h('input', { type: 'checkbox', checked: !!s?.all_classes });
    // الصفوف: من مراحل المدرسة + أي صف موجود في بيانات الطلاب
    const grades = gradesList();
    for (const c of classes) if (!grades.includes(c.grade)) grades.push(c.grade);
    for (const sc of s?.scopes || []) if (!grades.includes(sc.grade)) grades.push(sc.grade);
    const secsOf = (g) => [...new Set(classes.filter((c) => c.grade === g).map((c) => c.section))];
    const gradeRows = grades.map((g) => {
      const mine = (s?.scopes || []).filter((x) => x.grade === g);
      const on = h('input', { type: 'checkbox', checked: mine.length > 0 });
      const secInput = h('input', { class: 'input sec-input', maxlength: '60', placeholder: 'كل الفصول', value: mine.some((x) => x.section === null) ? '' : mine.map((x) => x.section).join('، ') });
      const known = secsOf(g);
      const row = h('div', { class: `scope-row${mine.length ? ' on' : ''}` },
        h('label', { class: 'check' }, on, h('span', {}, h('strong', { text: g }), known.length ? h('span', { class: 'muted small', text: ` — الفصول: ${known.join('، ')}` }) : null)),
        h('div', { class: 'sec-wrap' }, h('span', { class: 'small muted', text: 'الفصول:' }), secInput));
      on.onchange = () => row.classList.toggle('on', on.checked);
      return { g, on, secInput, row };
    });
    const scopeBox = h('div', { class: 'scope-box' }, gradeRows.map((x) => x.row));
    const syncAll = () => scopeBox.classList.toggle('disabled', allCls.checked);
    allCls.onchange = syncAll;
    syncAll();
    const btn = h('button', { class: 'btn btn-primary', type: 'submit', text: 'حفظ' });
    const form = h('form', { novalidate: true }, msg,
      field('الاسم', name, { req: true }),
      h('div', { class: 'row-2' }, field('العمل', job), field('الجوال (لإرسال الرمز عبر واتساب)', phone)),
      h('label', { class: 'check', style: 'margin-bottom:10px' }, active, h('span', { text: 'الحساب نشط' })),
      h('h3', { class: 'sub-title', text: 'صلاحيات الصفوف والفصول' }),
      h('label', { class: 'check all-check' }, allCls, h('span', { text: 'جميع الصفوف والفصول' })),
      h('div', { class: 'hint', text: 'أو اختر صفوفًا محددة. اترك خانة الفصول فارغة لكل فصول الصف، أو اكتب أرقامها مثل: 1، 2' }),
      scopeBox, h('div', { class: 'actions', style: 'margin-top:14px' }, btn));
    const close = modal(s ? `تعديل ${s.full_name}` : `إضافة ${W('aStaff')}`, form, { wide: true });
    form.onsubmit = async (e) => {
      e.preventDefault();
      fill(msg);
      if (name.value.trim().length < 2) return fill(msg, alertBox('error', 'يرجى كتابة الاسم.'));
      if (phone.value.trim() && !phoneIntl(phone.value)) return fill(msg, alertBox('error', 'رقم الجوال غير صحيح، مثال: 0551234567'));
      const scopes = [];
      for (const x of gradeRows) {
        if (!x.on.checked) continue;
        const secs = toLatin(x.secInput.value).split(/[,،\s]+/).map((t) => t.trim()).filter(Boolean);
        if (!secs.length) scopes.push({ grade: x.g, section: null });
        else for (const sec of secs) scopes.push({ grade: x.g, section: sec });
      }
      if (!allCls.checked && !scopes.length && !(await confirmBox(`لم تحدد أي صف، فلن يرى ${s ? s.full_name : 'الحساب'} أي فصل. متابعة؟`))) return;
      busy(btn, true, 'جارٍ الحفظ...');
      try {
        const id = await rpc('abs_staff_save', { p: { id: s?.id || null, full_name: name.value, job_title: job.value, phone: phone.value, active: active.checked, all_classes: allCls.checked, scopes } });
        toast('تم الحفظ', 'success');
        close();
        await reload();
        if (!s) issueCode({ id, full_name: name.value.trim(), phone: phoneIntl(phone.value) }, reload);
      } catch (err) {
        fill(msg, alertBox('error', err.message));
        busy(btn, false, 'حفظ');
      }
    };
  }

  async function issueCode(s, reload) {
    if (s.has_code && !(await confirmBox(`إصدار رمز جديد لـ${s.full_name}؟ سيتوقف الرمز السابق فورًا.`))) return;
    try {
      const code = await rpc('abs_staff_new_code', { p_id: s.id });
      const text = `السلام عليكم ${s.full_name}\nرمز دخولك لمنصة إشعارات وأعذار الغياب — ${settings.school_name}:\n${code}\nرابط الدخول: ${staffUrl()}`;
      modal('رمز الدخول', h('div', {},
        h('p', { text: `رمز ${s.full_name}:` }),
        h('div', { class: 'success-ref code-show', text: code }),
        alertBox('warning', 'يظهر الرمز الآن فقط. انسخه أو أرسله الآن.'),
        h('div', { class: 'actions' },
          h('button', { class: 'btn', type: 'button', text: 'نسخ الرمز', onclick: () => copyText(code) }),
          h('button', { class: 'btn', type: 'button', text: 'نسخ الرسالة', onclick: () => copyText(text) }),
          s.phone ? h('a', { class: 'btn btn-wa', href: waLink(s.phone, text), target: '_blank', rel: 'noopener noreferrer', text: 'إرسال عبر واتساب' }) : null)));
      reload();
    } catch (e) {
      toast(e.message, 'error');
    }
  }

  // ---------------------------------------------------------------------
  // التقارير
  // ---------------------------------------------------------------------
  PAGES.reports = async (el) => {
    const classes = await getClasses();
    const today = todayISO();
    const from = h('input', { class: 'input', type: 'date', value: `${today.slice(0, 8)}01`, max: today });
    const to = h('input', { class: 'input', type: 'date', value: today, max: today });
    const cls = classSelect(classes, '');
    const runBtn = h('button', { class: 'btn btn-primary', type: 'button', text: 'عرض التقرير' });
    const out = h('div');
    let data = null;
    const exportBtn = h('button', { class: 'btn', type: 'button', text: '⬇️ تصدير Excel', disabled: true });
    const printBtn = h('button', { class: 'btn', type: 'button', text: '🖨️ طباعة', disabled: true, onclick: () => window.print() });
    fill(el, pageHead('تقرير الغياب', exportBtn, printBtn),
      h('div', { class: 'card no-print' }, h('div', { class: 'filters' }, field('من', from), field('إلى', to), field('الفصل', cls), h('div', { class: 'field' }, runBtn))),
      out);
    const summarize = (abs) => {
      const by = new Map();
      for (const a of abs) {
        const k = a.student_id;
        if (!by.has(k)) by.set(k, { student: a.student, grade: a.grade, section: a.section, phone: a.guardian_phone, days: 0, approved: 0, pending: 0, rejected: 0, none: 0, notified: 0 });
        const s = by.get(k);
        s.days++;
        s[a.excuse || 'none']++;
        if (a.notified_at) s.notified++;
      }
      return [...by.values()].sort((x, y) => y.days - x.days || x.student.localeCompare(y.student, 'ar'));
    };
    const run = async () => {
      if (!from.value || !to.value || to.value < from.value) return fill(out, alertBox('error', 'يرجى اختيار فترة صحيحة.'));
      fill(out, loading());
      busy(runBtn, true, 'جارٍ التحميل...');
      try {
        const { grade, section } = splitClass(cls.value);
        data = await rpc('abs_report', { p_from: from.value, p_to: to.value, p_grade: grade, p_section: section });
        data.summary = summarize(data.absences);
        const sub = `من ${fmtDate(from.value)} إلى ${fmtDate(to.value)}${grade ? ` — ${classLabel(grade, section)}` : ''}`;
        const tot = data.absences.length;
        const exc = data.absences.filter((a) => a.excuse === 'approved').length;
        const notif = data.absences.filter((a) => a.notified_at).length;
        fill(out, printHead('تقرير الغياب', sub),
          h('div', { class: 'stats' },
            h('div', { class: 'stat' }, h('div', { class: 'num', text: String(data.recorded_days) }), h('div', { class: 'lbl', text: 'أيام مرصودة' })),
            h('div', { class: 'stat red' }, h('div', { class: 'num', text: String(tot) }), h('div', { class: 'lbl', text: 'حالات غياب' })),
            h('div', { class: 'stat green' }, h('div', { class: 'num', text: String(exc) }), h('div', { class: 'lbl', text: 'بعذر مقبول' })),
            h('div', { class: 'stat blue' }, h('div', { class: 'num', text: `${notif}/${tot}` }), h('div', { class: 'lbl', text: 'تم إشعار ولي الأمر' }))),
          h('div', { class: 'card' }, h('h2', { text: `الغياب حسب ${W('student')}` }),
            data.summary.length ? h('div', { class: 'table-wrap' }, h('table', { class: 'table responsive' },
              h('thead', {}, h('tr', {}, ['#', W('student'), 'الفصل', 'أيام الغياب', 'بعذر مقبول', 'قيد المراجعة', 'مرفوض', 'بدون عذر', 'تم الإشعار'].map((t) => h('th', { text: t })))),
              h('tbody', {}, data.summary.map((s, i) => h('tr', {},
                h('td', { 'data-label': '#', text: String(i + 1) }),
                h('td', { 'data-label': W('student') }, h('strong', { text: s.student })),
                h('td', { 'data-label': 'الفصل', text: classLabel(s.grade, s.section) }),
                h('td', { 'data-label': 'أيام الغياب' }, badge('absent', String(s.days))),
                h('td', { 'data-label': 'بعذر مقبول', text: String(s.approved) }),
                h('td', { 'data-label': 'قيد المراجعة', text: String(s.pending) }),
                h('td', { 'data-label': 'مرفوض', text: String(s.rejected) }),
                h('td', { 'data-label': 'بدون عذر', text: String(s.none) }),
                h('td', { 'data-label': 'تم الإشعار', text: `${s.notified}/${s.days}` })))))) : empty('لا يوجد غياب في هذه الفترة.')),
          data.absences.length ? h('div', { class: 'card' }, h('h2', { text: 'تفاصيل أيام الغياب' }), h('div', { class: 'table-wrap' }, h('table', { class: 'table responsive' },
            h('thead', {}, h('tr', {}, ['التاريخ', W('student'), 'الفصل', 'الإشعار', 'العذر'].map((t) => h('th', { text: t })))),
            h('tbody', {}, data.absences.map((a) => h('tr', {},
              h('td', { 'data-label': 'التاريخ', text: fmtDate(a.day, true) }),
              h('td', { 'data-label': W('student'), text: a.student }),
              h('td', { 'data-label': 'الفصل', text: classLabel(a.grade, a.section) }),
              h('td', { 'data-label': 'الإشعار', text: a.notified_at ? `✓ ${fmtTime(a.notified_at)}` : 'لم يُرسل' }),
              h('td', { 'data-label': 'العذر' }, statusBadge(a.excuse)))))))) : null);
        exportBtn.disabled = printBtn.disabled = false;
      } catch (e) {
        fill(out, alertBox('error', e.message));
      }
      busy(runBtn, false, 'عرض التقرير');
    };
    exportBtn.onclick = () => {
      if (!data) return;
      exportXlsx(`absence-report-${from.value}-${to.value}.xlsx`, 'حسب الطالب',
        [W('student'), 'الصف', 'الفصل', 'جوال ولي الأمر', 'أيام الغياب', 'بعذر مقبول', 'قيد المراجعة', 'مرفوض', 'بدون عذر', 'تم الإشعار'],
        data.summary.map((s) => [s.student, s.grade, s.section, phoneLocal(s.phone), s.days, s.approved, s.pending, s.rejected, s.none, s.notified]),
        [{ name: 'التفاصيل', headers: ['التاريخ', W('student'), 'الصف', 'الفصل', 'وقت الإشعار', 'حالة العذر'],
           rows: data.absences.map((a) => [a.day, a.student, a.grade, a.section, a.notified_at ? fmtTime(a.notified_at) : 'لم يُرسل', a.excuse ? STATUS[a.excuse] : 'لا يوجد عذر']) }]);
    };
    runBtn.onclick = run;
    await run();
  };

  // ---------------------------------------------------------------------
  // الإعدادات (المدير)
  // ---------------------------------------------------------------------
  PAGES.settings = async (el) => {
    const msg = h('div');
    const gender = settings.gender;
    const genderBox = h('div', { class: 'choice-row', role: 'radiogroup' },
      [['girls', 'بنات'], ['boys', 'بنين']].map(([v, t]) => h('label', { class: `choice${gender === v ? ' active' : ''}` },
        h('input', { type: 'radio', name: 'gender', value: v, checked: gender === v, onchange: (e) => { genderBox.querySelectorAll('.choice').forEach((c) => c.classList.remove('active')); e.target.parentElement.classList.add('active'); } }), t)));
    const preview = h('div', { class: 'grades-preview' });
    const stageBox = h('div', { class: 'stage-grid' }, STAGES.map(([k, label, grades]) => h('label', { class: `choice stage${settings.stages.includes(k) ? ' active' : ''}` },
      h('input', { type: 'checkbox', value: k, checked: settings.stages.includes(k), onchange: (e) => { e.target.parentElement.classList.toggle('active', e.target.checked); drawPreview(); } }),
      h('span', {}, h('strong', { text: label }), h('span', { class: 'small muted', text: ` (${grades.length} صفوف)` })))));
    const chosenStages = () => [...stageBox.querySelectorAll('input:checked')].map((i) => i.value);
    const drawPreview = () => {
      const out = [];
      for (const [k, , g] of STAGES) if (chosenStages().includes(k)) for (const x of g) if (!out.includes(x)) out.push(x);
      fill(preview, out.length ? [h('span', { class: 'small muted', text: 'الصفوف التي ستظهر في المنصة: ' }), out.map((g) => h('span', { class: 'chip', text: g }))] : h('span', { class: 'save-err small', text: 'اختر مرحلة واحدة على الأقل' }));
    };
    drawPreview();
    const school = h('input', { class: 'input', maxlength: '150', value: settings.school_name === 'اسم المدرسة' ? '' : settings.school_name });
    const dir = h('input', { class: 'input', maxlength: '150', value: settings.directorate || '', placeholder: 'مثال: الإدارة العامة للتعليم بمنطقة عسير' });
    const pname = h('input', { class: 'input', maxlength: '120', value: session.me?.name || '' });
    const wa = h('input', { class: 'input ltr', inputmode: 'tel', maxlength: '14', dir: 'ltr', placeholder: '05XXXXXXXX', value: phoneLocal(settings.whatsapp) });
    const btn = h('button', { class: 'btn btn-primary', type: 'submit', text: 'حفظ الإعدادات' });

    // الشعار
    const logoImg = h('div', { class: 'logo-preview' });
    const drawLogo = () => fill(logoImg, settings.logo_url ? h('img', { src: settings.logo_url, alt: 'الشعار الحالي' }) : h('span', { class: 'muted', text: 'لا يوجد شعار' }));
    drawLogo();
    const logoInput = h('input', { type: 'file', accept: 'image/png,image/jpeg,image/webp' });
    const logoMsg = h('div');
    logoInput.onchange = async () => {
      fill(logoMsg);
      const f = logoInput.files[0];
      if (!f) return;
      if (f.size > 1024 * 1024) return fill(logoMsg, alertBox('error', 'حجم الشعار أكبر من 1 ميجابايت.'));
      const kind = await sniff(f);
      if (!['png', 'jpg', 'webp'].includes(kind)) return fill(logoMsg, alertBox('error', 'الشعار يجب أن يكون صورة PNG أو JPG أو WEBP.'));
      fill(logoMsg, loading('جارٍ الرفع...'));
      try {
        const path = `logo-${Date.now()}.${kind}`;
        const type = { png: 'image/png', jpg: 'image/jpeg', webp: 'image/webp' }[kind];
        const up = await sb.storage.from('abs-logo').upload(path, f, { contentType: type, upsert: true });
        if (up.error) throw up.error;
        const url = sb.storage.from('abs-logo').getPublicUrl(path).data.publicUrl;
        const s = await rpc('abs_save_settings', { p: { school_name: settings.school_name, directorate: settings.directorate, gender: settings.gender, stages: settings.stages, whatsapp: settings.whatsapp, logo_url: url } });
        settings = { ...settings, ...s };
        drawLogo();
        fill(logoMsg, alertBox('success', 'تم تحديث الشعار.'));
      } catch (e) {
        fill(logoMsg, alertBox('error', e instanceof AppError ? e.message : errText(e)));
      }
    };
    const removeLogo = h('button', { class: 'btn btn-sm btn-danger', type: 'button', text: 'إزالة الشعار', onclick: async () => {
      try {
        const s = await rpc('abs_save_settings', { p: { school_name: settings.school_name, directorate: settings.directorate, gender: settings.gender, stages: settings.stages, whatsapp: settings.whatsapp, logo_url: '' } });
        settings = { ...settings, ...s };
        drawLogo();
      } catch (e) { toast(e.message, 'error'); }
    } });

    const form = h('form', { novalidate: true, class: 'card' }, h('h2', { text: 'بيانات المدرسة' }), msg,
      h('div', { class: 'field' }, h('span', { class: 'label', text: 'نوع المدرسة' }), genderBox,
        h('div', { class: 'hint', text: 'يغيّر صيغة الكلمات في المنصة ورسائل واتساب: الطالبة/الطالب، الطالبات/الطلاب، ابنتكم/ابنكم.' })),
      h('div', { class: 'field' }, h('span', { class: 'label', text: 'المرحلة الدراسية (يمكن اختيار أكثر من مرحلة)' }), stageBox, preview),
      field('اسم المدرسة', school, { req: true }),
      field('الإدارة التعليمية', dir),
      field(`اسم ${W('principal')}`, pname),
      field('رقم واتساب المدرسة (اختياري)', wa, { hint: 'يظهر لأولياء الأمور زر للتواصل مع المدرسة.' }),
      btn);
    form.onsubmit = async (e) => {
      e.preventDefault();
      fill(msg);
      const st = chosenStages();
      if (!st.length) return fill(msg, alertBox('error', 'يرجى اختيار مرحلة دراسية واحدة على الأقل.'));
      if (school.value.trim().length < 3) return fill(msg, alertBox('error', 'يرجى كتابة اسم المدرسة.'));
      if (wa.value.trim() && !phoneIntl(wa.value)) return fill(msg, alertBox('error', 'رقم واتساب غير صحيح، مثال: 0551234567'));
      busy(btn, true, 'جارٍ الحفظ...');
      try {
        const s = await rpc('abs_save_settings', { p: { school_name: school.value, directorate: dir.value, gender: genderBox.querySelector('input:checked').value, stages: st, whatsapp: wa.value, principal_name: pname.value } });
        settings = { ...settings, ...s };
        session.me = await rpc('abs_me');
        toast('تم حفظ الإعدادات', 'success');
        render();
      } catch (err) {
        fill(msg, alertBox('error', err.message));
        busy(btn, false, 'حفظ الإعدادات');
      }
    };
    fill(el, pageHead('الإعدادات'), form,
      h('div', { class: 'card' }, h('h2', { text: 'شعار المدرسة' }), h('div', { class: 'logo-row' }, logoImg,
        h('div', {}, h('label', { class: 'btn' }, logoInput, '⬆️ رفع شعار (PNG/JPG حتى 1 ميجابايت)'), settings.logo_url ? removeLogo : null)), logoMsg),
      linksCard());
  };

  // =====================================================================
  // Excel
  // =====================================================================
  let excelPromise = null;
  function loadExcel() {
    if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
    if (!excelPromise) {
      excelPromise = new Promise((resolve, reject) => {
        const s = document.createElement('script');
        s.src = EXCELJS.src;
        s.integrity = EXCELJS.integrity;
        s.crossOrigin = 'anonymous';
        s.onload = () => resolve(window.ExcelJS);
        s.onerror = () => { excelPromise = null; reject(new AppError('تعذر تحميل مكتبة Excel. تحقق من الإنترنت.')); };
        document.head.append(s);
      });
    }
    return excelPromise;
  }
  async function exportXlsx(filename, sheet, headers, rows, extra = []) {
    try {
      const XL = await loadExcel();
      const wb = new XL.Workbook();
      const addSheet = (name, hd, rs) => {
        const ws = wb.addWorksheet(name.slice(0, 31), { views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }] });
        ws.addRow(hd);
        // كل الخلايا نصوص أو أرقام فقط (لا معادلات) لمنع تنفيذ أي محتوى
        for (const r of rs) ws.addRow(r.map((v) => (typeof v === 'number' ? v : String(v ?? '').replace(/^[=+\-@]/, "'$&"))));
        ws.getRow(1).font = { bold: true };
        ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F4EE' } };
        ws.columns.forEach((c, i) => (c.width = Math.min(45, Math.max(12, ...[hd[i], ...rs.map((r) => r[i])].map((v) => String(v ?? '').length + 2)))));
      };
      addSheet(sheet, headers, rows);
      for (const x of extra) addSheet(x.name, x.headers, x.rows);
      const buf = await wb.xlsx.writeBuffer();
      const a = h('a', { href: URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })), download: filename });
      document.body.append(a);
      a.click();
      setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    } catch (e) {
      toast(e instanceof AppError ? e.message : 'تعذر إنشاء ملف Excel.', 'error');
    }
  }

  // فحص نوع الملف من محتواه الفعلي (وليس الامتداد فقط)
  async function sniff(file) {
    const b = new Uint8Array(await file.slice(0, 12).arrayBuffer());
    if (b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46) return 'pdf';
    if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'png';
    if (b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return 'jpg';
    if (b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 && b[8] === 0x57 && b[9] === 0x45 && b[10] === 0x42 && b[11] === 0x50) return 'webp';
    return null;
  }

  // =====================================================================
  // بوابة ولي الأمر
  // =====================================================================
  const guardian = { nid: '', data: null };
  function guardianShell(...kids) {
    return h('div', { class: 'portal' }, h('div', { class: 'card-main' }, brand(), h('h1', { class: 'portal-title', text: 'بوابة ولي الأمر' }), ...kids),
      h('div', { class: 'footer' }, settings.whatsapp ? h('a', { class: 'btn btn-wa btn-sm', href: waLink(settings.whatsapp, `السلام عليكم، أنا ولي أمر ${W('student')}/ `), target: '_blank', rel: 'noopener noreferrer', text: 'تواصل مع المدرسة عبر واتساب' }) : null));
  }

  function guardianPage(query) {
    const day = isISO(query.get('d')) ? query.get('d') : null;
    if (guardian.data) return guardianStudent(day);
    const msg = h('div');
    const nid = h('input', { class: 'input ltr nid-input', inputmode: 'numeric', autocomplete: 'off', maxlength: '10', dir: 'ltr', placeholder: '1XXXXXXXXX' });
    const btn = h('button', { class: 'btn btn-primary btn-block', type: 'submit', text: 'دخول' });
    const form = h('form', { novalidate: true },
      h('p', { class: 'portal-sub', text: `أدخل رقم هوية ${W('student')} لعرض صفحته وتقديم عذر الغياب.` }),
      msg, field(`رقم هوية ${W('student')}`, nid, { req: true }), btn);
    nid.oninput = () => { const d = digits(nid.value).slice(0, 10); if (nid.value !== d) nid.value = d; };
    form.onsubmit = async (e) => {
      e.preventDefault();
      fill(msg);
      const v = digits(nid.value);
      if (v.length !== 10) return fill(msg, alertBox('error', 'رقم الهوية يجب أن يكون 10 أرقام.'));
      busy(btn, true, 'جارٍ التحقق...');
      try {
        guardian.data = await rpc('abs_g_open', { p_nid: v });
        guardian.nid = v;
        guardianStudent(day);
      } catch (err) {
        fill(msg, alertBox('error', err.message));
        busy(btn, false, 'دخول');
      }
    };
    mount(guardianShell(form));
  }

  async function guardianRefresh() {
    guardian.data = await rpc('abs_g_open', { p_nid: guardian.nid });
  }

  function guardianStudent(day, notice = null) {
    const d = guardian.data;
    const exit = h('button', { class: 'btn btn-sm', type: 'button', text: 'خروج', onclick: () => { guardian.data = null; guardian.nid = ''; guardianPage(new URLSearchParams()); } });
    const absences = d.absences.length
      ? h('div', { class: 'abs-list' }, d.absences.map((a) => h('div', { class: 'abs-item' },
          h('div', {}, h('strong', { text: fmtDate(a.day, true) }), h('div', {}, statusBadge(a.excuse))),
          !a.excuse || a.excuse === 'rejected' ? h('button', { class: 'btn btn-sm btn-primary', type: 'button', text: 'تقديم عذر', onclick: () => guardianForm(a.day) }) : null)))
      : h('p', { class: 'muted small', text: 'لا يوجد غياب مسجل خلال آخر 45 يومًا.' });
    const excuses = d.excuses.length
      ? h('div', { class: 'abs-list' }, d.excuses.map((x) => h('div', { class: 'abs-item' },
          h('div', {}, h('span', { class: 'ref', text: x.ref }), h('div', { class: 'small', text: x.date_from === x.date_to ? fmtDate(x.date_from) : `${fmtDate(x.date_from)} — ${fmtDate(x.date_to)}` }),
            x.review_note ? h('div', { class: 'small save-err', text: `سبب الرفض: ${x.review_note}` }) : null),
          statusBadge(x.status))))
      : h('p', { class: 'muted small', text: 'لم تُقدَّم أعذار بعد.' });
    mount(guardianShell(
      notice,
      h('div', { class: 'student-card' },
        h('div', {}, h('div', { class: 'small muted', text: W('student') }), h('strong', { class: 'student-name', text: d.full_name }), h('div', { class: 'small', text: classLabel(d.grade, d.section) })),
        exit),
      h('h2', { class: 'g-sub', text: 'أيام الغياب (آخر 45 يومًا)' }), absences,
      h('h2', { class: 'g-sub', text: 'طلبات العذر' }), excuses,
      h('button', { class: 'btn btn-primary btn-block', type: 'button', style: 'margin-top:16px', text: '+ تقديم عذر غياب', onclick: () => guardianForm(day) })));
    if (day && !notice && d.absences.some((a) => a.day === day && !a.excuse)) guardianForm(day);
  }

  function guardianForm(day) {
    const d = guardian.data;
    const today = todayISO();
    const msg = h('div');
    const from = h('input', { class: 'input', type: 'date', value: day || today, min: addDays(today, -45), max: addDays(today, 30) });
    const to = h('input', { class: 'input', type: 'date', value: day || today, min: addDays(today, -45), max: addDays(today, 30) });
    from.onchange = () => { if (!to.value || to.value < from.value) to.value = from.value; };
    const type = selectEl([['', 'اختر نوع العذر'], ...TYPES], '');
    const other = h('textarea', { class: 'textarea', maxlength: '300', rows: '2' });
    const counter = h('div', { class: 'hint', text: '0/300' });
    other.oninput = () => (counter.textContent = `${other.value.length}/300`);
    const otherWrap = field('يرجى توضيح العذر', other, { req: true });
    otherWrap.append(counter);
    otherWrap.hidden = true;
    type.onchange = () => {
      otherWrap.hidden = type.value !== 'other';
      if (type.value !== 'other') { other.value = ''; counter.textContent = '0/300'; }
    };
    const details = h('textarea', { class: 'textarea', maxlength: '1000', placeholder: 'تفاصيل إضافية (اختياري)' });
    const sname = h('input', { class: 'input', maxlength: '100', autocomplete: 'name' });
    const rel = selectEl([['', 'اختر'], ...RELATIONS.map((r) => [r, r])], '');
    const phone = h('input', { class: 'input ltr', inputmode: 'tel', maxlength: '14', dir: 'ltr', placeholder: '05XXXXXXXX', autocomplete: 'tel' });
    const file = h('input', { type: 'file', accept: 'application/pdf,image/jpeg,image/png' });
    const fileName = h('div', { class: 'hint', text: 'PDF أو صورة JPG/PNG — حتى 5 ميجابايت (اختياري)' });
    file.onchange = () => (fileName.textContent = file.files[0] ? `📎 ${file.files[0].name}` : 'PDF أو صورة JPG/PNG — حتى 5 ميجابايت (اختياري)');
    const btn = h('button', { class: 'btn btn-primary btn-block', type: 'submit', text: 'إرسال العذر' });
    const back = h('button', { class: 'btn btn-block', type: 'button', style: 'margin-top:8px', text: 'رجوع', onclick: () => guardianStudent(null) });
    const form = h('form', { novalidate: true },
      h('div', { class: 'student-card' }, h('div', {}, h('div', { class: 'small muted', text: W('student') }), h('strong', { class: 'student-name', text: d.full_name }), h('div', { class: 'small', text: classLabel(d.grade, d.section) }))),
      h('h2', { class: 'g-sub', text: 'تقديم عذر غياب' }), msg,
      h('div', { class: 'row-2' }, field('من تاريخ', from, { req: true }), field('إلى تاريخ', to, { req: true })),
      field('نوع العذر', type, { req: true }), otherWrap, field('التفاصيل', details),
      h('div', { class: 'row-2' }, field('اسم مقدم العذر', sname, { req: true }), field('صلة القرابة', rel, { req: true })),
      field('رقم الجوال', phone, { req: true }),
      h('div', { class: 'field' }, h('span', { class: 'label', text: 'المرفق (تقرير طبي أو ما يثبت العذر)' }), h('label', { class: 'file-drop' }, file, h('div', { text: '📎 اختر ملفًا' }), fileName)),
      btn, back);
    form.onsubmit = async (e) => {
      e.preventDefault();
      fill(msg);
      const err = (t) => { fill(msg, alertBox('error', t)); msg.scrollIntoView({ block: 'center' }); };
      if (!isISO(from.value) || !isISO(to.value)) return err('يرجى تحديد تاريخ الغياب.');
      if (to.value < from.value) return err('تاريخ النهاية قبل تاريخ البداية.');
      if (!type.value) return err('يرجى اختيار نوع العذر.');
      if (type.value === 'other' && other.value.trim().length < 3) return err('يرجى توضيح العذر.');
      if (sname.value.trim().length < 2) return err('يرجى كتابة اسم مقدم العذر.');
      if (!rel.value) return err('يرجى اختيار صلة القرابة.');
      if (!phoneIntl(phone.value)) return err('رقم الجوال غير صحيح، مثال: 0551234567');
      const f = file.files[0];
      let kind = null;
      if (f) {
        if (f.size > MAX_FILE) return err('حجم المرفق أكبر من 5 ميجابايت.');
        kind = await sniff(f);
        if (!['pdf', 'png', 'jpg'].includes(kind)) return err('المرفق يجب أن يكون PDF أو صورة JPG/PNG.');
      }
      busy(btn, true, 'جارٍ الإرسال...');
      try {
        let path = null;
        if (f) {
          const rnd = crypto.getRandomValues(new Uint8Array(8)).reduce((s, b) => s + b.toString(16).padStart(2, '0'), '');
          path = `g/${d.token}/${rnd}.${kind}`;
          const up = await sb.storage.from('abs-files').upload(path, f, { contentType: { pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg' }[kind], upsert: false });
          if (up.error) throw new AppError(/row-level|policy|403|Unauthorized/i.test(up.error.message) ? 'انتهت الجلسة، يرجى إدخال رقم الهوية مرة أخرى.' : errText(up.error));
        }
        const r = await rpc('abs_g_submit', { p_token: d.token, p: {
          date_from: from.value, date_to: to.value, excuse_type: type.value, other_text: type.value === 'other' ? other.value : null,
          details: details.value, submitter_name: sname.value, relation: rel.value, phone: phone.value, file_path: path } });
        await guardianRefresh().catch(() => {});
        guardianStudent(null, h('div', { class: 'success-box' },
          alertBox('success', 'تم استلام العذر بنجاح، وستتم مراجعته من المدرسة.'),
          h('div', { class: 'small muted', text: 'رقم الطلب:' }), h('div', { class: 'success-ref', text: r.ref })));
      } catch (ex) {
        if (ex.code === '28000') {
          guardian.data = null;
          return guardianPage(new URLSearchParams());
        }
        err(ex.message || GENERIC);
        busy(btn, false, 'إرسال العذر');
      }
    };
    mount(guardianShell(form));
  }

  // =====================================================================
  // التشغيل
  // =====================================================================
  (async () => {
    if (!configured) return render();
    try {
      await loadSettings();
    } catch (e) {
      return mount(h('div', { class: 'login-wrap' }, h('div', { class: 'card-main' },
        alertBox('error', e.message || NETWORK),
        h('p', { class: 'small muted', text: 'إذا كانت هذه أول مرة: تأكد من تنفيذ ملف supabase.sql في Supabase، ومن صحة الرابط والمفتاح في أعلى app.js.' }),
        h('button', { class: 'btn', type: 'button', text: 'إعادة المحاولة', onclick: () => location.reload() }))));
    }
    if (parseHash().path !== '/guardian') await restoreSession().catch(() => false);
    render();
  })();
})();
