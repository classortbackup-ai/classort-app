/*!
 * کلاسورت — لایه‌ی ورود، لایسنس، پشتیبانی و ذخیره‌ی ابری (نسخه‌ی آنلاین)
 * Loaded in <head> before the app:  vendor/supabase.js → config.js → classort-auth.js
 * Uses the app's own CSS variables (--canvas, --bg, --paper, --field, --acc …).
 *
 * Rules: opening the app needs internet; once inside, the solver keeps running offline and saving
 * waits for the connection. Suspension / expiry / removal locks the app on the next check and wipes local data.
 *
 * window.Classort:
 *   ready: Promise<info>   info, canWrite, isAdmin, online, rev
 *   load() → {data, rev, updated_by}        save(data,{force}) → {ok,rev} | {ok:false, reason}
 *   saveVersion(title, kind, data), listVersions(), restoreVersion(id)
 *   reportError(msg, stack, ctx), onLock(fn), setSync(state, text), contextProvider = () => ({…})
 *   events on window: classort:ready, classort:info
 */
(function () {
  "use strict";
  const C = window.CLASSORT_CONFIG || {};
  const DEVICE_KEY = "classort-device-id", AUTH_KEY = "classort-auth";

  /* ---------- device ---------- */
  function deviceId() {
    let id = null;
    try { id = localStorage.getItem(DEVICE_KEY); } catch (e) {}
    if (!id || !/^[a-f0-9]{32}$/.test(id)) {
      const b = new Uint8Array(16); crypto.getRandomValues(b);
      id = [...b].map((x) => x.toString(16).padStart(2, "0")).join("");
      try { localStorage.setItem(DEVICE_KEY, id); } catch (e) {}
    }
    return id;
  }
  function deviceLabel() {
    const ua = navigator.userAgent;
    const os = /Windows/.test(ua) ? "Windows" : /Mac OS/.test(ua) ? "Mac" : /Android/.test(ua) ? "Android" : /iPhone|iPad/.test(ua) ? "iOS" : /Linux/.test(ua) ? "Linux" : "؟";
    const br = /Edg\//.test(ua) ? "Edge" : /Chrome\//.test(ua) ? "Chrome" : /Firefox\//.test(ua) ? "Firefox" : /Safari\//.test(ua) ? "Safari" : "";
    return (os + " " + br).trim();
  }
  const DEVICE = deviceId();
  const sb = window.supabase.createClient(C.SUPABASE_URL, C.SUPABASE_ANON_KEY, {
    auth: { persistSession: true, autoRefreshToken: true, storageKey: AUTH_KEY },
    global: { headers: { "x-device-id": DEVICE } },
  });

  /* ---------- text ---------- */
  const T = {
    "Invalid login credentials": "ایمیل یا رمز اشتباهه.",
    network: "اتصال به سرور برقرار نشد. اینترنت رو چک کن.",
    invalid_code: "این کد معتبر نیست یا قبلاً استفاده شده.",
    code_expired: "مهلت این کد تموم شده. با پشتیبانی کلاسورت تماس بگیر.",
    bad_code: "کد باید به شکل CLS-XXXX-XXXX-XXXX باشه.",
    faculty_required: "اسم دانشکده رو بنویس.",
    bad_email: "ایمیل معتبر نیست.",
    weak_password: "رمز باید حداقل ۸ کاراکتر باشه.",
    email_taken: "این ایمیل قبلاً ثبت شده.",
    already_member: "این حساب قبلاً عضو یه دانشکده‌ست.",
    user_limit: "به سقف تعداد کاربر لایسنس رسیدی.",
    bad_role: "نقش نامعتبره.",
    cannot_change_self: "نمی‌تونی نقش یا وضعیت خودت رو تغییر بدی.",
    forbidden: "اجازه‌ی این کار رو نداری.",
    not_found: "پیدا نشد.",
    too_large: "حجم داده بیش از حد مجازه.",
    too_short: "کمی بیشتر توضیح بده.",
    rate_limited: "گزارش‌های زیادی فرستادی؛ کمی بعد دوباره امتحان کن.",
    context_changed: "حالت دسترسی عوض شده؛ صفحه دوباره بارگذاری می‌شه.",
    no_session: "دوباره وارد شو.",
    server: "خطای سرور. چند لحظه بعد دوباره امتحان کن.",
  };
  const LOCK = {
    license_suspended: ["دسترسی معلق شده", "لایسنس این دانشکده موقتاً معلق شده. با پشتیبانی کلاسورت تماس بگیر."],
    license_expired: ["لایسنس منقضی شده", "مهلت لایسنس این دانشکده تموم شده. برای تمدید با پشتیبانی کلاسورت تماس بگیر."],
    license_revoked: ["لایسنس باطل شده", "این لایسنس دیگه معتبر نیست."],
    no_license: ["لایسنس پیدا نشد", "این دانشکده لایسنس فعالی نداره."],
    user_disabled: ["حساب غیرفعاله", "ادمین دانشکده حساب تو رو غیرفعال کرده."],
    device_limit: ["سقف دستگاه پر شده", "این حساب روی تعداد مجاز دستگاه‌های فعاله. اگر خودت صاحب حسابی، «ریست دستگاه‌های من» رو بزن (هر ۷ روز یک بار)؛ وگرنه از ادمین دانشکده بخواه «ریست دستگاه» رو برای حسابت بزنه، بعد دوباره امتحان کن."],
    device_unknown: ["دستگاه ثبت نشده", "این دستگاه برای این حساب ثبت نیست. دوباره امتحان کن."],
    offline_start: ["اینترنت لازمه", "برای ورود به کلاسورت باید به اینترنت وصل باشی. بعد از ورود، اگه اینترنت قطع بشه، محاسبه‌ی برنامه ادامه پیدا می‌کنه."],
  };
  const WIPE = ["license_suspended", "license_expired", "license_revoked", "no_license", "user_disabled", "no_membership"];
  const ROLE = { admin: "ادمین دانشکده", editor: "ویرایشگر", viewer: "فقط‌خواندنی" };
  const ACT = { "workspace.save": "ذخیره‌ی داده", "version.save": "ذخیره‌ی نسخه", "version.delete": "حذف نسخه", "version.restore": "بازگردانی نسخه",
    "member.add": "افزودن کاربر", "member.remove": "حذف کاربر", "member.update": "تغییر نقش/وضعیت کاربر", "member.password": "تغییر رمز کاربر",
    "devices.reset": "ریست دستگاه", "devices.self_reset": "ریست دستگاه توسط خود کاربر", "device.register": "ثبت دستگاه جدید", "license.activate": "فعال‌سازی دانشکده",
    "support.grant": "اجازه به پشتیبانی", "support.revoke": "لغو اجازه‌ی پشتیبانی", "support.enter": "ورود پشتیبانی", "support.exit": "خروج پشتیبانی",
    "support.report": "گزارش پایان پشتیبانی", "support.snapshot": "نسخه‌ی پشتیبان قبل از ویرایش پشتیبانی", "problem.report": "گزارش مشکل",
    "owner.license.update": "تغییر لایسنس", "owner.member.disable": "تغییر وضعیت کاربر توسط کلاسورت" };

  function errText(e) {
    const m = (e && (e.error || e.message || e)) + "";
    if (/^[\u0600-\u06FF«]/.test(m)) return m;          // already a Persian message
    const w = m.match(/self_reset_wait\|(\S+)/);
    if (w) return `ریست دستگاه توسط خودت هر ۷ روز فقط یک بار ممکنه؛ دفعه‌ی بعد از ${jtime(w[1])}. اگه الان لازمه، از ادمین دانشکده بخواه «ریست دستگاه» رو برات بزنه.`;
    if (/Failed to fetch|NetworkError|network|Load failed/i.test(m)) return T.network;
    for (const k in T) if (m.includes(k)) return T[k];
    return "خطا: " + m;
  }
  const esc = (s) => (s ?? "").toString().replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const jdate = (d) => d ? new Intl.DateTimeFormat("fa-IR-u-ca-persian", { year: "numeric", month: "long", day: "numeric" }).format(new Date(d)) : "—";
  const jtime = (d) => d ? new Intl.DateTimeFormat("fa-IR-u-ca-persian", { month: "long", day: "numeric", hour: "2-digit", minute: "2-digit" }).format(new Date(d)) : "—";
  const faNum = (n) => Number(n).toLocaleString("fa-IR");
  const LOGO = `<svg viewBox="62 103 376 292" fill="currentColor"><path d="M167 127Q167 118 176 118L336 118Q345 118 350.54 125.1L417.46 210.9Q423 218 414 218L293 218Q290 218 291.71 220.47L331.86 278.36Q333 280 333 282L333 371Q333 380 324 380L164 380Q155 380 149.46 372.9L82.54 287.1Q77 280 86 280L303 280Q306 280 304.26 277.55L263.16 219.63Q262 218 260 218L176 218Q167 218 167 209Z"/></svg>`;
  const IC_USER = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="8.5" r="3.8"/><path d="M4.5 20a7.5 7.5 0 0 1 15 0"/></svg>`;

  /* ---------- styles: app variables, scoped cls-* ---------- */
  const css = `
  html.cls-locked body > *:not(#cls-gate){visibility:hidden!important}
  #cls-gate{position:fixed;inset:0;z-index:2147483000;background:var(--canvas,#032B43);color:var(--ink,#032B43);font-family:"Vaz",Tahoma,sans-serif;display:grid;place-items:center;padding:20px;direction:rtl;overflow:auto;font-size:14px;line-height:1.6}
  .cls-card{background:var(--bg,#EEF3F8);color:var(--ink,#032B43);border-radius:30px;padding:32px 30px;width:100%;max-width:430px}
  .cls-card .cls-mark{width:52px;height:52px;color:var(--canvas,#032B43);margin-bottom:12px;display:block}
  html[data-theme=dark] .cls-card .cls-mark{color:var(--acc)}
  .cls-card h1{margin:0;font-size:26px;font-weight:800;letter-spacing:-.3px}
  .cls-card h2{margin:14px 0 4px;font-size:19px;font-weight:800}
  .cls-card p{margin:0 0 18px;color:var(--ink2,#3C5466);font-size:13px}
  .cls-sub{color:var(--mute,#7A8D9B);font-size:12.5px}
  .cls-tabs{display:flex;gap:24px;margin:18px 0 16px}
  .cls-tab{background:none;border:0;padding:0;cursor:pointer;font:inherit;font-size:19px;font-weight:700;color:var(--tab,#A9B8C4)}
  .cls-tab.on{color:var(--ink,#032B43)}
  .cls-f{display:flex;flex-direction:column;gap:5px;margin-bottom:12px;font-size:11.5px;color:var(--mute,#7A8D9B);font-weight:600}
  .cls-f input,.cls-f select,.cls-f textarea{font:inherit;font-size:14px;color:var(--ink);background:var(--field,#DFE8F1);border:0;border-radius:12px;padding:10px 13px;outline:none;width:100%;box-shadow:inset 0 0 0 1.5px transparent}
  .cls-f input:focus,.cls-f select:focus,.cls-f textarea:focus{box-shadow:inset 0 0 0 2px var(--acc);background:var(--paper)}
  .cls-ltr{direction:ltr;text-align:left}
  .cls-row2{display:grid;grid-template-columns:1fr 1fr;gap:10px}
  .cls-btn{display:inline-flex;align-items:center;justify-content:center;gap:7px;border:0;background:var(--field,#DFE8F1);color:var(--ink);border-radius:999px;padding:9px 20px;cursor:pointer;font:inherit;font-weight:600;white-space:nowrap}
  .cls-btn:hover{background:var(--acc-t);color:var(--acc)}
  .cls-btn.pri{background:var(--acc,#3F88C5);color:var(--on-acc,#fff)}
  .cls-btn.pri:hover{background:var(--acc2)}
  .cls-btn.gold{background:var(--gold,#FFBA08);color:var(--gold-ink,#032B43)}
  .cls-btn.danger{background:var(--err-t);color:var(--err)}
  .cls-btn.ghost{background:transparent;color:var(--ink2)}
  .cls-btn.sm{padding:5px 13px;font-size:12.5px}
  .cls-btn.wide{width:100%;padding:12px}
  .cls-btn[disabled]{opacity:.45;pointer-events:none}
  .cls-err{color:var(--err,#B00000);font-size:13px;min-height:20px;margin:2px 0 8px;font-weight:600}
  .cls-ok{color:var(--ok);font-weight:700}
  /* account button in the app rail */
  .cls-ri{position:relative}
  .cls-ri .cls-dot{position:absolute;bottom:9px;left:9px;width:9px;height:9px;border-radius:50%;background:#4FC2B1;box-shadow:0 0 0 2px var(--canvas)}
  .cls-ri .cls-dot.off{background:var(--gold,#FFBA08)} .cls-ri .cls-dot.err{background:#FF6B6B}
  .cls-pop{position:fixed;z-index:2147482001;min-width:260px;max-width:320px;background:var(--paper);color:var(--ink);border-radius:18px;box-shadow:var(--shadow);padding:8px;font-family:"Vaz",Tahoma,sans-serif;direction:rtl;font-size:14px}
  .cls-pop .h{padding:8px 12px 10px;border-bottom:1px solid var(--line2);margin-bottom:6px}
  .cls-pop .h b{display:block}
  .cls-pop button.i{display:block;width:100%;text-align:right;background:none;border:0;padding:9px 12px;border-radius:10px;font:inherit;cursor:pointer;color:inherit;font-weight:500}
  .cls-pop button.i:hover{background:var(--field)}
  .cls-pop .sync{font-size:12px;color:var(--mute);padding:6px 12px}
  /* banners */
  .cls-bar{position:fixed;bottom:0;left:50%;transform:translateX(-50%);z-index:2147482000;display:flex;align-items:center;gap:12px;font:13px/1.6 "Vaz",Tahoma,sans-serif;direction:rtl;padding:7px 8px 7px 18px;border-radius:16px 16px 0 0;box-shadow:var(--shadow);max-width:96vw}
  .cls-bar.op{background:var(--gold,#FFBA08);color:var(--gold-ink,#032B43);font-weight:700}
  .cls-bar.info{background:var(--canvas);color:#EEF3F8}
  .cls-bar.warn{background:var(--warn-t);color:var(--ink)}
  .cls-bar .cls-btn{padding:4px 12px;font-size:12.5px}
  /* modal */
  .cls-modal{position:fixed;inset:0;z-index:2147482500;background:rgba(3,43,67,.5);display:grid;place-items:center;padding:16px;direction:rtl;font-family:"Vaz",Tahoma,sans-serif;font-size:14px;line-height:1.6}
  .cls-modal .box{background:var(--paper);color:var(--ink);border-radius:24px;width:100%;max-width:620px;max-height:90vh;display:flex;flex-direction:column;box-shadow:var(--shadow)}
  .cls-modal .mh{display:flex;justify-content:space-between;align-items:center;padding:20px 24px 8px;gap:10px}
  .cls-modal .mh h3{margin:0;font-size:18px;font-weight:800}
  .cls-modal .mb{padding:8px 24px 22px;overflow:auto}
  .cls-modal .x{border:0;background:var(--field);color:var(--ink2);width:34px;height:34px;border-radius:50%;cursor:pointer;font-size:18px;flex:none}
  .cls-list{display:flex;flex-direction:column;gap:8px;margin-bottom:14px}
  .cls-u{display:flex;align-items:center;gap:12px;background:var(--bg);border-radius:16px;padding:10px 14px;flex-wrap:wrap}
  .cls-u .nm{flex:1;min-width:150px}
  .cls-u .nm b{display:block}
  .cls-u select{font:inherit;font-size:13px;background:var(--paper);border:0;border-radius:10px;padding:5px 8px}
  .cls-u .acts{display:flex;gap:4px;flex-wrap:wrap}
  .cls-box{background:var(--bg);border-radius:18px;padding:14px 16px;margin-bottom:12px}
  .cls-log .r{display:grid;grid-template-columns:120px 1fr;gap:10px;padding:8px 0;border-bottom:1px solid var(--line2);font-size:13px}
  .cls-log .t{color:var(--mute);font-size:12px}
  .cls-log .s{color:var(--warn);font-weight:700}
  @media (max-width:600px){.cls-modal{align-items:end;padding:0}.cls-modal .box{border-radius:24px 24px 0 0;max-height:92vh}.cls-log .r{grid-template-columns:1fr;gap:0}.cls-row2{grid-template-columns:1fr}.cls-f input,.cls-f textarea{font-size:16px}}
  `;
  const style = document.createElement("style"); style.textContent = css; document.head.appendChild(style);
  document.documentElement.classList.add("cls-locked");

  /* ---------- state ---------- */
  const lockHandlers = [];
  let info = null, rev = 0, pollTimer = null, gate = null, acctBtn = null, sync = { s: "saved", t: "" };
  let resolveReady; const ready = new Promise((r) => (resolveReady = r));
  const whenBody = (fn) => document.body ? fn() : document.addEventListener("DOMContentLoaded", fn, { once: true });
  const $g = () => { if (!gate) { gate = document.createElement("div"); gate.id = "cls-gate"; document.body.appendChild(gate); } document.documentElement.classList.add("cls-locked"); return gate; };
  const hideGate = () => { if (gate) { gate.remove(); gate = null; } document.documentElement.classList.remove("cls-locked"); };

  async function wipeLocal() {
    try { const d = localStorage.getItem(DEVICE_KEY), th = localStorage.getItem("gaah-theme"); localStorage.clear(); sessionStorage.clear();
      if (d) localStorage.setItem(DEVICE_KEY, d); if (th) localStorage.setItem("gaah-theme", th); } catch (e) {}
    try { if (indexedDB.databases) for (const db of await indexedDB.databases()) if (db.name) indexedDB.deleteDatabase(db.name); } catch (e) {}
  }

  /* ---------- screens ---------- */
  function card(inner) { $g().innerHTML = `<div class="cls-card"><span class="cls-mark">${LOGO}</span>${inner}</div>`; return gate.firstElementChild; }

  function screenLogin(tab = "login", error = "", noFaculty = false) {
    const el = card(`
      <h1>کلاسورت</h1><div class="cls-sub">برنامه‌ریزی کلاس، استاد و دانشجو</div>
      ${noFaculty ? `<h2>فعال‌سازی دانشکده</h2><p>این حساب هنوز به دانشکده‌ای وصل نیست. کد فعال‌سازی رو وارد کن تا ادمین دانشکده‌ی جدید بشی.</p>` : `
      <div class="cls-tabs"><button type="button" class="cls-tab ${tab === "login" ? "on" : ""}" data-tab="login">ورود</button>
        <button type="button" class="cls-tab ${tab === "activate" ? "on" : ""}" data-tab="activate">فعال‌سازی با کد</button></div>`}
      <form id="cls-form" novalidate>
      ${tab === "login" ? `
        <label class="cls-f">ایمیل<input class="cls-ltr" type="email" name="email" autocomplete="username" inputmode="email"></label>
        <label class="cls-f">رمز<input class="cls-ltr" type="password" name="password" autocomplete="current-password"></label>
        <div class="cls-err">${esc(error)}</div>
        <button class="cls-btn pri wide">ورود</button>
        <p style="margin:14px 0 0">حساب نداری؟ از ادمین دانشکده‌ات بخواه برات بسازه.</p>` : `
        ${noFaculty ? "" : `<p style="margin-top:-4px">کد رو از کلاسورت گرفتی؟ با این فرم دانشکده و حساب ادمینش ساخته می‌شه.</p>`}
        <label class="cls-f">کد فعال‌سازی<input class="cls-ltr" name="code" placeholder="CLS-XXXX-XXXX-XXXX" autocomplete="off" style="letter-spacing:.06em"></label>
        <div class="cls-row2"><label class="cls-f">اسم دانشکده<input name="faculty" maxlength="120"></label><label class="cls-f">دانشگاه<input name="university" maxlength="120"></label></div>
        ${noFaculty ? "" : `
        <label class="cls-f">اسم خودت<input name="display_name" maxlength="80"></label>
        <label class="cls-f">ایمیل<input class="cls-ltr" type="email" name="email" autocomplete="username"></label>
        <div class="cls-row2"><label class="cls-f">رمز (حداقل ۸)<input class="cls-ltr" type="password" name="password" autocomplete="new-password"></label>
          <label class="cls-f">تکرار رمز<input class="cls-ltr" type="password" name="password2" autocomplete="new-password"></label></div>`}
        <div class="cls-err">${esc(error)}</div>
        <button class="cls-btn pri wide">فعال‌سازی</button>
        ${noFaculty ? `<button type="button" class="cls-btn ghost wide" id="cls-out" style="margin-top:6px">خروج از حساب</button>` : ""}`}
      </form>`);
    el.querySelectorAll("[data-tab]").forEach((b) => (b.onclick = () => screenLogin(b.dataset.tab)));
    const out = el.querySelector("#cls-out"); if (out) out.onclick = () => signOut();
    const form = el.querySelector("#cls-form");
    form.onsubmit = async (e) => {
      e.preventDefault();
      const f = Object.fromEntries(new FormData(form)), btn = form.querySelector("button.pri"), err = form.querySelector(".cls-err");
      err.textContent = ""; btn.disabled = true;
      try {
        if (!navigator.onLine) throw new Error("network");
        if (tab === "login") {
          const { error } = await sb.auth.signInWithPassword({ email: (f.email || "").trim(), password: f.password || "" });
          if (error) throw error;
        } else {
          if (!noFaculty && f.password !== f.password2) throw new Error("رمز و تکرارش یکی نیستن.");
          await callFn("activate", { code: f.code, faculty_name: f.faculty, university: f.university, display_name: f.display_name, email: f.email, password: f.password });
          if (!noFaculty) { const { error } = await sb.auth.signInWithPassword({ email: f.email.trim(), password: f.password }); if (error) throw error; }
        }
        await enter();
      } catch (x) { err.textContent = /رمز و تکرار/.test(x.message) ? x.message : errText(x); btn.disabled = false; }
    };
  }

  function screenLock(reason, extra = "") {
    const [title, body] = LOCK[reason] || ["دسترسی ممکن نیست", "دلیل: " + esc(reason)];
    const selfReset = reason === "device_limit";
    const el = card(`<h1>کلاسورت</h1><h2>${title}</h2><p>${body}</p>${extra}
      <div style="display:flex;gap:8px;flex-wrap:wrap"><button class="cls-btn pri" id="cls-retry">دوباره امتحان کن</button>
      ${selfReset ? `<button class="cls-btn" id="cls-selfdev">ریست دستگاه‌های من</button>` : ""}
      ${reason === "offline_start" ? "" : `<button class="cls-btn ghost" id="cls-out">خروج از حساب</button>`}</div>
      <div class="cls-err" id="cls-err"></div>`);
    el.querySelector("#cls-retry").onclick = () => enter();
    const self = el.querySelector("#cls-selfdev");
    if (self) self.onclick = async () => {
      self.disabled = true;
      const err = el.querySelector("#cls-err");
      try { await rpc("reset_my_devices"); await enter(); }
      catch (x) { self.disabled = false; err.textContent = errText(x); }
    };
    const out = el.querySelector("#cls-out"); if (out) out.onclick = () => signOut();
  }
  const screenLoading = () => card(`<h1>کلاسورت</h1><p style="margin:6px 0 0">در حال بررسی دسترسی…</p>`);

  /* ---------- core flow ---------- */
  async function callFn(name, body) {
    const { data, error } = await sb.functions.invoke(name, { body, headers: { "x-device-id": DEVICE } });
    if (error) { let d = null; try { d = await error.context.json(); } catch (e) {} throw new Error(d?.error || error.message); }
    return data;
  }
  const rpc = async (fn, args) => { const { data, error } = await sb.rpc(fn, args); if (error) throw new Error(errText(error)); return data; };

  async function enter() {
    whenBody(screenLoading);
    if (!navigator.onLine) return whenBody(() => screenLock("offline_start"));
    let session = null;
    try { ({ data: { session } } = await sb.auth.getSession()); } catch (e) {}
    if (!session) return whenBody(() => screenLogin());
    try {
      const reg = await sb.rpc("register_device", { p_device_id: DEVICE, p_label: deviceLabel() });
      if (reg.error) throw reg.error;
      if (!reg.data.ok && !["no_membership", "license_inactive"].includes(reg.data.reason) && !WIPE.includes(reg.data.reason))
        return whenBody(() => screenLock(reg.data.reason));
      afterInfo(await getInfo());
    } catch (e) {
      if (/JWT|token|401/i.test(e.message || "")) { await sb.auth.signOut(); return whenBody(() => screenLogin("login", "نشست منقضی شده؛ دوباره وارد شو.")); }
      whenBody(() => screenLock("offline_start", `<p class="cls-err">${esc(errText(e))}</p>`));
    }
  }
  async function getInfo() { const { data, error } = await sb.rpc("session_info"); if (error) throw error; return data; }

  async function afterInfo(i) {
    if (i.ok) {
      const first = !info, prevTenant = info?.tenant.id;
      info = i;
      if (prevTenant && prevTenant !== i.tenant.id) { location.reload(); return; } // support started/ended under us
      whenBody(() => { hideGate(); renderAccount(); renderBars(); });
      startPolling();
      if (first) { resolveReady(i); window.dispatchEvent(new CustomEvent("classort:ready", { detail: i })); }
      window.dispatchEvent(new CustomEvent("classort:info", { detail: i }));
      return;
    }
    if (i.reason === "no_membership") return whenBody(() => screenLogin("activate", "", true));
    await lockApp(i.reason);
  }

  async function lockApp(reason) {
    stopPolling();
    for (const fn of lockHandlers) { try { await fn(reason); } catch (e) {} }
    if (WIPE.includes(reason)) await wipeLocal();
    info = null; removeUI();
    whenBody(() => screenLock(reason));
  }
  function startPolling() { stopPolling(); pollTimer = setInterval(checkNow, C.STATUS_POLL_MS || 120000); }
  function stopPolling() { if (pollTimer) clearInterval(pollTimer); pollTimer = null; }
  async function checkNow() {
    if (!navigator.onLine || !info) return;
    try { const i = await getInfo(); if (!i.ok) return lockApp(i.reason || "no_session"); afterInfo(i); } catch (e) { /* hiccup: retry next poll */ }
  }
  async function signOut() {
    stopPolling();
    for (const fn of lockHandlers) { try { await fn("signed_out"); } catch (e) {} }
    try { if (info?.support?.mode === "operator") await sb.rpc("owner_support_exit"); } catch (e) {}
    try { await sb.auth.signOut(); } catch (e) {}
    await wipeLocal(); info = null; removeUI(); screenLogin();
  }

  /* ---------- account button, menu, banners ---------- */
  function renderAccount() {
    if (!info || !document.body) return;
    const dot = !navigator.onLine ? "off" : sync.s === "error" ? "err" : "";
    if (!acctBtn) {
      acctBtn = document.createElement("button");
      acctBtn.className = "ri cls-ri"; acctBtn.type = "button"; acctBtn.onclick = (e) => { e.stopPropagation(); toggleMenu(acctBtn); };
      const railB = document.querySelector(".rail-b");
      if (railB) railB.prepend(acctBtn);
      else { acctBtn.style.cssText = "position:fixed;bottom:16px;left:16px;z-index:2147482000;width:52px;height:52px;border-radius:16px;border:0;background:var(--canvas);color:#EEF3F8;cursor:pointer"; document.body.appendChild(acctBtn); }
    }
    acctBtn.innerHTML = `${IC_USER}<span class="cls-dot ${dot}"></span><span class="tip">${esc(info.display_name || info.email || "حساب")} · ${ROLE[info.role]}</span>`;
    const pop = document.querySelector(".cls-pop"); if (pop) fillMenu(pop);
  }
  const SYNC_TXT = { saved: "همه‌ی تغییرات ذخیره شده", pending: "تغییرات در صف ذخیره…", saving: "در حال ذخیره…", offline: "آفلاین — بعد از وصل شدن ذخیره می‌شه", readonly: "فقط‌خواندنی — تغییرات ذخیره نمی‌شه", error: "ذخیره نشد" };
  function fillMenu(m) {
    const L = info.license, admin = info.role === "admin" && info.support.mode !== "operator";
    m.innerHTML = `<div class="h"><b>${esc(info.tenant.name)}</b><div class="cls-sub">${esc(info.tenant.university || "")}</div>
        <div class="cls-sub">${esc(info.display_name || "")} · ${ROLE[info.role]}</div><div class="cls-sub">لایسنس تا ${jdate(L.expires_at)}</div></div>
      <div class="sync">● ${SYNC_TXT[sync.s] || ""}${sync.t ? " — " + esc(sync.t) : ""}</div>
      ${admin ? `<button class="i" data-a="users">کاربران دانشکده</button><button class="i" data-a="activity">تاریخچه‌ی فعالیت</button><button class="i" data-a="support">دسترسی پشتیبانی${info.support.granted_until ? " ●" : ""}</button>` : ""}
      <button class="i" data-a="report">گزارش مشکل</button>
      ${info.support.mode === "operator" ? "" : `<button class="i" data-a="pass">تغییر رمز</button><button class="i" data-a="devices">ریست دستگاه‌های دیگر</button>`}
      <button class="i" data-a="out">خروج</button>`;
    m.querySelectorAll("[data-a]").forEach((b) => (b.onclick = () => { m.remove(); ({ users: openUsers, activity: openActivity, support: openSupport, report: openReport, pass: openAccount, devices: resetMyDevices, out: signOut })[b.dataset.a](); }));
  }
  function toggleMenu(anchor) {
    const open = document.querySelector(".cls-pop"); if (open) return open.remove();
    if (!info) return;
    const m = document.createElement("div"); m.className = "cls-pop"; fillMenu(m); document.body.appendChild(m);
    const r = (anchor && anchor.getBoundingClientRect) ? anchor.getBoundingClientRect() : acctBtn.getBoundingClientRect();
    m.style.bottom = Math.max(8, innerHeight - r.bottom) + "px";
    if (anchor !== acctBtn) { m.style.bottom = (innerHeight - r.top + 10) + "px"; m.style.left = Math.max(8, Math.min(innerWidth - 330, r.left)) + "px"; }
    else if (r.left > innerWidth / 2) m.style.right = (innerWidth - r.left + 12) + "px"; else m.style.left = (r.right + 12) + "px";
    setTimeout(() => document.addEventListener("click", function off(e) { if (!m.contains(e.target)) { m.remove(); document.removeEventListener("click", off); } }), 0);
  }
  let bar = null;
  function renderBars() {
    if (!info || !document.body) return;
    let html = "", cls = "";
    if (info.support.mode === "operator") { cls = "op"; html = `حالت پشتیبانی — ${esc(info.tenant.name)} — تا ${jtime(info.support.until)}. ذخیره‌ها روی داده‌ی همین دانشکده اعمال می‌شه. <button class="cls-btn sm" style="background:var(--gold-ink);color:var(--gold)" data-x="exit">خروج از حالت پشتیبانی</button>`; }
    else if (!navigator.onLine) { cls = "warn"; html = "اینترنت قطعه. محاسبه ادامه داره، ولی ذخیره تا وصل شدن انجام نمی‌شه."; }
    else if (info.support.report) { cls = "info"; html = `<b>گزارش پشتیبانی</b> — ${esc(info.support.report.note)} <button class="cls-btn sm" data-x="rpt">دیدم</button>`; }
    else if (info.support.active_now) { cls = "info"; html = "پشتیبانی کلاسورت الان برای بررسی مشکل در فضای کاری دانشکده‌ست."; }
    else if (info.role === "viewer") { cls = "warn"; html = "دسترسی فقط‌خواندنی: می‌تونی ببینی و چاپ کنی، ولی تغییرات ذخیره نمی‌شه."; }
    if (!html) { if (bar) { bar.remove(); bar = null; } return; }
    if (!bar) { bar = document.createElement("div"); document.body.appendChild(bar); }
    bar.className = "cls-bar " + cls; bar.innerHTML = html;
    const x = bar.querySelector("[data-x=exit]");
    if (x) x.onclick = () => exitSupport();
    const rp = bar.querySelector("[data-x=rpt]");
    if (rp) rp.onclick = async () => { rp.disabled = true; try { await rpc("dismiss_support_report", { p_id: info.support.report.id }); } catch (e) {} checkNow(); };
  }
  function exitSupport() {
    const w = modal("خروج از حالت پشتیبانی", `<p style="margin:0 0 12px;color:var(--ink2)">اگر بخواهی یک گزارش کوتاه برای ادمین دانشکده بگذار؛ بعد از خروج، بالای برنامه‌ی او نمایش داده می‌شود.</p>
      <label class="cls-f">گزارش پشتیبانی<textarea name="note" rows="3" maxlength="2000" placeholder="مثلاً: پشتیبانی انجام شد، لطفاً تماس بگیرید."></textarea></label>
      <div class="cls-err"></div><button class="cls-btn pri">خروج و ثبت گزارش</button>`);
    const b = w.querySelector("button.pri"), err = w.querySelector(".cls-err"), ta = w.querySelector("textarea");
    b.onclick = async () => {
      b.disabled = true;
      try { await rpc("owner_support_exit", { p_note: (ta.value || "").trim() || null }); location.reload(); }
      catch (e) { b.disabled = false; err.textContent = errText(e); }
    };
  }
  function removeUI() { if (acctBtn) acctBtn.remove(); acctBtn = null; if (bar) bar.remove(); bar = null; document.querySelectorAll(".cls-pop,.cls-modal").forEach((x) => x.remove()); }
  window.addEventListener("online", () => { renderAccount(); renderBars(); checkNow(); });
  window.addEventListener("offline", () => { renderAccount(); renderBars(); });
  document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") checkNow(); });

  function modal(title, body) {
    document.querySelectorAll(".cls-pop,.cls-modal").forEach((x) => x.remove());
    const w = document.createElement("div"); w.className = "cls-modal";
    w.innerHTML = `<div class="box"><div class="mh"><h3>${title}</h3><button class="x" type="button">×</button></div><div class="mb">${body}</div></div>`;
    w.querySelector(".x").onclick = () => w.remove();
    w.addEventListener("click", (e) => { if (e.target === w) w.remove(); });
    document.body.appendChild(w); return w;
  }

  async function resetMyDevices() {
    const w = modal("ریست دستگاه‌های دیگر", `<p style="margin:0 0 12px;color:var(--ink2)">همه‌ی دستگاه‌های دیگر این حساب از فهرست خارج می‌شن و فقط همین دستگاه فعال می‌مونه؛ بعداً روی دستگاه‌های دیگه یک بار دوباره وارد شو. اگر به سقف دستگاه خورده‌ای، همین کار یک جای خالی درست می‌کنه.</p>
      <p class="cls-sub" style="margin:0 0 12px">این کار هر ۷ روز فقط یک بار ممکنه و در تاریخچه‌ی دانشکده ثبت می‌شه. اگه زودتر لازم شد، ادمین دانشکده می‌تونه از «کاربران دانشکده» برات ریست کنه.</p>
      <div class="cls-err"></div><button class="cls-btn pri">ریست کن</button>`);
    const b = w.querySelector("button.pri"), err = w.querySelector(".cls-err");
    b.onclick = async () => {
      b.disabled = true; err.textContent = "";
      try {
        const r = await rpc("reset_my_devices");
        w.remove(); notify(r && r.removed ? `انجام شد — ${faNum(r.removed)} دستگاه آزاد شد` : "انجام شد");
      } catch (x) { b.disabled = false; err.textContent = errText(x); }
    };
  }

  function openAccount() {
    const w = modal("تغییر رمز", `<form><label class="cls-f">رمز جدید (حداقل ۸)<input class="cls-ltr" type="password" name="p1" autocomplete="new-password"></label>
      <label class="cls-f">تکرار<input class="cls-ltr" type="password" name="p2" autocomplete="new-password"></label><div class="cls-err"></div>
      <button class="cls-btn pri">ذخیره</button></form>`);
    w.querySelector("form").onsubmit = async (e) => {
      e.preventDefault(); const f = Object.fromEntries(new FormData(e.target)), err = w.querySelector(".cls-err");
      if ((f.p1 || "").length < 8) return (err.textContent = T.weak_password);
      if (f.p1 !== f.p2) return (err.textContent = "رمز و تکرارش یکی نیستن.");
      const { error } = await sb.auth.updateUser({ password: f.p1 });
      if (error) return (err.textContent = errText(error));
      w.remove(); notify("رمز عوض شد");
    };
  }

  async function openUsers() {
    let list; try { list = await rpc("list_members"); } catch (e) { return notify(e.message); }
    const L = info.license;
    const w = modal(`کاربران ${esc(info.tenant.name)}`, `
      <p class="cls-sub" style="margin:0 0 12px">${faNum(list.length)} از ${faNum(L.max_users)} کاربر · هر کاربر حداکثر ${faNum(L.max_devices_per_user)} دستگاه</p>
      <div class="cls-list">${list.map((u) => `<div class="cls-u" data-id="${u.user_id}">
        <div class="nm"><b>${esc(u.display_name || "—")}${u.is_me ? ` <span class="cls-sub">(خودت)</span>` : ""}</b><div class="cls-sub cls-ltr">${esc(u.email)}</div>
          <div class="cls-sub">${faNum(u.devices)} دستگاه${u.disabled ? ` · <b style="color:var(--err)">غیرفعال</b>` : ""}</div></div>
        ${u.is_me ? `<span class="cls-sub">${ROLE[u.role]}</span>` : `<select data-role>${Object.keys(ROLE).map((r) => `<option value="${r}" ${r === u.role ? "selected" : ""}>${ROLE[r]}</option>`).join("")}</select>
        <div class="acts"><button class="cls-btn sm" data-a="toggle">${u.disabled ? "فعال کن" : "غیرفعال"}</button><button class="cls-btn sm" data-a="dev">ریست دستگاه</button>
        <button class="cls-btn sm" data-a="pw">رمز جدید</button><button class="cls-btn sm danger" data-a="rm">حذف</button></div>`}</div>`).join("")}</div>
      ${list.length < L.max_users ? `<form id="cls-add" class="cls-box"><b>کاربر جدید</b>
        <div class="cls-row2" style="margin-top:8px"><label class="cls-f">اسم<input name="display_name" maxlength="80"></label>
          <label class="cls-f">نقش<select name="role"><option value="editor">ویرایشگر</option><option value="viewer">فقط‌خواندنی</option><option value="admin">ادمین دانشکده</option></select></label></div>
        <div class="cls-row2"><label class="cls-f">ایمیل<input class="cls-ltr" type="email" name="email"></label><label class="cls-f">رمز اولیه (حداقل ۸)<input class="cls-ltr" name="password" autocomplete="off"></label></div>
        <p class="cls-sub" style="margin:0 0 8px">ایمیل و رمز اولیه رو به همکارت بده؛ بعد از ورود از «تغییر رمز» عوضش کنه.</p><button class="cls-btn pri">افزودن</button></form>`
        : `<p class="cls-sub">به سقف کاربر لایسنس رسیدی. برای افزایش با کلاسورت تماس بگیر.</p>`}
      <div class="cls-err"></div>`);
    const err = w.querySelector(".cls-err");
    const run = async (fn) => { err.textContent = ""; try { await fn(); w.remove(); openUsers(); } catch (e) { err.textContent = errText(e); } };
    w.querySelectorAll(".cls-u[data-id]").forEach((row) => {
      const id = row.dataset.id, u = list.find((x) => x.user_id === id), sel = row.querySelector("[data-role]");
      if (sel) sel.onchange = () => run(() => rpc("set_member", { p_user: id, p_role: sel.value, p_disabled: null }));
      row.querySelectorAll("[data-a]").forEach((b) => (b.onclick = () => {
        const a = b.dataset.a;
        if (a === "toggle") return run(() => rpc("set_member", { p_user: id, p_role: null, p_disabled: !u.disabled }));
        if (a === "dev") return run(() => rpc("reset_devices", { p_user: id }));
        if (a === "pw") { const p = prompt("رمز جدید (حداقل ۸ کاراکتر):"); if (p) run(() => callFn("members", { action: "set_password", user_id: id, password: p })); return; }
        if (a === "rm" && confirm(`حساب «${u.display_name || u.email}» برای همیشه حذف بشه؟`)) run(() => callFn("members", { action: "remove", user_id: id }));
      }));
    });
    const add = w.querySelector("#cls-add");
    if (add) add.onsubmit = (e) => { e.preventDefault(); const f = Object.fromEntries(new FormData(add)); run(() => callFn("members", { action: "add", ...f })); };
  }

  async function openActivity() {
    let rows; try { rows = await rpc("list_activity", { p_limit: 200 }); } catch (e) { return notify(e.message); }
    modal("تاریخچه‌ی فعالیت", rows.length ? `<div class="cls-log">${rows.map((r) => `<div class="r"><div class="t">${jtime(r.at)}</div>
      <div><span class="${r.detail?.support || /^support/.test(r.action) ? "s" : ""}">${ACT[r.action] || esc(r.action)}</span> · ${esc(r.who)}${r.detail?.note ? `<div class="t">«${esc(r.detail.note)}»</div>` : ""}</div></div>`).join("")}</div>`
      : `<p>هنوز فعالیتی ثبت نشده.</p>`);
  }

  async function openSupport() {
    const g = info.support;
    let snaps = [];
    try { snaps = (await rpc("list_versions_meta")).filter((v) => /^قبل از ویرایش پشتیبانی/.test(v.title)); } catch (e) {}
    const w = modal("دسترسی پشتیبانی", `
      <p style="margin:0 0 12px;color:var(--ink2)">اگه به مشکلی خوردی، می‌تونی به پشتیبانی کلاسورت اجازه بدی تا ۲۴ ساعت وارد فضای کاری دانشکده بشه، مشکل رو ببینه و درستش کنه.
      همه‌ی کاربرها ورود پشتیبانی رو می‌بینن، همه‌ی کارهاش توی تاریخچه ثبت می‌شه، و قبل از اولین تغییرش یه نسخه‌ی پشتیبان خودکار ساخته می‌شه.</p>
      ${g.granted_until ? `<div class="cls-box"><b class="cls-ok">اجازه فعاله تا ${jtime(g.granted_until)}</b>${g.note ? `<div class="cls-sub">«${esc(g.note)}»</div>` : ""}
        ${g.active_now ? `<div style="margin-top:6px">پشتیبانی الان داخل فضای کاریه.</div>` : ""}
        <div style="margin-top:10px"><button class="cls-btn danger" id="cls-rev">لغو همین الان</button></div></div>` : `
      <form id="cls-grant"><label class="cls-f">مشکل چیه؟ (یه خط کافیه)<textarea name="note" rows="3" maxlength="1000" placeholder="مثلاً: برنامه‌ی ترم ۵ دو کلاس رو هم‌زمان توی آتلیه‌ی ۲ گذاشته"></textarea></label>
        <button class="cls-btn pri">اجازه برای ۲۴ ساعت</button></form>`}
      ${snaps.length ? `<div class="cls-box" style="margin-top:12px"><b>نسخه‌های پشتیبان قبل از ویرایش پشتیبانی</b>${snaps.map((v) => `
        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;margin-top:8px"><span class="cls-sub">${jtime(v.created_at)}</span>
        <button class="cls-btn sm" data-restore="${v.id}">برگرد به این نسخه</button></div>`).join("")}</div>` : ""}
      <div class="cls-err"></div>`);
    const err = w.querySelector(".cls-err");
    const f = w.querySelector("#cls-grant");
    if (f) f.onsubmit = async (e) => { e.preventDefault(); try { await rpc("support_grant", { p_note: new FormData(f).get("note"), p_hours: 24 }); w.remove(); await checkNow(); notify("اجازه‌ی پشتیبانی ثبت شد"); } catch (x) { err.textContent = x.message; } };
    const r = w.querySelector("#cls-rev");
    if (r) r.onclick = async () => { try { await rpc("support_revoke"); w.remove(); await checkNow(); notify("دسترسی پشتیبانی بسته شد"); } catch (x) { err.textContent = x.message; } };
    w.querySelectorAll("[data-restore]").forEach((b) => (b.onclick = async () => {
      if (!confirm("داده‌ی فعلی دانشکده با این نسخه‌ی پشتیبان جایگزین بشه؟")) return;
      try { await rpc("restore_version", { p_id: b.dataset.restore }); w.remove(); location.reload(); } catch (x) { err.textContent = x.message; }
    }));
  }

  function openReport() {
    const w = modal("گزارش مشکل", `<form>
      <label class="cls-f">چی شد؟ چه کاری می‌کردی و چه انتظاری داشتی؟<textarea name="t" rows="5" maxlength="4000"></textarea></label>
      <p class="cls-sub" style="margin:0 0 10px">همراه گزارش این‌ها هم فرستاده می‌شه: نسخه‌ی برنامه، مرورگر، صفحه‌ی باز، تعداد کلاس‌ها/استادها/ورودی‌ها و آخرین خطاها. داده‌ی برنامه فرستاده نمی‌شه.</p>
      <div class="cls-err"></div><button class="cls-btn pri">فرستادن</button></form>`);
    w.querySelector("form").onsubmit = async (e) => {
      e.preventDefault(); const t = new FormData(e.target).get("t"), err = w.querySelector(".cls-err");
      try { await rpc("report_problem", { p_text: t, p_context: techContext() }); w.remove(); notify("گزارش فرستاده شد. ممنون!"); } catch (x) { err.textContent = x.message; }
    };
  }
  function notify(t) { if (typeof window.toast === "function") { try { window.toast(t); return; } catch (e) {} } const n = document.createElement("div"); n.className = "cls-bar info"; n.style.top = "auto"; n.style.bottom = "0"; n.style.borderRadius = "16px 16px 0 0"; n.textContent = t; document.body.appendChild(n); setTimeout(() => n.remove(), 2600); }

  /* ---------- error reporting ---------- */
  const recentErrors = []; let sentErrors = 0;
  function techContext() {
    let extra = {}; try { extra = (window.Classort.contextProvider && window.Classort.contextProvider()) || {}; } catch (e) {}
    return { ua: navigator.userAgent, screen: innerWidth + "x" + innerHeight, online: navigator.onLine, role: info?.role, errors: recentErrors.slice(-5), ...extra };
  }
  function reportError(message, stack, ctx) {
    const m = String(message || "").slice(0, 1000);
    if (!m || /ResizeObserver loop|Script error\.?$/.test(m)) return;
    recentErrors.push({ m: m.slice(0, 200), at: new Date().toISOString() }); if (recentErrors.length > 20) recentErrors.shift();
    if (!info || sentErrors >= 25) return; sentErrors++;
    let ver = ""; try { ver = (window.Classort.contextProvider && window.Classort.contextProvider().build) || ""; } catch (e) {}
    sb.rpc("report_error", { p_message: m, p_stack: String(stack || "").slice(0, 6000), p_version: ver, p_ua: navigator.userAgent.slice(0, 300), p_context: ctx || null }).then(() => {}, () => {});
  }
  window.addEventListener("error", (e) => reportError(e.message, e.error && e.error.stack, { src: e.filename, line: e.lineno }));
  window.addEventListener("unhandledrejection", (e) => { const r = e.reason; reportError(r && r.message || String(r), r && r.stack, { kind: "promise" }); });

  /* ---------- data API ---------- */
  async function load() {
    const { data, error } = await sb.rpc("load_workspace");
    if (error) throw new Error(errText(error));
    rev = data.rev; return data;
  }
  async function save(data, opts = {}) {
    if (!info) return { ok: false, reason: "locked" };
    if (!navigator.onLine) return { ok: false, reason: "offline" };
    if (!(info.role === "admin" || info.role === "editor")) return { ok: false, reason: "readonly" };
    try {
      if (opts.force) { const cur = await sb.rpc("load_workspace"); if (!cur.error) rev = cur.data.rev; }
      const { data: r, error } = await sb.rpc("save_workspace", { p_data: data, p_expected_rev: rev, p_tenant: info.tenant.id });
      if (error) throw error;
      if (r.ok) rev = r.rev;
      if (r.reason === "context_changed") { notify(T.context_changed); setTimeout(() => location.reload(), 1200); }
      return r;
    } catch (e) { checkNow(); return { ok: false, reason: /forbidden/.test(e.message) ? "forbidden" : "network", message: errText(e) }; }
  }
  async function saveVersion(title, kind, data) {
    if (!navigator.onLine) return { ok: false, reason: "offline" };
    const { data: id, error } = await sb.rpc("save_version", { p_title: title, p_kind: kind, p_data: data, p_tenant: info.tenant.id });
    if (error) { checkNow(); return { ok: false, reason: "error", message: errText(error) }; }
    return { ok: true, id };
  }

  window.Classort = {
    ready,
    get info() { return info; },
    get canWrite() { return !!info && (info.role === "admin" || info.role === "editor"); },
    get isAdmin() { return !!info && info.role === "admin"; },
    get online() { return navigator.onLine; },
    get rev() { return rev; },
    load, save, saveVersion,
    listVersions: () => rpc("list_versions_meta"),
    restoreVersion: (id) => rpc("restore_version", { p_id: id }),
    reportError, onLock: (fn) => lockHandlers.push(fn),
    setSync(s, t) { sync = { s, t: t || "" }; renderAccount(); },
    contextProvider: null,
    openUsers, openReport, openSupport, signOut, checkNow, openMenu: (anchor) => toggleMenu(anchor),
  };

  sb.auth.onAuthStateChange((ev) => { if (ev === "SIGNED_OUT" && info) { info = null; removeUI(); whenBody(() => screenLogin()); } });
  if ("serviceWorker" in navigator && location.protocol === "https:") navigator.serviceWorker.register("sw.js").catch(() => {});
  enter();
})();
