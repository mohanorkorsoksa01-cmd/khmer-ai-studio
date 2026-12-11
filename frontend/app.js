/**
 * Khmer AI Studio v15.0 PRO MAX — 10-in-1 Executive Controller
 */
const TAB_TITLES = {
  slides: "បង្កើតស្លាយបង្រៀន & បទបង្ហាញ AI (៩៦ គំរូ Slidesgo / Canva / SlideShare)",
  animations: "ឃ្លាំងរូបភាពមនុស្សមានចលនាពិត & Editorial (1,321+ ម៉ូត • 1-Click Download)",
  pdf2docx: "បំលែង PDF ភាសាខ្មែរ → Word (.docx)",
  pdfen2docx: "បំលែង PDF អង់គ្លេស → Word ភាសាខ្មែរ (.docx)",
  pdf2pptx: "បំលែង PDF អង់គ្លេស → PowerPoint ខ្មែរ (.pptx)",
  cv: "បង្កើត CV & Cover Letter ស្តង់ដារ Canva / Novoresume (៥៤ គំរូ)",
  email: "សរសេរ E-mail ការទូត-ផ្លូវការ & បកប្រែ E-mail",
  proofread: "កែអក្ខរាវិរុទ្ធ & សម្រួលខ្លឹមសារ (ខ្មែរ/អង់គ្លេស)",
  summarize: "សង្ខេបរបាយការណ៍ ច្បាប់ & សៀវភៅ (គ្មានដែនកំណត់)",
  exam: "ចេញវិញ្ញាសាប្រឡង ៣ ផ្នែក (កម្រិតវិភាគស៊ីជម្រៅស្តង់ដារខ្ពស់)",
};

const state = {
  activeTab: "slides",
  selectedTheme: "khmer_audit_exec",
  themeFilter: "all",
  themes: [],
  cvTemplates: [],
  selectedCvTemplate: "canva_navy_sidebar",
  cvFilter: "all",
  animAssets: [],
  animCategory: "featured",
  animSearch: "",
  animColor: "#0d7a86",
  animLimit: 60,
  pendingPreviewKind: "",
  pendingPreviewId: "",
  previewSlides: [],
  currentSlideIdx: 0,
  timerInterval: null,
  authToken: localStorage.getItem("khmer_ai_token") || "",
  aiConfig: JSON.parse(localStorage.getItem("khmer_ai_config") || '{"provider":"free_auto","api_key":"","model":""}'),
};

const $ = (id) => document.getElementById(id);

async function safeJson(resp) {
  const txt = await resp.text();
  try {
    return JSON.parse(txt);
  } catch {
    return { detail: txt.slice(0, 240) || `HTTP ${resp.status}` };
  }
}

function authHeaders(extra = {}) {
  const h = { ...extra };
  if (state.authToken) h["X-Auth-Token"] = state.authToken;
  return h;
}

async function apiFetch(url, options = {}) {
  const opts = {
    ...options,
    headers: authHeaders(options.headers || {}),
    credentials: "same-origin",
  };
  const resp = await fetch(url, opts);
  if (resp.status === 401) {
    showLoginScreen();
    throw new Error("សម័យប្រើប្រាស់បានផុតកំណត់ សូមបញ្ចូលពាក្យសម្ងាត់ម្តងទៀត!");
  }
  return resp;
}

async function init() {
  bindLogin();
  bindNavigation();
  bindDropzones();
  bindForms();
  bindSettings();
  bindTelegramBot();
  bindHistory();
  bindSlideControls();
  bindTemplatePreviewModal();
  bindAnimationLibrary();

  try {
    const r = await fetch("/api/auth/status", { headers: authHeaders(), credentials: "same-origin" });
    const data = await safeJson(r);
    if (data.authenticated) {
      enterApp();
    } else {
      showLoginScreen();
    }
  } catch {
    showLoginScreen();
  }
}

function showLoginScreen() {
  $("login-screen").classList.remove("hidden");
  $("app-shell").classList.add("hidden");
  $("login-password").focus();
}

function enterApp() {
  $("login-screen").classList.add("hidden");
  $("app-shell").classList.remove("hidden");
  loadThemesAndTemplates();
  refreshStatusPill();
}

function bindLogin() {
  $("btn-toggle-pw").addEventListener("click", () => {
    const inp = $("login-password");
    const isPw = inp.type === "password";
    inp.type = isPw ? "text" : "password";
    $("btn-toggle-pw").textContent = isPw ? "លាក់" : "បង្ហាញ";
  });

  $("form-login").addEventListener("submit", async (e) => {
    e.preventDefault();
    const errEl = $("login-error");
    errEl.classList.add("hidden");
    const pw = $("login-password").value;
    try {
      const resp = await fetch("/api/auth/login", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        credentials: "same-origin",
        body: JSON.stringify({ password: pw }),
      });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "ពាក្យសម្ងាត់មិនត្រឹមត្រូវ!");
      state.authToken = data.token || "";
      localStorage.setItem("khmer_ai_token", state.authToken);
      $("login-password").value = "";
      enterApp();
    } catch (err) {
      errEl.textContent = err.message;
      errEl.classList.remove("hidden");
    }
  });

  $("btn-logout").addEventListener("click", async () => {
    await fetch("/api/auth/logout", { method: "POST", credentials: "same-origin" });
    state.authToken = "";
    localStorage.removeItem("khmer_ai_token");
    showLoginScreen();
  });
}

function closeMobileSidebar() {
  $("sidebar").classList.remove("open");
  $("sidebar-backdrop").classList.remove("open");
}

function bindNavigation() {
  $("btn-mobile-menu").addEventListener("click", () => {
    $("sidebar").classList.toggle("open");
    $("sidebar-backdrop").classList.toggle("open");
  });
  $("sidebar-backdrop").addEventListener("click", closeMobileSidebar);

  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".nav-item").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      const tab = btn.dataset.tab;
      state.activeTab = tab;
      $("topbar-title").textContent = TAB_TITLES[tab] || "Khmer AI Studio";
      closeMobileSidebar();

      document.querySelectorAll(".tab-content").forEach((c) => c.classList.remove("active"));
      if (tab === "slides") {
        $("panel-slides").classList.add("active");
      } else {
        const panel = $(`panel-${tab}`);
        if (panel) panel.classList.add("active");
      }
      if (tab === "animations") {
        loadAnimationLibrary();
      }
    });
  });

  const btnOpenAnim = $("btn-open-anim-library");
  if (btnOpenAnim) {
    btnOpenAnim.addEventListener("click", () => {
      const navAnim = document.querySelector('.nav-item[data-tab="animations"]');
      if (navAnim) navAnim.click();
    });
  }

  function setEmailMode(mode) {
    document.querySelectorAll(".subtab-btn").forEach((b) => {
      b.classList.toggle("active", b.dataset.emmode === mode);
    });
    $("form-email-compose").classList.toggle("hidden", mode !== "compose");
    $("form-email-translate").classList.toggle("hidden", mode !== "translate");
    $("quick-incoming-banner").classList.toggle("hidden", mode === "translate");
  }

  // Email submode switch
  document.querySelectorAll(".subtab-btn").forEach((btn) => {
    btn.addEventListener("click", () => setEmailMode(btn.dataset.emmode));
  });
  $("btn-jump-incoming-email").addEventListener("click", () => {
    setEmailMode("translate");
    $("em-incoming").focus();
  });

  document.querySelectorAll(".fpill:not(.cv-fpill):not(.anim-fpill)").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".fpill:not(.cv-fpill):not(.anim-fpill)").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.themeFilter = btn.dataset.filter;
      renderThemeGrid();
    });
  });

  document.querySelectorAll(".cv-fpill").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".cv-fpill").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.cvFilter = btn.dataset.cvfilter;
      renderCvThemeGrid();
    });
  });
}

function setupDropzone(zoneId, inputId, labelId, clearBtnId = "", defaultText = "") {
  const zone = $(zoneId);
  const input = $(inputId);
  const label = $(labelId);
  const clearBtn = clearBtnId ? $(clearBtnId) : null;
  const origLabel = defaultText || (label ? label.textContent : "");
  const syncClear = (hasFile) => {
    if (clearBtn) clearBtn.classList.toggle("hidden", !hasFile);
  };
  zone.addEventListener("click", () => input.click());
  input.addEventListener("change", () => {
    if (input.files && input.files[0]) {
      const f = input.files[0];
      label.textContent = `បានជ្រើសរើស៖ ${f.name} (${(f.size / 1024).toFixed(1)} KB)`;
      syncClear(true);
    } else {
      syncClear(false);
    }
  });
  if (clearBtn) {
    clearBtn.addEventListener("click", () => {
      input.value = "";
      label.textContent = origLabel;
      syncClear(false);
    });
  }
  zone.addEventListener("dragover", (e) => { e.preventDefault(); zone.classList.add("dragover"); });
  zone.addEventListener("dragleave", () => zone.classList.remove("dragover"));
  zone.addEventListener("drop", (e) => {
    e.preventDefault();
    zone.classList.remove("dragover");
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      input.files = e.dataTransfer.files;
      const f = e.dataTransfer.files[0];
      label.textContent = `បានជ្រើសរើស៖ ${f.name} (${(f.size / 1024).toFixed(1)} KB)`;
      syncClear(true);
    }
  });
}

function bindDropzones() {
  setupDropzone("drop-slide-file", "slide-file", "slide-file-label");
  setupDropzone("drop-pdf2docx", "pdf2docx-file", "pdf2docx-label", "btn-clear-pdf2docx");
  setupDropzone("drop-pdfen2docx", "pdfen2docx-file", "pdfen2docx-label", "btn-clear-pdfen2docx");
  setupDropzone("drop-pdf2pptx", "pdf2pptx-file", "pdf2pptx-label", "btn-clear-pdf2pptx");
  setupDropzone("drop-pr-file", "pr-file", "pr-file-label");
  setupDropzone("drop-sum-file", "sum-file", "sum-file-label");
  setupDropzone("drop-ex-file", "ex-file", "ex-file-label");

  // Compact CV photo chip (filename only — NO oversized image preview!)
  $("btn-pick-cv-photo").addEventListener("click", () => $("cv-photo").click());
  $("cv-photo").addEventListener("change", () => {
    const f = $("cv-photo").files[0];
    if (!f) return;
    $("cv-photo-filename").textContent = `${f.name} (${(f.size / 1024).toFixed(0)} KB)`;
    $("cv-photo-chip").classList.remove("hidden");
  });
  $("btn-clear-cv-photo").addEventListener("click", () => {
    $("cv-photo").value = "";
    $("cv-photo-chip").classList.add("hidden");
  });

  // Custom .pptx template upload/delete
  $("btn-upload-tpl").addEventListener("click", () => $("tpl-file-input").click());
  $("tpl-file-input").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const fd = new FormData();
    fd.append("file", file);
    try {
      const resp = await apiFetch("/api/templates/upload", { method: "POST", body: fd });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "បញ្ចូលគំរូមិនបានជោគជ័យ");
      renderCustomTemplates(data.templates, data.id);
      alert("បានបញ្ចូលគំរូស្លាយ .pptx រួចរាល់!");
    } catch (err) {
      alert(err.message);
    }
  });

  $("custom-template-select").addEventListener("change", () => {
    $("btn-del-tpl").classList.toggle("hidden", !$("custom-template-select").value);
  });

  $("btn-del-tpl").addEventListener("click", async () => {
    const id = $("custom-template-select").value;
    if (!id || !confirm("តើបងពិតជាចង់លុបគំរូស្លាយនេះមែនទេ?")) return;
    const resp = await apiFetch(`/api/templates/${encodeURIComponent(id)}`, { method: "DELETE" });
    if (resp.ok) {
      const data = await safeJson(resp);
      renderCustomTemplates(data.templates, "");
    }
  });
}

async function loadThemesAndTemplates() {
  try {
    const resp = await apiFetch("/api/themes");
    const data = await safeJson(resp);
    state.themes = data.themes || [];
    state.cvTemplates = data.cv_templates || [];
    renderThemeGrid();
    renderCvThemeGrid();
    renderCustomTemplates(data.custom_templates || []);
  } catch (err) {
    console.error("Failed loading themes:", err);
  }
}

function _photoShapeSvg(cx, cy, r, shape, ringCol, fillBg) {
  if (shape === "rounded_rect") {
    const x = cx - r * 0.85, y = cy - r * 1.05, w = r * 1.7, h = r * 2.1;
    return `
      <rect x="${x}" y="${y}" width="${w}" height="${h}" rx="4" fill="#ffffff" stroke="${ringCol}" stroke-width="2"/>
      <circle cx="${cx}" cy="${cy - r * 0.25}" r="${r * 0.34}" fill="${ringCol}" opacity="0.72"/>
      <path d="M${cx - r * 0.56} ${y + h - 2} C${cx - r * 0.45} ${cy + r * 0.15}, ${cx + r * 0.45} ${cy + r * 0.15}, ${cx + r * 0.56} ${y + h - 2}Z" fill="${ringCol}" opacity="0.55"/>
    `;
  }
  return `
    <circle cx="${cx}" cy="${cy}" r="${r}" fill="#ffffff" stroke="${ringCol}" stroke-width="2.2"/>
    <circle cx="${cx}" cy="${cy - r * 0.2}" r="${r * 0.32}" fill="${ringCol}" opacity="0.75"/>
    <path d="M${cx - r * 0.55} ${cy + r * 0.72} C${cx - r * 0.42} ${cy + r * 0.14}, ${cx + r * 0.42} ${cy + r * 0.14}, ${cx + r * 0.55} ${cy + r * 0.72}Z" fill="${ringCol}" opacity="0.58"/>
  `;
}

function buildCvPreviewSvg(t) {
  const p = t.primary || "#0f2342";
  const s = t.secondary || "#ca8a04";
  const bg = t.bg || "#f1f5f9";
  const soft = t.accent_soft || "#f8fafc";
  const darkSb = (t.sidebar_text || "#0f172a").toLowerCase().startsWith("#f");
  const sbLine = darkSb ? "#cbd5e1" : "#475569";
  const sbHdr = darkSb ? s : p;
  const lay = t.layout || "sidebar_left";

  if (lay === "sidebar_left" || lay === "sidebar_right") {
    const sbX = lay === "sidebar_left" ? 0 : 120;
    const mnX = lay === "sidebar_left" ? 68 : 10;
    return `<svg viewBox="0 0 180 245" xmlns="http://www.w3.org/2000/svg">
      <rect width="180" height="245" fill="#ffffff"/>
      <rect x="${sbX}" y="0" width="60" height="245" fill="${bg}"/>
      ${_photoShapeSvg(sbX + 30, 32, 17, t.photo_shape, s, bg)}
      <rect x="${sbX + 8}" y="58" width="26" height="4" rx="1.5" fill="${sbHdr}"/>
      <rect x="${sbX + 8}" y="65" width="44" height="2" rx="1" fill="${s}"/>
      <rect x="${sbX + 8}" y="71" width="38" height="3" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="${sbX + 8}" y="78" width="42" height="3" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="${sbX + 8}" y="85" width="34" height="3" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="${sbX + 8}" y="99" width="24" height="4" rx="1.5" fill="${sbHdr}"/>
      <rect x="${sbX + 8}" y="108" width="44" height="4" rx="2" fill="${sbLine}" opacity="0.25"/>
      <rect x="${sbX + 8}" y="108" width="38" height="4" rx="2" fill="${s}"/>
      <rect x="${sbX + 8}" y="117" width="44" height="4" rx="2" fill="${sbLine}" opacity="0.25"/>
      <rect x="${sbX + 8}" y="117" width="33" height="4" rx="2" fill="${s}"/>
      <rect x="${sbX + 8}" y="126" width="44" height="4" rx="2" fill="${sbLine}" opacity="0.25"/>
      <rect x="${sbX + 8}" y="126" width="29" height="4" rx="2" fill="${s}"/>
      <rect x="${sbX + 8}" y="142" width="28" height="4" rx="1.5" fill="${sbHdr}"/>
      <rect x="${sbX + 8}" y="150" width="38" height="3" rx="1" fill="${sbLine}" opacity="0.65"/>
      <rect x="${sbX + 8}" y="157" width="32" height="3" rx="1" fill="${sbLine}" opacity="0.65"/>
      <rect x="${mnX}" y="14" width="84" height="9" rx="2" fill="${p}"/>
      <rect x="${mnX}" y="27" width="56" height="4.5" rx="1.5" fill="${s}"/>
      <rect x="${mnX}" y="35" width="102" height="2" fill="${p}"/>
      <rect x="${mnX}" y="44" width="54" height="4.5" rx="1" fill="${p}"/>
      <rect x="${mnX}" y="51" width="102" height="1.5" fill="${s}"/>
      <rect x="${mnX}" y="56" width="100" height="3" rx="1" fill="#475569"/>
      <rect x="${mnX}" y="62" width="94" height="3" rx="1" fill="#475569"/>
      <rect x="${mnX}" y="68" width="82" height="3" rx="1" fill="#475569"/>
      <rect x="${mnX}" y="82" width="52" height="4.5" rx="1" fill="${p}"/>
      <rect x="${mnX}" y="89" width="102" height="1.5" fill="${s}"/>
      <rect x="${mnX}" y="95" width="66" height="4" rx="1" fill="${p}" opacity="0.88"/>
      <rect x="${mnX}" y="102" width="98" height="3" rx="1" fill="#64748b"/>
      <rect x="${mnX}" y="108" width="90" height="3" rx="1" fill="#64748b"/>
      <rect x="${mnX}" y="118" width="60" height="4" rx="1" fill="${p}" opacity="0.88"/>
      <rect x="${mnX}" y="125" width="96" height="3" rx="1" fill="#64748b"/>
      <rect x="${mnX}" y="131" width="85" height="3" rx="1" fill="#64748b"/>
      <rect x="${mnX}" y="146" width="44" height="4.5" rx="1" fill="${p}"/>
      <rect x="${mnX}" y="153" width="102" height="1.5" fill="${s}"/>
      <rect x="${mnX}" y="159" width="76" height="3.5" rx="1" fill="#334155"/>
      <rect x="${mnX}" y="166" width="64" height="3" rx="1" fill="#64748b"/>
    </svg>`;
  }

  if (lay === "banner_2col" || lay === "dual_accent_banner") {
    const rightHdrFill = lay === "dual_accent_banner" ? s : p;
    return `<svg viewBox="0 0 180 245" xmlns="http://www.w3.org/2000/svg">
      <rect width="180" height="245" fill="#ffffff"/>
      <rect x="0" y="0" width="132" height="46" fill="${p}"/>
      <rect x="132" y="0" width="48" height="46" fill="${rightHdrFill}"/>
      <rect x="10" y="10" width="78" height="8" rx="2" fill="#ffffff"/>
      <rect x="10" y="22" width="52" height="4" rx="1.5" fill="#e2e8f0"/>
      <rect x="10" y="30" width="96" height="3" rx="1" fill="#cbd5e1" opacity="0.85"/>
      ${_photoShapeSvg(156, 23, 15, t.photo_shape, lay === "dual_accent_banner" ? "#ffffff" : s, rightHdrFill)}
      <rect x="0" y="50" width="58" height="195" fill="${bg}"/>
      <rect x="8" y="60" width="30" height="4" rx="1" fill="${p}"/>
      <rect x="8" y="67" width="42" height="3" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="8" y="74" width="38" height="3" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="8" y="88" width="28" height="4" rx="1" fill="${p}"/>
      <rect x="8" y="96" width="42" height="4" rx="2" fill="#cbd5e1"/>
      <rect x="8" y="96" width="36" height="4" rx="2" fill="${s}"/>
      <rect x="8" y="104" width="42" height="4" rx="2" fill="#cbd5e1"/>
      <rect x="8" y="104" width="30" height="4" rx="2" fill="${s}"/>
      <rect x="66" y="58" width="54" height="4.5" rx="1" fill="${p}"/>
      <rect x="66" y="65" width="104" height="1.5" fill="${s}"/>
      <rect x="66" y="70" width="102" height="3" rx="1" fill="#475569"/>
      <rect x="66" y="76" width="94" height="3" rx="1" fill="#475569"/>
      <rect x="66" y="90" width="56" height="4.5" rx="1" fill="${p}"/>
      <rect x="66" y="97" width="104" height="1.5" fill="${s}"/>
      <rect x="66" y="103" width="70" height="4" rx="1" fill="${p}" opacity="0.85"/>
      <rect x="66" y="110" width="98" height="3" rx="1" fill="#64748b"/>
      <rect x="66" y="116" width="90" height="3" rx="1" fill="#64748b"/>
      <rect x="66" y="130" width="52" height="4.5" rx="1" fill="${p}"/>
      <rect x="66" y="137" width="104" height="1.5" fill="${s}"/>
      <rect x="66" y="143" width="84" height="3.5" rx="1" fill="#334155"/>
    </svg>`;
  }

  // canva_angled_hero (Katie Slater coral/charcoal diagonal wedge top banner)
  if (lay === "canva_angled_hero") {
    return `<svg viewBox="0 0 180 245" xmlns="http://www.w3.org/2000/svg">
      <rect width="180" height="245" fill="#ffffff"/>
      <rect x="0" y="0" width="60" height="245" fill="${bg}"/>
      <polygon points="0,0 130,0 76,34 0,44" fill="${p}"/>
      <polygon points="0,0 180,0 180,30" fill="${s}"/>
      ${_photoShapeSvg(30, 34, 17, "circle", s, bg)}
      <rect x="10" y="57" width="40" height="5" rx="1.5" fill="${p}"/>
      <rect x="14" y="65" width="32" height="3" rx="1" fill="#64748b"/>
      <rect x="8" y="75" width="44" height="1" fill="${s}"/>
      <rect x="8" y="82" width="24" height="4" rx="1" fill="${p}"/>
      <rect x="8" y="89" width="42" height="3" rx="1" fill="#475569"/>
      <rect x="8" y="95" width="38" height="3" rx="1" fill="#475569"/>
      <rect x="8" y="108" width="22" height="4" rx="1" fill="${p}"/>
      <rect x="8" y="116" width="44" height="4" rx="2" fill="#cbd5e1"/><rect x="8" y="116" width="38" height="4" rx="2" fill="${s}"/>
      <rect x="8" y="124" width="44" height="4" rx="2" fill="#cbd5e1"/><rect x="8" y="124" width="33" height="4" rx="2" fill="${s}"/>
      <rect x="8" y="132" width="44" height="4" rx="2" fill="#cbd5e1"/><rect x="8" y="132" width="28" height="4" rx="2" fill="${s}"/>
      <rect x="68" y="34" width="84" height="8" rx="2" fill="${p}"/>
      <rect x="68" y="45" width="56" height="4" rx="1" fill="${s}"/>
      <rect x="68" y="54" width="102" height="1.5" fill="${s}"/>
      <rect x="68" y="62" width="56" height="4" rx="1" fill="${p}"/>
      <rect x="68" y="69" width="100" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="75" width="92" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="88" width="56" height="4" rx="1" fill="${p}"/>
      <rect x="68" y="95" width="102" height="1.5" fill="${s}"/>
      <rect x="68" y="101" width="70" height="4" rx="1" fill="${p}"/>
      <rect x="68" y="108" width="96" height="3" rx="1" fill="#64748b"/>
      <rect x="68" y="114" width="88" height="3" rx="1" fill="#64748b"/>
      <rect x="68" y="128" width="52" height="4" rx="1" fill="${p}"/>
      <rect x="68" y="135" width="100" height="3" rx="1" fill="#475569"/>
    </svg>`;
  }

  // novoresume_pill_bar (Martin Lane dark contact banner + dual-tone bar)
  if (lay === "novoresume_pill_bar") {
    return `<svg viewBox="0 0 180 245" xmlns="http://www.w3.org/2000/svg">
      <rect width="180" height="245" fill="#ffffff"/>
      <rect x="10" y="11" width="82" height="8" rx="2" fill="${p}"/>
      <rect x="10" y="22" width="56" height="4" rx="1" fill="${s}"/>
      ${_photoShapeSvg(156, 20, 12, t.photo_shape, s, "#ffffff")}
      <rect x="10" y="36" width="160" height="22" rx="4" fill="${p}"/>
      <rect x="18" y="42" width="52" height="3" rx="1" fill="#ffffff"/>
      <rect x="96" y="42" width="52" height="3" rx="1" fill="#ffffff"/>
      <rect x="18" y="49" width="44" height="3" rx="1" fill="#cbd5e1"/>
      <rect x="96" y="49" width="48" height="3" rx="1" fill="#cbd5e1"/>
      <rect x="10" y="63" width="56" height="2.5" fill="${p}"/><rect x="66" y="63" width="104" height="2.5" fill="${s}"/>
      <rect x="10" y="73" width="58" height="4.5" rx="1" fill="${p}"/>
      <rect x="10" y="81" width="156" height="3" rx="1" fill="#475569"/>
      <rect x="10" y="87" width="144" height="3" rx="1" fill="#475569"/>
      <rect x="10" y="100" width="58" height="4.5" rx="1" fill="${p}"/>
      <rect x="10" y="107" width="160" height="1.5" fill="${s}"/>
      <rect x="10" y="113" width="88" height="4" rx="1" fill="${p}"/>
      <rect x="10" y="120" width="150" height="3" rx="1" fill="#64748b"/>
      <rect x="10" y="126" width="138" height="3" rx="1" fill="#64748b"/>
      <rect x="10" y="140" width="52" height="4.5" rx="1" fill="${p}"/>
      <rect x="10" y="147" width="160" height="1.5" fill="${s}"/>
      <rect x="10" y="153" width="110" height="3.5" rx="1" fill="#334155"/>
    </svg>`;
  }

  // minimal_framed_box & modern_bento_cards
  if (lay === "minimal_framed_box" || lay === "modern_bento_cards") {
    const isBento = lay === "modern_bento_cards";
    return `<svg viewBox="0 0 180 245" xmlns="http://www.w3.org/2000/svg">
      <rect width="180" height="245" fill="#ffffff"/>
      <rect x="10" y="10" width="160" height="42" rx="${isBento ? 6 : 2}" fill="${isBento ? p : soft}" stroke="${isBento ? p : s}" stroke-width="1.5"/>
      <rect x="18" y="18" width="82" height="8" rx="2" fill="${isBento ? "#ffffff" : p}"/>
      <rect x="18" y="29" width="54" height="4" rx="1" fill="${isBento ? "#e2e8f0" : s}"/>
      <rect x="18" y="37" width="90" height="3" rx="1" fill="${isBento ? "#cbd5e1" : "#64748b"}"/>
      ${_photoShapeSvg(148, 31, 13, t.photo_shape, s, "#ffffff")}
      ${isBento ? `<rect x="10" y="57" width="160" height="24" rx="5" fill="${soft}"/><rect x="16" y="62" width="52" height="4" rx="1" fill="${p}"/><rect x="16" y="69" width="142" height="3" rx="1" fill="#475569"/><rect x="16" y="74" width="128" height="3" rx="1" fill="#475569"/>` : `<rect x="10" y="60" width="58" height="4.5" rx="1" fill="${p}"/><rect x="10" y="67" width="160" height="1.5" fill="${s}"/><rect x="10" y="72" width="154" height="3" rx="1" fill="#475569"/><rect x="10" y="78" width="140" height="3" rx="1" fill="#475569"/>`}
      <rect x="10" y="92" width="58" height="4.5" rx="1" fill="${p}"/>
      <rect x="10" y="99" width="160" height="1.5" fill="${s}"/>
      <rect x="10" y="105" width="90" height="4" rx="1" fill="${p}"/>
      <rect x="10" y="112" width="152" height="3" rx="1" fill="#64748b"/>
      <rect x="10" y="118" width="140" height="3" rx="1" fill="#64748b"/>
      <rect x="10" y="132" width="76" height="4" rx="1" fill="${p}"/>
      <rect x="10" y="139" width="146" height="3" rx="1" fill="#64748b"/>
      <rect x="10" y="156" width="74" height="28" rx="4" fill="${soft}"/>
      <rect x="92" y="156" width="78" height="28" rx="4" fill="${soft}"/>
    </svg>`;
  }

  // split_card, timeline_modern, exec_stripe, classic_ats
  const isCard = lay === "split_card" || lay === "timeline_modern";
  return `<svg viewBox="0 0 180 245" xmlns="http://www.w3.org/2000/svg">
    <rect width="180" height="245" fill="#ffffff"/>
    <rect x="0" y="0" width="115" height="5" fill="${p}"/>
    <rect x="115" y="0" width="65" height="5" fill="${s}"/>
    ${isCard ? `<rect x="8" y="10" width="164" height="40" rx="5" fill="${soft}"/>` : ""}
    ${lay === "timeline_modern" ? `<rect x="8" y="10" width="4" height="40" rx="1" fill="${p}"/>` : ""}
    <rect x="16" y="16" width="82" height="8" rx="2" fill="${p}"/>
    <rect x="16" y="28" width="56" height="4" rx="1.5" fill="${s}"/>
    <rect x="16" y="36" width="96" height="3" rx="1" fill="#64748b"/>
    ${_photoShapeSvg(150, 30, 14, t.photo_shape, s, "#ffffff")}
    <rect x="10" y="54" width="160" height="2" fill="${p}"/>
    <rect x="10" y="64" width="58" height="4.5" rx="1" fill="${p}"/>
    <rect x="10" y="71" width="160" height="1.5" fill="${s}"/>
    <rect x="10" y="76" width="156" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="82" width="144" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="96" width="58" height="4.5" rx="1" fill="${p}"/>
    <rect x="10" y="103" width="160" height="1.5" fill="${s}"/>
    ${lay === "timeline_modern" ? `<rect x="46" y="109" width="2" height="44" fill="${s}"/>` : ""}
    <rect x="${lay === "timeline_modern" ? 54 : 10}" y="110" width="90" height="4" rx="1" fill="${p}"/>
    <rect x="${lay === "timeline_modern" ? 54 : 10}" y="117" width="112" height="3" rx="1" fill="#64748b"/>
    <rect x="${lay === "timeline_modern" ? 54 : 10}" y="123" width="102" height="3" rx="1" fill="#64748b"/>
    <rect x="${lay === "timeline_modern" ? 54 : 10}" y="135" width="84" height="4" rx="1" fill="${p}"/>
    <rect x="${lay === "timeline_modern" ? 54 : 10}" y="142" width="108" height="3" rx="1" fill="#64748b"/>
    <rect x="10" y="160" width="52" height="4.5" rx="1" fill="${p}"/>
    <rect x="10" y="167" width="160" height="1.5" fill="${s}"/>
    <rect x="10" y="173" width="126" height="3.5" rx="1" fill="#334155"/>
    <rect x="10" y="180" width="94" height="3" rx="1" fill="#64748b"/>
  </svg>`;
}

function buildCoverLetterPreviewSvg(t) {
  const p = t.primary || "#0f2342";
  const s = t.secondary || "#ca8a04";
  const bg = t.bg || "#f1f5f9";
  const darkSb = (t.sidebar_text || "#0f172a").toLowerCase().startsWith("#f");
  const sbLine = darkSb ? "#cbd5e1" : "#475569";
  const sbHdr = darkSb ? s : p;
  const lay = t.layout || "sidebar_left";
  const useCanvaSidebar = lay === "sidebar_left" || lay === "sidebar_right" || lay === "split_card" || lay === "canva_angled_hero";

  if (useCanvaSidebar) {
    const topArt = lay === "canva_angled_hero"
      ? `<polygon points="0,0 130,0 76,34 0,44" fill="${p}"/><polygon points="0,0 180,0 180,30" fill="${s}"/>`
      : `<rect x="0" y="0" width="82" height="5" fill="${p}"/><rect x="82" y="0" width="98" height="5" fill="${s}"/>`;
    return `<svg viewBox="0 0 180 245" xmlns="http://www.w3.org/2000/svg">
      <rect width="180" height="245" fill="#ffffff"/>
      <rect x="0" y="5" width="60" height="240" fill="${bg}"/>
      ${topArt}
      ${_photoShapeSvg(30, 34, 17, "circle", s, bg)}
      <rect x="10" y="56" width="40" height="5" rx="1.5" fill="${darkSb ? "#ffffff" : p}"/>
      <rect x="14" y="64" width="32" height="3" rx="1" fill="${s}"/>
      <rect x="10" y="71" width="40" height="1" fill="${s}"/>
      <rect x="8" y="79" width="24" height="4" rx="1" fill="${sbHdr}"/>
      <rect x="8" y="86" width="44" height="2.5" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="8" y="91" width="40" height="2.5" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="8" y="96" width="36" height="2.5" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="8" y="109" width="22" height="4" rx="1" fill="${sbHdr}"/>
      <rect x="8" y="116" width="44" height="4" rx="2" fill="${sbLine}" opacity="0.25"/>
      <rect x="8" y="116" width="39" height="4" rx="2" fill="${s}"/>
      <rect x="8" y="124" width="44" height="4" rx="2" fill="${sbLine}" opacity="0.25"/>
      <rect x="8" y="124" width="34" height="4" rx="2" fill="${s}"/>
      <rect x="8" y="132" width="44" height="4" rx="2" fill="${sbLine}" opacity="0.25"/>
      <rect x="8" y="132" width="30" height="4" rx="2" fill="${s}"/>
      <rect x="8" y="146" width="26" height="4" rx="1" fill="${sbHdr}"/>
      <rect x="8" y="154" width="40" height="2.5" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="8" y="160" width="35" height="2.5" rx="1" fill="${sbLine}" opacity="0.7"/>
      <rect x="68" y="18" width="44" height="4.5" rx="1" fill="${p}"/>
      <rect x="68" y="25" width="36" height="3" rx="1" fill="#64748b"/>
      <rect x="68" y="30" width="40" height="3" rx="1" fill="#64748b"/>
      <rect x="136" y="18" width="34" height="3.5" rx="1" fill="#475569"/>
      <rect x="68" y="45" width="42" height="4.5" rx="1" fill="${p}"/>
      <rect x="68" y="55" width="102" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="61" width="98" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="67" width="92" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="73" width="76" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="84" width="102" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="90" width="96" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="96" width="100" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="102" width="84" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="113" width="102" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="119" width="94" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="125" width="68" height="3" rx="1" fill="#475569"/>
      <rect x="68" y="142" width="32" height="3.5" rx="1" fill="#64748b"/>
      <rect x="68" y="156" width="48" height="4.5" rx="1" fill="${p}"/>
      <rect x="68" y="163" width="36" height="3" rx="1" fill="#64748b"/>
    </svg>`;
  }

  // Novoresume Executive Banner Cover Letter
  return `<svg viewBox="0 0 180 245" xmlns="http://www.w3.org/2000/svg">
    <rect width="180" height="245" fill="#ffffff"/>
    <rect x="10" y="12" width="78" height="8" rx="2" fill="${p}"/>
    <rect x="10" y="23" width="54" height="4" rx="1" fill="${s}"/>
    ${_photoShapeSvg(156, 20, 12, t.photo_shape, s, "#ffffff")}
    <rect x="10" y="36" width="160" height="24" rx="4" fill="${p}"/>
    <rect x="18" y="42" width="52" height="3" rx="1" fill="#f8fafc"/>
    <rect x="96" y="42" width="52" height="3" rx="1" fill="#f8fafc"/>
    <rect x="18" y="50" width="46" height="3" rx="1" fill="#cbd5e1"/>
    <rect x="96" y="50" width="48" height="3" rx="1" fill="#cbd5e1"/>
    <rect x="10" y="67" width="48" height="4" rx="1" fill="${p}"/>
    <rect x="10" y="73" width="40" height="3" rx="1" fill="#64748b"/>
    <rect x="136" y="67" width="34" height="3.5" rx="1" fill="#475569"/>
    <rect x="10" y="84" width="56" height="2.5" fill="${p}"/>
    <rect x="66" y="84" width="104" height="2.5" fill="${s}"/>
    <rect x="10" y="94" width="44" height="4" rx="1" fill="${p}"/>
    <rect x="10" y="103" width="160" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="109" width="154" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="115" width="140" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="125" width="160" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="131" width="156" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="137" width="128" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="147" width="158" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="153" width="144" height="3" rx="1" fill="#475569"/>
    <rect x="10" y="166" width="56" height="2.5" fill="${p}"/>
    <rect x="66" y="166" width="104" height="2.5" fill="${s}"/>
    <rect x="10" y="176" width="30" height="3.5" rx="1" fill="#64748b"/>
    <rect x="10" y="188" width="50" height="4.5" rx="1" fill="${p}"/>
  </svg>`;
}

function _singleSlideTileSvg(t, kind) {
  const bg = t.bg || "#ffffff";
  const surf = t.surface || (t.is_dark ? "#1e293b" : "#ffffff");
  const p = t.primary || "#0a2a72";
  const s = t.secondary || "#0d7a86";
  const acc = t.accent || s;
  const txt = t.is_dark ? "#f8fafc" : "#1e293b";
  const muted = t.is_dark ? "#cbd5e1" : "#64748b";
  const st = t.chrome_style || "dual_bar";

  // 1. COVER SLIDE VARIANTS (Truly distinct architectures matching actual .pptx!)
  if (kind === "cover") {
    if (st === "slidesgo_wave" || st === "academic_wave") {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${p}"/>
        <path d="M0,56 C38,40 72,72 115,52 C136,42 150,48 160,54 L160,90 L0,90 Z" fill="${s}" opacity="0.88"/>
        <path d="M0,66 C44,54 88,80 132,62 C146,56 154,60 160,64 L160,90 L0,90 Z" fill="${bg}"/>
        <rect x="44" y="15" width="72" height="4" rx="2" fill="#e2e8f0" opacity="0.85"/>
        <rect x="26" y="23" width="108" height="9" rx="2" fill="#ffffff"/>
        <rect x="46" y="36" width="68" height="5" rx="1.5" fill="${acc}"/>
        <circle cx="140" cy="18" r="10" fill="#ffffff" opacity="0.92"/>
        <rect x="66" y="64" width="28" height="18" rx="3" fill="${p}" opacity="0.9"/>
        <rect x="20" y="68" width="32" height="5" rx="1.5" fill="${p}" opacity="0.7"/>
        <rect x="108" y="68" width="32" height="5" rx="1.5" fill="${p}" opacity="0.7"/>
      </svg>`;
    }
    if (st === "canva_arch") {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${p}"/>
        <circle cx="130" cy="45" r="32" fill="${acc}" opacity="0.28"/>
        <path d="M104,90 L104,36 A26,26 0 0,1 156,36 L156,90 Z" fill="${s}" opacity="0.82"/>
        <path d="M110,90 L110,38 A20,20 0 0,1 150,38 L150,90 Z" fill="none" stroke="#ffffff" stroke-width="1.5" opacity="0.75"/>
        <rect x="12" y="24" width="36" height="5" rx="2.5" fill="${acc}"/>
        <rect x="12" y="34" width="78" height="10" rx="2" fill="#ffffff"/>
        <rect x="12" y="48" width="62" height="6" rx="2" fill="#e2e8f0"/>
        <rect x="12" y="66" width="34" height="3.5" rx="1.5" fill="${acc}"/>
      </svg>`;
    }
    if (st === "bento_modern") {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${p}"/>
        <rect x="12" y="22" width="40" height="5" rx="2.5" fill="${acc}"/>
        <rect x="12" y="32" width="72" height="10" rx="2" fill="#ffffff"/>
        <rect x="12" y="46" width="56" height="6" rx="2" fill="#cbd5e1"/>
        <rect x="94" y="10" width="54" height="32" rx="6" fill="${s}" opacity="0.82" stroke="#ffffff" stroke-width="1"/>
        <rect x="94" y="46" width="25" height="32" rx="5" fill="${acc}" opacity="0.85" stroke="#ffffff" stroke-width="1"/>
        <rect x="123" y="46" width="25" height="32" rx="5" fill="${surf}" opacity="0.35" stroke="#ffffff" stroke-width="1"/>
      </svg>`;
    }
    if (st === "glass_dark" || st === "dark_glow" || st === "keynote_glow") {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${bg}"/>
        <circle cx="132" cy="18" r="36" fill="${p}" opacity="0.30"/>
        <circle cx="28" cy="78" r="28" fill="${acc}" opacity="0.22"/>
        <rect x="14" y="18" width="132" height="54" rx="8" fill="${surf}" stroke="${p}" stroke-width="1.3" opacity="0.92"/>
        <rect x="24" y="28" width="44" height="4.5" rx="2" fill="${acc}"/>
        <rect x="24" y="37" width="88" height="9" rx="2" fill="#ffffff"/>
        <rect x="24" y="50" width="66" height="5" rx="1.5" fill="#94a3b8"/>
      </svg>`;
    }
    if (st === "chalkboard_edu") {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${p}"/>
        <rect x="7" y="7" width="146" height="76" rx="6" fill="none" stroke="${s}" stroke-width="3"/>
        <rect x="116" y="3" width="24" height="8" rx="3" fill="${acc}"/>
        <rect x="20" y="26" width="52" height="5" rx="2" fill="${acc}"/>
        <rect x="20" y="36" width="104" height="10" rx="2" fill="#ffffff"/>
        <rect x="20" y="51" width="76" height="5" rx="1.5" fill="#e2e8f0"/>
      </svg>`;
    }
    if (st === "bauhaus_bold") {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${p}"/>
        <path d="M150,8 A36,36 0 0,0 114,44 L150,44 Z" fill="${s}"/>
        <rect x="118" y="48" width="32" height="32" fill="${acc}"/>
        <circle cx="110" cy="64" r="14" fill="none" stroke="#ffffff" stroke-width="2"/>
        <rect x="12" y="24" width="38" height="5" fill="${acc}"/>
        <rect x="12" y="34" width="84" height="10" fill="#ffffff"/>
        <rect x="12" y="48" width="64" height="6" fill="#e2e8f0"/>
      </svg>`;
    }
    if (st === "khmer_modern" || st === "royal_ribbon" || st === "ministry_crest") {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${p}"/>
        <rect x="6" y="6" width="148" height="78" fill="none" stroke="${s}" stroke-width="1.6"/>
        <rect x="10" y="10" width="140" height="70" fill="none" stroke="${acc}" stroke-width="0.8"/>
        <polygon points="80,14 86,20 80,26 74,20" fill="${acc}"/>
        <rect x="34" y="32" width="92" height="9" rx="2" fill="#ffffff"/>
        <rect x="48" y="46" width="64" height="5" rx="1.5" fill="${s}"/>
        <rect x="56" y="58" width="48" height="2.5" fill="${acc}"/>
      </svg>`;
    }
    if (st === "mckinsey_exec" || st === "editorial_band" || st === "minimal_frame") {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${p}"/>
        <rect x="118" y="0" width="42" height="90" fill="${s}" opacity="0.28"/>
        <rect x="0" y="0" width="5" height="90" fill="${acc}"/>
        <rect x="14" y="22" width="42" height="4" fill="${acc}"/>
        <rect x="14" y="32" width="88" height="10" fill="#ffffff"/>
        <rect x="14" y="47" width="72" height="5" fill="#cbd5e1"/>
        <rect x="14" y="64" width="92" height="1.5" fill="#ffffff" opacity="0.4"/>
      </svg>`;
    }
    // Default SlideShare / Audit Slant diagonal corporate split
    return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
      <rect width="160" height="90" fill="${bg}"/>
      <polygon points="0,0 105,0 76,90 0,90" fill="${p}"/>
      <polygon points="76,90 105,0 113,0 84,90" fill="${s}"/>
      <rect x="12" y="24" width="42" height="5" rx="2" fill="${acc}"/>
      <rect x="12" y="34" width="66" height="9" rx="2" fill="#ffffff"/>
      <rect x="12" y="47" width="52" height="7" rx="2" fill="#e2e8f0"/>
      <circle cx="128" cy="45" r="21" fill="${surf}" stroke="${acc}" stroke-width="2.5"/>
      <rect x="118" y="38" width="20" height="14" rx="3" fill="${s}" opacity="0.85"/>
    </svg>`;
  }

  // 2. INTERIOR SLIDE TILES (Matched to each style family!)
  const isWave = st === "slidesgo_wave" || st === "academic_wave";
  const isArch = st === "canva_arch";
  const isBento = st === "bento_modern" || st === "glass_dark";

  if (kind === "exec") {
    if (isWave) {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${bg}"/>
        <path d="M0,0 L94,0 C74,34 86,58 64,90 L0,90 Z" fill="${p}"/>
        <rect x="12" y="18" width="22" height="7" rx="2" fill="${acc}"/>
        <rect x="12" y="29" width="48" height="7" rx="2" fill="#ffffff"/>
        <rect x="12" y="42" width="44" height="3.5" rx="1" fill="#e2e8f0"/>
        <circle cx="122" cy="54" r="18" fill="${s}" opacity="0.25"/>
        <rect x="108" y="46" width="28" height="22" rx="4" fill="${p}"/>
      </svg>`;
    }
    if (isArch || isBento) {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${bg}"/>
        <rect x="8" y="10" width="70" height="70" rx="6" fill="${surf}" stroke="${t.border || '#cbd5e1'}" stroke-width="1"/>
        <rect x="84" y="10" width="68" height="70" rx="${isArch ? 24 : 6}" fill="${p}"/>
        <rect x="16" y="20" width="46" height="5" rx="1.5" fill="${p}"/>
        <rect x="16" y="31" width="54" height="3" rx="1" fill="${txt}" opacity="0.7"/>
        <rect x="16" y="38" width="48" height="3" rx="1" fill="${muted}"/>
        <rect x="96" y="28" width="44" height="6" rx="1.5" fill="#ffffff"/>
        <rect x="96" y="40" width="36" height="4" rx="1" fill="#e2e8f0"/>
      </svg>`;
    }
    return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
      <rect width="160" height="90" fill="${bg}"/>
      <polygon points="94,0 160,0 160,72" fill="${p}"/>
      <polygon points="90,0 98,0 160,66 160,76" fill="${acc}"/>
      <rect x="116" y="14" width="34" height="5" rx="1.5" fill="#ffffff"/>
      <rect x="12" y="16" width="64" height="6" rx="1.5" fill="${p}"/>
      <rect x="12" y="30" width="76" height="4" rx="1" fill="${txt}" opacity="0.75"/>
      <rect x="12" y="38" width="68" height="4" rx="1" fill="${muted}"/>
      <rect x="12" y="50" width="76" height="4" rx="1" fill="${txt}" opacity="0.75"/>
      <rect x="12" y="58" width="64" height="4" rx="1" fill="${muted}"/>
    </svg>`;
  }
  if (kind === "overview") {
    if (isWave) {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${bg}"/>
        <path d="M0,74 C44,62 96,84 160,68 L160,90 L0,90 Z" fill="${p}"/>
        <rect x="44" y="12" width="72" height="6" rx="2" fill="${p}"/>
        <circle cx="34" cy="40" r="12" fill="${s}" opacity="0.28"/><circle cx="34" cy="40" r="6" fill="${p}"/>
        <circle cx="80" cy="40" r="12" fill="${p}"/><circle cx="80" cy="40" r="5" fill="#ffffff"/>
        <circle cx="126" cy="40" r="12" fill="${acc}" opacity="0.28"/><circle cx="126" cy="40" r="6" fill="${acc}"/>
        <rect x="20" y="56" width="28" height="3" rx="1" fill="${muted}"/>
        <rect x="66" y="56" width="28" height="3" rx="1" fill="${muted}"/>
        <rect x="112" y="56" width="28" height="3" rx="1" fill="${muted}"/>
      </svg>`;
    }
    return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
      <rect width="160" height="90" fill="${p}"/>
      <rect x="18" y="10" width="84" height="6" rx="2" fill="#ffffff"/>
      <rect x="18" y="24" width="124" height="16" rx="4" fill="${surf}"/>
      <rect x="24" y="27" width="12" height="10" rx="2" fill="${s}"/>
      <rect x="42" y="28" width="72" height="3.5" rx="1" fill="${txt}"/>
      <rect x="42" y="34" width="88" height="2.5" rx="1" fill="${muted}"/>
      <rect x="18" y="45" width="124" height="16" rx="4" fill="${surf}"/>
      <rect x="24" y="48" width="12" height="10" rx="2" fill="${acc}"/>
      <rect x="42" y="49" width="68" height="3.5" rx="1" fill="${txt}"/>
      <rect x="42" y="55" width="82" height="2.5" rx="1" fill="${muted}"/>
      <rect x="18" y="66" width="124" height="16" rx="4" fill="${surf}"/>
      <rect x="24" y="69" width="12" height="10" rx="2" fill="${p}"/>
      <rect x="42" y="70" width="74" height="3.5" rx="1" fill="${txt}"/>
    </svg>`;
  }
  if (kind === "swot") {
    if (isWave) {
      return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
        <rect width="160" height="90" fill="${bg}"/>
        <path d="M0,0 L160,0 L160,24 C112,38 56,12 0,28 Z" fill="${p}"/>
        <rect x="18" y="7" width="74" height="5" rx="1.5" fill="#ffffff"/>
        <circle cx="80" cy="56" r="16" fill="${acc}" opacity="0.88"/>
        <rect x="14" y="36" width="42" height="11" rx="3" fill="${surf}" stroke="${p}" stroke-width="0.8"/>
        <rect x="14" y="52" width="42" height="11" rx="3" fill="${p}"/>
        <rect x="14" y="68" width="42" height="11" rx="3" fill="${surf}" stroke="${s}" stroke-width="0.8"/>
        <rect x="104" y="36" width="42" height="11" rx="3" fill="${surf}" stroke="${p}" stroke-width="0.8"/>
        <rect x="104" y="52" width="42" height="11" rx="3" fill="${s}"/>
        <rect x="104" y="68" width="42" height="11" rx="3" fill="${surf}" stroke="${acc}" stroke-width="0.8"/>
      </svg>`;
    }
    return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
      <rect width="160" height="90" fill="${bg}"/>
      <rect x="44" y="8" width="72" height="6" rx="2" fill="${txt}"/>
      <rect x="10" y="20" width="33" height="62" rx="3" fill="${p}"/>
      <rect x="46" y="20" width="33" height="62" rx="3" fill="${s}"/>
      <rect x="82" y="20" width="33" height="62" rx="3" fill="${p}" opacity="0.88"/>
      <rect x="118" y="20" width="32" height="62" rx="3" fill="${s}" opacity="0.9"/>
      <rect x="14" y="27" width="24" height="4" rx="1" fill="#ffffff"/>
      <rect x="50" y="27" width="24" height="4" rx="1" fill="#ffffff"/>
      <rect x="86" y="27" width="24" height="4" rx="1" fill="#ffffff"/>
      <rect x="122" y="27" width="24" height="4" rx="1" fill="#ffffff"/>
    </svg>`;
  }
  if (kind === "chevron") {
    return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
      <rect width="160" height="90" fill="${bg}"/>
      <rect x="10" y="8" width="64" height="6" rx="2" fill="${p}"/>
      <polygon points="10,22 42,22 48,30 42,38 10,38 15,30" fill="${p}"/>
      <polygon points="46,22 78,22 84,30 78,38 46,38 51,30" fill="${s}"/>
      <polygon points="82,22 114,22 120,30 114,38 82,38 87,30" fill="${acc}"/>
      <polygon points="118,22 148,22 154,30 148,38 118,38 123,30" fill="${p}"/>
      <rect x="12" y="46" width="66" height="32" rx="4" fill="${surf}" stroke="${s}" stroke-width="1"/>
      <rect x="84" y="46" width="66" height="32" rx="4" fill="${surf}" stroke="${p}" stroke-width="1"/>
    </svg>`;
  }
  // chart / radial summary
  return `<svg viewBox="0 0 160 90" xmlns="http://www.w3.org/2000/svg">
    <rect width="160" height="90" fill="${bg}"/>
    <rect x="104" y="0" width="56" height="90" fill="${p}"/>
    <rect x="12" y="10" width="52" height="6" rx="2" fill="${txt}"/>
    <rect x="16" y="52" width="12" height="24" rx="2" fill="${s}"/>
    <rect x="33" y="40" width="12" height="36" rx="2" fill="${p}"/>
    <rect x="50" y="28" width="12" height="48" rx="2" fill="${acc}"/>
    <rect x="67" y="44" width="12" height="32" rx="2" fill="${s}"/>
    <rect x="84" y="34" width="12" height="42" rx="2" fill="${p}"/>
    <rect x="112" y="22" width="38" height="4" rx="1" fill="#ffffff"/>
    <rect x="112" y="32" width="34" height="3" rx="1" fill="#cbd5e1"/>
    <rect x="112" y="39" width="36" height="3" rx="1" fill="#cbd5e1"/>
  </svg>`;
}

function buildSlideDeckPreviewSvg(t) {
  return `
    <div style="display:flex;flex-direction:column;gap:3px;width:100%;height:100%;padding:3px;background:#e2e8f0;">
      <div style="border-radius:3px;overflow:hidden;flex:1.15;">${_singleSlideTileSvg(t, "cover")}</div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:3px;flex:0.85;">
        <div style="border-radius:3px;overflow:hidden;">${_singleSlideTileSvg(t, "exec")}</div>
        <div style="border-radius:3px;overflow:hidden;">${_singleSlideTileSvg(t, "overview")}</div>
      </div>
    </div>
  `;
}

function buildSlidePosterHtml(t) {
  return `
    <div class="hover-poster-hdr">
      <div class="hover-poster-title">${escapeHtml(t.name_km)}</div>
      <span class="hover-poster-src">${escapeHtml(t.source_label || "2026 Pro")}</span>
    </div>
    <div class="hover-poster-hero">${_singleSlideTileSvg(t, "cover")}</div>
    <div class="hover-poster-grid6">
      <div class="hover-poster-tile">${_singleSlideTileSvg(t, "exec")}</div>
      <div class="hover-poster-tile">${_singleSlideTileSvg(t, "overview")}</div>
      <div class="hover-poster-tile">${_singleSlideTileSvg(t, "swot")}</div>
      <div class="hover-poster-tile">${_singleSlideTileSvg(t, "chevron")}</div>
      <div class="hover-poster-tile">${_singleSlideTileSvg(t, "chart")}</div>
      <div class="hover-poster-tile">${_singleSlideTileSvg(t, "overview")}</div>
    </div>
  `;
}

function showHoverPopover(kind, id, anchorEl) {
  if (window.innerWidth <= 900) return;
  const pop = $("tpl-hover-popover");
  if (!pop) return;

  if (kind === "slide") {
    const t = state.themes.find((x) => x.id === id);
    if (!t) return;
    pop.innerHTML = buildSlidePosterHtml(t);
  } else {
    const t = state.cvTemplates.find((x) => x.id === id);
    if (!t) return;
    pop.innerHTML = `
      <div class="hover-poster-hdr">
        <div class="hover-poster-title">${escapeHtml(t.name_km)}</div>
        <span class="hover-poster-src">${escapeHtml(t.badge || "2026")}</span>
      </div>
      <div class="hover-poster-cv-dual">
        <div class="hover-poster-cv-card">
          <div class="hover-poster-cv-cap">ទំព័រទី ១ — CV</div>
          ${buildCvPreviewSvg(t)}
        </div>
        <div class="hover-poster-cv-card">
          <div class="hover-poster-cv-cap">ទំព័រទី ២ — Cover Letter (EN)</div>
          ${buildCoverLetterPreviewSvg(t)}
        </div>
      </div>
    `;
  }

  pop.classList.remove("hidden");
  const rect = anchorEl.getBoundingClientRect();
  const pw = pop.offsetWidth || 472;
  const ph = pop.offsetHeight || 420;
  let left = rect.right + 14;
  if (left + pw > window.innerWidth - 12) {
    left = Math.max(12, rect.left - pw - 14);
  }
  let top = Math.max(12, Math.min(window.innerHeight - ph - 12, rect.top - 40));
  pop.style.left = `${left}px`;
  pop.style.top = `${top}px`;
}

function hideHoverPopover() {
  const pop = $("tpl-hover-popover");
  if (pop) pop.classList.add("hidden");
}

function openTemplateShowcaseModal(kind, id) {
  const modal = $("tpl-preview-modal");
  const titleEl = $("tpl-preview-title");
  const subEl = $("tpl-preview-subtitle");
  const bodyEl = $("tpl-preview-body");
  state.pendingPreviewKind = kind;
  state.pendingPreviewId = id;

  if (kind === "cv") {
    const t = state.cvTemplates.find((x) => x.id === id);
    if (!t) return;
    titleEl.textContent = `គំរូ CV & Cover Letter៖ ${t.name_km}`;
    subEl.textContent = `ប្រភេទ៖ ${t.badge || "2026"} • ប្លង់៖ ${t.layout} • Cover Letter ភាសាអង់គ្លេសសុទ្ធតាមស្តង់ដារ Canva / Novoresume`;
    bodyEl.innerHTML = `
      <div class="tpl-preview-dual">
        <div class="tpl-preview-page-card">
          <div class="tpl-preview-page-cap">ទំព័រទី ១ — ប្រវត្តិរូបសង្ខេប (CV + PROFESSIONAL SUMMARY)</div>
          ${buildCvPreviewSvg(t)}
        </div>
        <div class="tpl-preview-page-card">
          <div class="tpl-preview-page-cap">ទំព័រទី ២ — Cover Letter (ភាសាអង់គ្លេសសុទ្ធ ១០០%)</div>
          ${buildCoverLetterPreviewSvg(t)}
        </div>
      </div>
    `;
  } else {
    const t = state.themes.find((x) => x.id === id);
    if (!t) return;
    titleEl.textContent = `គំរូស្លាយ ៦ ទម្រង់៖ ${t.name_km}`;
    subEl.textContent = `${t.description_km || t.name_en} • Auto-AI រើសដ្យាក្រាម & Animation ស្វ័យប្រវត្តិ`;
    bodyEl.innerHTML = `
      <div class="tpl-preview-slides-6">
        <div class="tpl-preview-slide-tile">${_singleSlideTileSvg(t, "cover")}</div>
        <div class="tpl-preview-slide-tile">${_singleSlideTileSvg(t, "exec")}</div>
        <div class="tpl-preview-slide-tile">${_singleSlideTileSvg(t, "overview")}</div>
        <div class="tpl-preview-slide-tile">${_singleSlideTileSvg(t, "swot")}</div>
        <div class="tpl-preview-slide-tile">${_singleSlideTileSvg(t, "chevron")}</div>
        <div class="tpl-preview-slide-tile">${_singleSlideTileSvg(t, "chart")}</div>
      </div>
    `;
  }
  modal.classList.remove("hidden");
}

function bindTemplatePreviewModal() {
  $("btn-close-tpl-preview").addEventListener("click", () => {
    $("tpl-preview-modal").classList.add("hidden");
  });
  $("btn-select-previewed-tpl").addEventListener("click", () => {
    if (state.pendingPreviewKind === "cv" && state.pendingPreviewId) {
      state.selectedCvTemplate = state.pendingPreviewId;
      renderCvThemeGrid();
    } else if (state.pendingPreviewKind === "slide" && state.pendingPreviewId) {
      state.selectedTheme = state.pendingPreviewId;
      renderThemeGrid();
    }
    $("tpl-preview-modal").classList.add("hidden");
  });
}

function renderCvThemeGrid() {
  const grid = $("cv-theme-grid");
  if (!grid) return;
  grid.innerHTML = "";
  const filtered = state.cvTemplates.filter((t) => state.cvFilter === "all" || t.category === state.cvFilter);
  filtered.forEach((t) => {
    const card = document.createElement("div");
    card.className = `theme-card ${t.id === state.selectedCvTemplate ? "selected" : ""}`;
    card.title = `${t.name_km} (${t.layout})`;
    card.innerHTML = `
      <div class="cv-thumb-wrap">${buildCvPreviewSvg(t)}</div>
      <div class="theme-badge-row">
        <span class="theme-style-tag">${escapeHtml(t.badge || "2026")}</span>
        <button type="button" class="btn-zoom-tpl">🔍 មើលធំ</button>
      </div>
      <div class="theme-name">${escapeHtml(t.name_km)}</div>
    `;
    card.addEventListener("mouseenter", () => showHoverPopover("cv", t.id, card));
    card.addEventListener("mouseleave", hideHoverPopover);
    card.querySelector(".btn-zoom-tpl").addEventListener("click", (ev) => {
      ev.stopPropagation();
      hideHoverPopover();
      openTemplateShowcaseModal("cv", t.id);
    });
    card.addEventListener("click", () => {
      state.selectedCvTemplate = t.id;
      grid.querySelectorAll(".theme-card").forEach((el) => el.classList.remove("selected"));
      card.classList.add("selected");
    });
    grid.appendChild(card);
  });
}

function renderThemeGrid() {
  const grid = $("theme-grid");
  grid.innerHTML = "";
  const filtered = state.themes.filter((t) => state.themeFilter === "all" || t.style_group === state.themeFilter);
  filtered.forEach((t) => {
    const card = document.createElement("div");
    card.className = `theme-card ${t.id === state.selectedTheme ? "selected" : ""}`;
    card.title = t.description_km;
    card.innerHTML = `
      <div class="slide-showcase-thumb">${buildSlideDeckPreviewSvg(t)}</div>
      <div class="theme-badge-row">
        <span class="theme-style-tag">${escapeHtml(t.source_label || "2026 Pro")}</span>
        <button type="button" class="btn-zoom-tpl">🔍 មើលធំ</button>
      </div>
      <div class="theme-name">${escapeHtml(t.name_km)}</div>
    `;
    card.addEventListener("mouseenter", () => showHoverPopover("slide", t.id, card));
    card.addEventListener("mouseleave", hideHoverPopover);
    card.querySelector(".btn-zoom-tpl").addEventListener("click", (ev) => {
      ev.stopPropagation();
      hideHoverPopover();
      openTemplateShowcaseModal("slide", t.id);
    });
    card.addEventListener("click", () => {
      state.selectedTheme = t.id;
      grid.querySelectorAll(".theme-card").forEach((el) => el.classList.remove("selected"));
      card.classList.add("selected");
    });
    grid.appendChild(card);
  });
}

function renderCustomTemplates(list, selectId = "") {
  const sel = $("custom-template-select");
  sel.innerHTML = '<option value="">ប្រើរចនាបថស្តង់ដារខាងលើ (96 គំរូ Slidesgo / Canva / SlideShare)</option>';
  list.forEach((t) => {
    const opt = document.createElement("option");
    opt.value = t.id;
    opt.textContent = `${t.filename} (${t.slide_count || "?"} ស្លាយ • ${t.size_kb} KB)`;
    if (t.id === selectId) opt.selected = true;
    sel.appendChild(opt);
  });
  $("btn-del-tpl").classList.toggle("hidden", !sel.value);
}

function bindSettings() {
  $("btn-open-settings").addEventListener("click", () => {
    $("cfg-provider").value = state.aiConfig.provider || "free_auto";
    $("cfg-apikey").value = state.aiConfig.api_key || "";
    $("cfg-model").value = state.aiConfig.model || "";
    $("settings-modal").classList.remove("hidden");
  });
  $("btn-close-settings").addEventListener("click", () => $("settings-modal").classList.add("hidden"));
  $("btn-save-settings").addEventListener("click", () => {
    state.aiConfig = {
      provider: $("cfg-provider").value,
      api_key: $("cfg-apikey").value.trim(),
      model: $("cfg-model").value.trim(),
    };
    localStorage.setItem("khmer_ai_config", JSON.stringify(state.aiConfig));
    refreshStatusPill();
    $("settings-modal").classList.add("hidden");
  });
}

function bindTelegramBot() {
  async function loadTgStatus() {
    const banner = $("tg-status-banner");
    try {
      const resp = await apiFetch("/api/telegram/status");
      const data = await safeJson(resp);
      if (data.running && data.bot_username) {
        banner.textContent = `កំពុងដំណើរការ Online៖ @${data.bot_username} (អ្នកប្រើអនុញ្ញាត៖ ${data.allowed_users_count})`;
        banner.style.borderColor = "#10b981";
      } else if (data.configured) {
        banner.textContent = `បានកំណត់ Token (${data.token_masked}) ប៉ុន្តែមិនទាន់បើកដំណើរការ${data.last_error ? " — " + data.last_error : ""}`;
      } else {
        banner.textContent = "មិនទាន់បានភ្ជាប់ Telegram Bot នៅឡើយទេ — សូមបញ្ចូល Token ពី @BotFather ខាងក្រោម!";
      }
    } catch {
      banner.textContent = "មិនអាចផ្ទុកស្ថានភាព Telegram Bot បានទេ។";
    }
  }

  $("btn-open-telegram").addEventListener("click", () => {
    $("telegram-modal").classList.remove("hidden");
    loadTgStatus();
  });
  $("btn-close-telegram").addEventListener("click", () => $("telegram-modal").classList.add("hidden"));

  $("btn-save-telegram").addEventListener("click", async () => {
    const tok = $("tg-bot-token").value.trim();
    const banner = $("tg-status-banner");
    banner.textContent = "កំពុងផ្ទៀងផ្ទាត់ Token ជាមួយ Telegram...";
    try {
      const resp = await apiFetch("/api/telegram/configure", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ bot_token: tok || null, enabled: true, ai_config: state.aiConfig }),
      });
      const data = await safeJson(resp);
      banner.textContent = data.message_km || "បានរក្សាទុក!";
      if (data.ok) {
        $("tg-bot-token").value = "";
        alert(data.message_km);
      }
    } catch (err) {
      banner.textContent = err.message;
    }
  });

  $("btn-stop-telegram").addEventListener("click", async () => {
    const resp = await apiFetch("/api/telegram/configure", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ enabled: false }),
    });
    const data = await safeJson(resp);
    $("tg-status-banner").textContent = data.message_km || "បានបិទ Bot";
  });
}

function bindHistory() {
  $("btn-open-history").addEventListener("click", async () => {
    $("history-modal").classList.remove("hidden");
    const box = $("history-list");
    box.innerHTML = '<p class="muted">កំពុងផ្ទុកប្រវត្តិឯកសារ...</p>';
    try {
      const resp = await apiFetch("/api/history");
      const data = await safeJson(resp);
      if (!data.files || !data.files.length) {
        box.innerHTML = '<p class="muted">មិនទាន់មានឯកសារបង្កើតថ្មីនៅឡើយទេ។</p>';
        return;
      }
      box.innerHTML = "";
      data.files.forEach((f) => {
        const row = document.createElement("div");
        row.className = "history-item";
        const tokParam = state.authToken ? `?token=${encodeURIComponent(state.authToken)}` : "";
        row.innerHTML = `
          <div style="min-width:0;">
            <div style="font-size:0.84rem;word-break:break-word;"><strong>${escapeHtml(f.filename)}</strong></div>
            <div class="history-meta">${f.ext.toUpperCase()} • ${f.created_at} • ${f.size_kb} KB</div>
          </div>
          <div style="display:flex;gap:6px;flex-shrink:0;">
            <a class="btn-mini" href="${f.download_url}${tokParam}" download="${escapeHtml(f.filename)}">ទាញយក</a>
            <button class="btn-mini" data-del="${escapeHtml(f.filename)}">លុប</button>
          </div>
        `;
        row.querySelector("button[data-del]").addEventListener("click", async () => {
          await apiFetch(`/api/history/${encodeURIComponent(f.filename)}`, { method: "DELETE" });
          row.remove();
        });
        box.appendChild(row);
      });
    } catch (err) {
      box.innerHTML = `<p class="error-text">${escapeHtml(err.message)}</p>`;
    }
  });
  $("btn-close-history").addEventListener("click", () => $("history-modal").classList.add("hidden"));
}

function refreshStatusPill() {
  const pill = $("ai-status-pill");
  const prov = state.aiConfig.provider || "free_auto";
  const hasKey = prov === "ollama" || (state.aiConfig.api_key && state.aiConfig.api_key.length > 6);
  const label = (prov === "free_auto" || prov === "pollinations" || !hasKey)
    ? "Free AI + Khmer OCR"
    : `AI Live (${prov.toUpperCase()})`;
  pill.innerHTML = `<span class="status-dot"></span>${label}`;
}

function setLoading(on, msg = "កំពុងដំណើរការ...") {
  $("loading-msg").textContent = msg;
  $("loading-box").classList.toggle("hidden", !on);
  $("empty-preview").classList.add("hidden");
  clearInterval(state.timerInterval);
  if (on) {
    let sec = 0;
    $("loading-timer").textContent = "0 វិនាទី";
    state.timerInterval = setInterval(() => {
      sec++;
      $("loading-timer").textContent = `${sec} វិនាទី — សូមរង់ចាំបន្តិច...`;
    }, 1000);
    $("result-area").classList.add("hidden");
    $("rich-result-area").classList.add("hidden");
    $("btn-download").classList.add("hidden");
  }
}

function bindForms() {
  // Unified Auto-AI Slides (Teaching + Presentation)
  $("form-slides").addEventListener("submit", async (e) => {
    e.preventDefault();
    const fd = new FormData();
    fd.append("topic", "");
    fd.append("source_text", $("slide-source-text").value.trim());
    fd.append("mode", "auto");
    fd.append("slide_count", "0");
    fd.append("theme_id", state.selectedTheme);
    fd.append("custom_template_id", $("custom-template-select").value);
    fd.append("audience", "");
    fd.append("domain", "auto");
    fd.append("animation_style", "auto");
    fd.append("include_animations", "true");
    fd.append("include_mascot", "true");
    fd.append("include_animated_visuals", "true");
    fd.append("include_khmer_motifs", "true");
    fd.append("include_diagrams", "true");
    fd.append("include_images", "true");
    fd.append("include_speaker_notes", "true");
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));
    const f = $("slide-file").files[0];
    if (f) fd.append("file", f);

    setLoading(true, "Auto-AI កំពុងវិភាគឯកសារ រៀបចំស្លាយ, 1,382+ រូបភាពមានចលនា, ដ្យាក្រាម 15 ប្រភេទ...");
    try {
      const resp = await apiFetch("/api/slides/generate", { method: "POST", body: fd });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "បង្កើតស្លាយមិនបានជោគជ័យ");
      showResult(data);
    } catch (err) {
      setLoading(false);
      alert(err.message);
    }
  });

  // Module 3: Khmer PDF -> Word
  $("form-pdf2docx").addEventListener("submit", async (e) => {
    e.preventDefault();
    const f = $("pdf2docx-file").files[0];
    if (!f) return alert("សូមជ្រើសរើសឯកសារ PDF ភាសាខ្មែរជាមុនសិន!");
    const fd = new FormData();
    fd.append("file", f);
    fd.append("force_ocr", $("opt-force-ocr").checked ? "true" : "false");
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));

    setLoading(true, "កំពុងបំលែង PDF ខ្មែរទៅ Word (300 DPI Khmer OCR + រូបភាព + តារាង)...");
    try {
      const resp = await apiFetch("/api/convert/pdf-to-docx", { method: "POST", body: fd });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "បំលែង PDF ទៅ Word មិនបានជោគជ័យ");
      showResult(data);
    } catch (err) {
      setLoading(false);
      alert(err.message);
    }
  });

  // Module 4: English PDF -> Khmer Word
  $("form-pdfen2docx").addEventListener("submit", async (e) => {
    e.preventDefault();
    const f = $("pdfen2docx-file").files[0];
    if (!f) return alert("សូមជ្រើសរើសឯកសារ PDF ភាសាអង់គ្លេសជាមុនសិន!");
    const fd = new FormData();
    fd.append("file", f);
    fd.append("domain", $("docx-domain").value);
    fd.append("keep_technical_terms", $("opt-docx-keep-terms").checked ? "true" : "false");
    fd.append("high_accuracy_polish", $("opt-docx-3pass").checked ? "true" : "false");
    fd.append("bilingual_review", $("opt-docx-bilingual").checked ? "true" : "false");
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));

    setLoading(true, "កំពុងបកប្រែ ៣ ដំណាក់កាល (Glossary + បរិបទ + កែលម្អឃ្លាខ្មែរ) → Word (.docx)...");
    try {
      const resp = await apiFetch("/api/convert/pdf-en-to-docx-km", { method: "POST", body: fd });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "បំលែង PDF អង់គ្លេសទៅ Word ខ្មែរមិនបានជោគជ័យ");
      showResult(data);
    } catch (err) {
      setLoading(false);
      alert(err.message);
    }
  });

  // Module 5: English PDF -> Khmer PPTX
  $("form-pdf2pptx").addEventListener("submit", async (e) => {
    e.preventDefault();
    const f = $("pdf2pptx-file").files[0];
    if (!f) return alert("សូមជ្រើសរើសឯកសារ PDF ភាសាអង់គ្លេសជាមុនសិន!");
    const fd = new FormData();
    fd.append("file", f);
    fd.append("domain", $("pptx-domain").value);
    fd.append("keep_technical_terms", $("opt-keep-terms").checked ? "true" : "false");
    fd.append("high_accuracy_polish", $("opt-pptx-3pass").checked ? "true" : "false");
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));

    setLoading(true, "កំពុងបកប្រែ ៣ ដំណាក់កាល → PowerPoint ខ្មែរ (.pptx)...");
    try {
      const resp = await apiFetch("/api/convert/pdf-en-to-pptx-km", { method: "POST", body: fd });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "បំលែង PDF អង់គ្លេសទៅ PPTX ខ្មែរមិនបានជោគជ័យ");
      showResult(data);
    } catch (err) {
      setLoading(false);
      alert(err.message);
    }
  });

  // Module 6: CV & Cover Letter (Parallel fast generation!)
  $("form-cv").addEventListener("submit", async (e) => {
    e.preventDefault();
    const fd = new FormData();
    fd.append("full_name", $("cv-name").value.trim());
    fd.append("job_title", $("cv-title").value.trim());
    fd.append("target_organization", $("cv-target-org").value.trim());
    fd.append("recipient_name", $("cv-recipient-name").value.trim());
    fd.append("email", $("cv-email").value.trim());
    fd.append("phone", $("cv-phone").value.trim());
    fd.append("address", $("cv-address").value.trim());
    fd.append("linkedin_or_web", $("cv-web").value.trim());
    fd.append("summary_text", $("cv-summary").value.trim());
    fd.append("experience_text", $("cv-experience").value.trim());
    fd.append("education_text", $("cv-education").value.trim());
    fd.append("skills_text", $("cv-skills").value.trim());
    fd.append("languages_text", $("cv-languages").value.trim());
    fd.append("certifications_text", $("cv-certs").value.trim());
    fd.append("references_text", $("cv-refs").value.trim());
    fd.append("language", $("cv-language").value);
    fd.append("template_id", state.selectedCvTemplate);
    fd.append("font_en", $("cv-font-en").value);
    fd.append("font_km", $("cv-font-km").value);
    if ($("cv-use-custom-color").checked) {
      fd.append("custom_primary", $("cv-custom-primary").value);
      fd.append("custom_secondary", $("cv-custom-secondary").value);
    }
    fd.append("include_cover_letter", $("opt-cv-cover").checked ? "true" : "false");
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));
    const photo = $("cv-photo").files[0];
    if (photo) fd.append("photo", photo);

    setLoading(true, "កំពុងបង្កើត CV & Cover Letter ស្តង់ដារ Canva/អន្តរជាតិ...");
    try {
      const resp = await apiFetch("/api/cv/generate", { method: "POST", body: fd });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "បង្កើត CV មិនបានជោគជ័យ");
      showResult(data);
    } catch (err) {
      setLoading(false);
      alert(err.message);
    }
  });

  // Module 7A: Diplomatic & Official Email Generator (Full Header + Signature!)
  $("form-email-compose").addEventListener("submit", async (e) => {
    e.preventDefault();
    const fd = new FormData();
    fd.append("recipient_type", $("em-rec-type").value);
    fd.append("scope", $("em-scope").value);
    fd.append("purpose", $("em-purpose").value);
    fd.append("tone", $("em-tone").value);
    fd.append("recipient_name", $("em-rec-name").value.trim());
    fd.append("recipient_org", $("em-rec-org").value.trim());
    fd.append("event_or_topic", $("em-topic").value.trim());
    fd.append("event_date_location", $("em-date-loc").value.trim());
    fd.append("sender_name", $("em-sender-name").value.trim());
    fd.append("sender_title", $("em-sender-title").value.trim());
    fd.append("sender_org", $("em-sender-org").value.trim());
    fd.append("sender_email", $("em-sender-email").value.trim());
    fd.append("sender_phone", $("em-sender-phone").value.trim());
    fd.append("extra_details", $("em-extra").value.trim());
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));

    setLoading(true, "កំពុងសរសេរ E-mail ការទូតពេញទម្រង់ (ក្បាល + ខ្លឹមសារ + Signature) និងបកប្រែខ្មែរ...");
    try {
      const resp = await apiFetch("/api/email/generate", { method: "POST", body: fd });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "បង្កើត E-mail មិនបានជោគជ័យ");
      showEmailResult(data);
    } catch (err) {
      setLoading(false);
      alert(err.message);
    }
  });

  // Module 7B: Translate Incoming Email & Draft Diplomatic Reply
  $("form-email-translate").addEventListener("submit", async (e) => {
    e.preventDefault();
    const incoming = $("em-incoming").value.trim();
    if (!incoming) return alert("សូមបិទភ្ជាប់ខ្លឹមសារ E-mail ដែលបងទទួលបានជាមុនសិន!");
    const fd = new FormData();
    fd.append("incoming_email_text", incoming);
    fd.append("reply_intent", $("em-reply-intent").value.trim());
    fd.append("tone", $("em-tone").value);
    fd.append("sender_name", $("em-reply-sender").value.trim());
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));

    setLoading(true, "កំពុងបកប្រែ E-mail ជាភាសាខ្មែរ និងព្រាងសារឆ្លើយតបការទូត...");
    try {
      const resp = await apiFetch("/api/email/translate-reply", { method: "POST", body: fd });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "បកប្រែ E-mail មិនបានជោគជ័យ");
      showEmailResult(data);
    } catch (err) {
      setLoading(false);
      alert(err.message);
    }
  });

  // Live exam page/speed estimate for Dedicated Exam Studio!
  const updateExamEstimate = () => {
    const useMcq = $("ex-part-mcq").checked;
    const useApp = $("ex-part-applied").checked;
    const useCase = $("ex-part-case").checked;
    const nMcq = useMcq ? Math.max(1, Math.min(200, parseInt($("ex-mcq-count").value || "10", 10))) : 0;
    const nApp = useApp ? Math.max(1, Math.min(60, parseInt($("ex-applied-count").value || "4", 10))) : 0;
    const nCase = useCase ? Math.max(1, Math.min(15, parseInt($("ex-case-count").value || "1", 10))) : 0;
    $("ex-mcq-count").disabled = !useMcq;
    $("ex-applied-count").disabled = !useApp;
    $("ex-case-count").disabled = !useCase;
    const total = nMcq + nApp + nCase;
    const estPages = Math.max(1, Math.round(nMcq * 0.22 + nApp * 0.75 + nCase * 2.2));
    $("ex-exam-estimate").textContent =
      total === 0
        ? "សូមធីកជ្រើសរើសយ៉ាងហោចណាស់ ១ ផ្នែក!"
        : `ប៉ាន់ស្មាន៖ សរុប ${total} សំណួរ/ករណី • ប្រមាណ ${estPages}–${estPages + 3} ទំព័រ A4 (វិញ្ញាសា + កំណែចម្លើយពេញលេញ Export ជា Word .docx)`;
  };
  ["ex-part-mcq", "ex-part-applied", "ex-part-case", "ex-mcq-count", "ex-applied-count", "ex-case-count"].forEach((id) => {
    $(id).addEventListener("change", updateExamEstimate);
    $(id).addEventListener("input", updateExamEstimate);
  });
  updateExamEstimate();

  async function submitEditorAction(fd, loadingMsg) {
    setLoading(true, loadingMsg);
    try {
      const resp = await apiFetch("/api/editor/run", { method: "POST", body: fd });
      const data = await safeJson(resp);
      if (!resp.ok) throw new Error(data.detail || "ដំណើរការមិនបានជោគជ័យ");
      showEditorResult(data);
    } catch (err) {
      setLoading(false);
      alert(err.message);
    }
  }

  // Module 8A: Proofreader & Broken Khmer Repair
  $("form-proofread").addEventListener("submit", async (e) => {
    e.preventDefault();
    const txt = $("pr-text").value.trim();
    const f = $("pr-file").files[0];
    if (!txt && !f) return alert("សូមបិទភ្ជាប់អត្ថបទ ឬបញ្ចូលឯកសារ Word/PDF ជាមុនសិន!");
    const fd = new FormData();
    fd.append("action", $("pr-mode").value);
    fd.append("input_text", txt);
    fd.append("target_language", $("pr-lang").value);
    fd.append("tone", $("pr-tone").value);
    fd.append("custom_prompt", $("pr-custom-prompt").value.trim());
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));
    if (f) fd.append("file", f);
    await submitEditorAction(fd, "កំពុងត្រួតពិនិត្យអក្ខរាវិរុទ្ធ និងសម្រួលខ្លឹមសារគ្រប់ទំព័រ...");
  });

  // Module 8B: Deep Unlimited Document / Law / Book Summarizer
  $("form-summarize").addEventListener("submit", async (e) => {
    e.preventDefault();
    const txt = $("sum-text").value.trim();
    const f = $("sum-file").files[0];
    if (!txt && !f) return alert("សូមបិទភ្ជាប់អត្ថបទ ឬបញ្ចូលឯកសារ Word/PDF ជាមុនសិន!");
    const fd = new FormData();
    fd.append("action", "summarize_doc");
    fd.append("input_text", txt);
    fd.append("doc_category", $("sum-doc-category").value);
    fd.append("target_language", $("sum-lang").value);
    fd.append("custom_prompt", $("sum-custom-prompt").value.trim());
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));
    if (f) fd.append("file", f);
    await submitEditorAction(fd, "កំពុងវិភាគ និងសង្ខេបឯកសារវិជ្ជាជីវៈពេញលេញ...");
  });

  // Module 8C: Selective High-Rigor 3-Part Exam Studio
  $("form-exam").addEventListener("submit", async (e) => {
    e.preventDefault();
    const txt = $("ex-text").value.trim();
    const f = $("ex-file").files[0];
    if (!txt && !f) return alert("សូមបិទភ្ជាប់អត្ថបទមេរៀន ឬបញ្ចូលឯកសារ Word/PDF ជាមុនសិន!");
    const examParts = [];
    if ($("ex-part-mcq").checked) examParts.push("mcq");
    if ($("ex-part-applied").checked) examParts.push("applied");
    if ($("ex-part-case").checked) examParts.push("case_study");
    if (examParts.length === 0) {
      return alert("សូមជ្រើសរើសយ៉ាងហោចណាស់ ១ ផ្នែកនៃវិញ្ញាសា (ពហុចម្លើយ, អនុវត្ត, ឬករណីសិក្សា)!");
    }
    const fd = new FormData();
    fd.append("action", "exam_from_lesson");
    fd.append("input_text", txt);
    fd.append("target_language", $("ex-lang").value);
    fd.append("custom_prompt", $("ex-custom-prompt").value.trim());
    fd.append("exam_difficulty", "hard_only");
    fd.append("exam_parts", examParts.join(","));
    fd.append("mcq_count", String(Math.max(1, Math.min(200, parseInt($("ex-mcq-count").value || "10", 10)))));
    fd.append("applied_count", String(Math.max(1, Math.min(60, parseInt($("ex-applied-count").value || "4", 10)))));
    fd.append("case_study_count", String(Math.max(1, Math.min(15, parseInt($("ex-case-count").value || "1", 10)))));
    const appTypes = [];
    if ($("ex-app-lesson").checked) appTypes.push("lesson");
    if ($("ex-app-compare").checked) appTypes.push("compare");
    if ($("ex-app-analyze").checked) appTypes.push("analyze");
    if ($("ex-app-explain").checked) appTypes.push("explain");
    fd.append("applied_types", appTypes.join(",") || "lesson,compare,analyze,explain");
    fd.append("ai_config_json", JSON.stringify(state.aiConfig));
    if (f) fd.append("file", f);
    await submitEditorAction(fd, "កំពុងរៀបចំវិញ្ញាសាប្រឡងកម្រិតវិភាគស៊ីជម្រៅ + កំណែចម្លើយ Word (.docx)...");
  });
}

async function copyTextFeedback(btn, text) {
  try {
    await navigator.clipboard.writeText(text);
    const orig = btn.textContent;
    btn.textContent = "បានចម្លង!";
    setTimeout(() => { btn.textContent = orig; }, 1600);
  } catch {
    alert("សូមចម្លងអត្ថបទដោយដៃ។");
  }
}

function setDownloadLink(url, filename) {
  const tokParam = state.authToken ? `?token=${encodeURIComponent(state.authToken)}` : "";
  const dl = $("btn-download");
  dl.href = `${url}${tokParam}`;
  dl.download = filename;
  dl.textContent = `ទាញយក (${filename})`;
  dl.classList.remove("hidden");
}

function showEmailResult(data) {
  setLoading(false);
  $("result-area").classList.add("hidden");
  $("rich-result-area").classList.remove("hidden");
  setDownloadLink(data.download_url, data.filename);

  $("rich-summary").textContent = data.summary_km;
  $("preview-subtitle").textContent = "E-mail ពេញទម្រង់ស្តង់ដារការទូត-ផ្លូវការ — អាចចម្លង ផ្ញើផ្ទាល់ ឬទាញយក Word (.docx)";

  const box = $("rich-cards-container");
  box.innerHTML = "";

  if (data.translated_km) {
    const trCard = document.createElement("div");
    trCard.className = "doc-preview-card";
    const pts = (data.key_points_km || []).length
      ? `<div class="doc-preview-meta"><strong>សង្ខេបចំណុចសំខាន់នៃ E-mail៖</strong>${data.key_points_km.map((p) => `<div>• ${escapeHtml(p)}</div>`).join("")}</div>`
      : "";
    trCard.innerHTML = `
      <div class="doc-preview-hdr">
        <strong>ការបកប្រែ E-mail ដែលទទួលបាន (ខ្មែរ ១០០%)</strong>
        <button type="button" class="btn-action-sm alt" id="btn-cp-inc">ចម្លងការបកប្រែ</button>
      </div>
      ${pts}
      <div class="doc-preview-body">${escapeHtml(data.translated_km)}</div>
    `;
    trCard.querySelector("#btn-cp-inc").addEventListener("click", (ev) => copyTextFeedback(ev.target, data.translated_km));
    box.appendChild(trCard);
  }

  const mailtoUrl = `mailto:?subject=${encodeURIComponent(data.subject_en || "")}&body=${encodeURIComponent(data.body_en || "")}`;
  const enCard = document.createElement("div");
  enCard.className = "doc-preview-card";
  enCard.innerHTML = `
    <div class="doc-preview-hdr">
      <strong>English Version (Diplomatic / Official Standard)</strong>
      <div style="display:flex;gap:6px;flex-wrap:wrap;">
        <button type="button" class="btn-action-sm alt" data-cp="subj_en">ចម្លង Subject</button>
        <button type="button" class="btn-action-sm" data-cp="body_en">ចម្លងទាំងអស់</button>
        <a class="btn-action-sm alt" href="${mailtoUrl}">បើកផ្ញើ E-mail</a>
      </div>
    </div>
    <div class="doc-preview-meta">
      ${data.to_en ? `<div><strong>To:</strong> ${escapeHtml(data.to_en)}</div>` : ""}
      <div><strong>Subject:</strong> ${escapeHtml(data.subject_en)}</div>
    </div>
    <div class="doc-preview-body">${escapeHtml(data.body_en)}</div>
  `;
  enCard.querySelector('[data-cp="subj_en"]').addEventListener("click", (ev) => copyTextFeedback(ev.target, data.subject_en || ""));
  enCard.querySelector('[data-cp="body_en"]').addEventListener("click", (ev) => copyTextFeedback(ev.target, `Subject: ${data.subject_en}\n\n${data.body_en}`));
  box.appendChild(enCard);

  const kmCard = document.createElement("div");
  kmCard.className = "doc-preview-card";
  kmCard.innerHTML = `
    <div class="doc-preview-hdr">
      <strong>កំណែភាសាខ្មែរ (បកប្រែត្រឹមត្រូវ ១០០% តាមស្តង់ដារការទូត-ផ្លូវការ)</strong>
      <button type="button" class="btn-action-sm" data-cp="body_km">ចម្លងភាសាខ្មែរ</button>
    </div>
    <div class="doc-preview-meta">
      ${data.to_km ? `<div><strong>គោរពជូន៖</strong> ${escapeHtml(data.to_km)}</div>` : ""}
      <div><strong>កម្មវត្ថុ៖</strong> ${escapeHtml(data.subject_km)}</div>
    </div>
    <div class="doc-preview-body">${escapeHtml(data.body_km)}</div>
  `;
  kmCard.querySelector('[data-cp="body_km"]').addEventListener("click", (ev) => copyTextFeedback(ev.target, `កម្មវត្ថុ៖ ${data.subject_km}\n\n${data.body_km}`));
  box.appendChild(kmCard);

  if (data.protocol_tips_km && data.protocol_tips_km.length) {
    const tip = document.createElement("div");
    tip.className = "speaker-note";
    tip.innerHTML = `<strong>គន្លឹះពិធីការការទូត៖</strong><br/>${data.protocol_tips_km.map((t) => "• " + escapeHtml(t)).join("<br/>")}`;
    box.appendChild(tip);
  }
}

function showEditorResult(data) {
  setLoading(false);
  $("result-area").classList.add("hidden");
  $("rich-result-area").classList.remove("hidden");
  setDownloadLink(data.download_url, data.filename);

  $("rich-summary").textContent = data.summary_km;
  $("preview-subtitle").textContent = `ឯកសាររួចរាល់៖ ${data.filename}`;

  const box = $("rich-cards-container");
  box.innerHTML = "";

  const mainCard = document.createElement("div");
  mainCard.className = "doc-preview-card";
  mainCard.innerHTML = `
    <div class="doc-preview-hdr">
      <strong>${escapeHtml(data.title)}</strong>
      <button type="button" class="btn-action-sm" id="btn-cp-ed">ចម្លងអត្ថបទទាំងអស់</button>
    </div>
    <div class="doc-preview-body">${escapeHtml(data.result_text)}</div>
  `;
  mainCard.querySelector("#btn-cp-ed").addEventListener("click", (ev) => copyTextFeedback(ev.target, data.result_text || ""));
  box.appendChild(mainCard);

  // Evidence-backed Proofreader Verification Table (shows WHY every word/phrase was fixed!)
  if (data.corrections && data.corrections.length) {
    const corrCard = document.createElement("div");
    corrCard.className = "doc-preview-card";
    const rowsHtml = data.corrections
      .map(
        (c, i) =>
          `<tr>
            <td style="text-align:center;">${i + 1}</td>
            <td style="color:#b91c1c;text-decoration:line-through;">${escapeHtml(c.original)}</td>
            <td style="color:#047857;font-weight:700;">${escapeHtml(c.corrected)}</td>
            <td>${escapeHtml(c.error_type)}</td>
            <td>${escapeHtml(c.evidence)}</td>
          </tr>`
      )
      .join("");
    corrCard.innerHTML = `
      <div class="doc-preview-hdr">
        <strong>តារាងផ្ទៀងផ្ទាត់ភស្តុតាងពាក្យខុស-ត្រូវ (${data.corrections.length} ចំណុច)</strong>
      </div>
      <div style="padding:10px 12px;overflow-x:auto;">
        <table class="stage-table">
          <thead><tr><th>#</th><th>ពាក្យ/ឃ្លាដើម</th><th>កំណែត្រឹមត្រូវ</th><th>ប្រភេទ</th><th>ភស្តុតាងយោង (ជួនណាត/វេយ្យាករណ៍)</th></tr></thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>
    `;
    box.appendChild(corrCard);
  } else if (data.action === "proofread_polish") {
    const infoCard = document.createElement("div");
    infoCard.className = "speaker-note";
    infoCard.textContent = `បានត្រួតពិនិត្យអក្ខរាវិរុទ្ធ និងខ្លឹមសារចំនួន ${(data.checked_chars || 0).toLocaleString()} តួអក្សរពេញលេញ — មិនរកឃើញកំហុសដែលត្រូវកែបន្ថែមទេ (សូមពិនិត្យចំណុចគន្លឹះខាងក្រោមសម្រាប់ព័ត៌មាន AI)។`;
    box.appendChild(infoCard);
  }

  // Separate Teacher Answer Key Card for 3-Part Exam Generator!
  if (data.answer_key_text && data.answer_key_text.trim()) {
    const ansCard = document.createElement("div");
    ansCard.className = "doc-preview-card";
    ansCard.innerHTML = `
      <div class="doc-preview-hdr">
        <strong>កំណែចម្លើយលម្អិត (ពហុចម្លើយ + អនុវត្តខ្លី/វែង + ករណីសិក្សា ៥ ជំហាន)</strong>
        <button type="button" class="btn-action-sm alt" id="btn-cp-ans">ចម្លងកំណែចម្លើយ</button>
      </div>
      <div class="doc-preview-body">${escapeHtml(data.answer_key_text)}</div>
    `;
    ansCard.querySelector("#btn-cp-ans").addEventListener("click", (ev) => copyTextFeedback(ev.target, data.answer_key_text));
    box.appendChild(ansCard);
  }

  if (data.highlights && data.highlights.length) {
    const hlCard = document.createElement("div");
    hlCard.className = "doc-preview-card";
    hlCard.innerHTML = `
      <div class="doc-preview-hdr"><strong>ចំណុចគន្លឹះសង្ខេប</strong></div>
      <div class="doc-preview-body">${data.highlights.map((h) => "• " + escapeHtml(h)).join("\n")}</div>
    `;
    box.appendChild(hlCard);
  }
}

function showResult(report) {
  setLoading(false);
  $("rich-result-area").classList.add("hidden");
  $("result-area").classList.remove("hidden");
  setDownloadLink(report.download_url, report.filename);

  $("result-summary").textContent = report.summary_km;
  $("preview-subtitle").textContent = `ឯកសាររួចរាល់៖ ${report.filename}`;

  const warnBox = $("result-warnings");
  if (report.warnings && report.warnings.length > 0) {
    warnBox.textContent = report.warnings.join(" ");
    warnBox.classList.remove("hidden");
  } else {
    warnBox.classList.add("hidden");
  }

  $("result-stats").innerHTML = `
    <div class="stat-chip"><div class="stat-val">${report.pages_processed}</div><div class="stat-lbl">ទំព័រ/ស្លាយ</div></div>
    <div class="stat-chip"><div class="stat-val">${report.tables_preserved}</div><div class="stat-lbl">តារាង</div></div>
    <div class="stat-chip"><div class="stat-val">${report.images_preserved}</div><div class="stat-lbl">រូបភាព/Visual</div></div>
    <div class="stat-chip"><div class="stat-val">${Math.round(report.khmer_quality_score * 100)}%</div><div class="stat-lbl">គុណភាពអក្សរខ្មែរ</div></div>
  `;

  state.previewSlides = report.preview_slides || [];
  state.currentSlideIdx = 0;
  renderCurrentSlide();
}

function bindSlideControls() {
  $("btn-prev-slide").addEventListener("click", () => {
    if (state.currentSlideIdx > 0) {
      state.currentSlideIdx--;
      renderCurrentSlide();
    }
  });
  $("btn-next-slide").addEventListener("click", () => {
    if (state.currentSlideIdx < state.previewSlides.length - 1) {
      state.currentSlideIdx++;
      renderCurrentSlide();
    }
  });
  const cpAll = $("btn-copy-preview-all");
  if (cpAll) {
    cpAll.addEventListener("click", (ev) => {
      const lines = (state.previewSlides || []).map((s) => {
        const parts = [`=== ${s.title || ""} ===`];
        if (s.subtitle) parts.push(s.subtitle);
        if (s.bullets && s.bullets.length) parts.push(...s.bullets);
        if (s.workflow_steps && s.workflow_steps.length) {
          parts.push(...s.workflow_steps.map((w, i) => `${i + 1}. ${w.title}: ${w.description}`));
        }
        return parts.join("\n");
      });
      copyTextFeedback(ev.target, lines.join("\n\n"));
    });
  }
}

function escapeHtml(s) {
  return String(s || "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function renderCurrentSlide() {
  const stage = $("slide-stage");
  if (!state.previewSlides.length) {
    stage.innerHTML = "<p>គ្មានទិន្នន័យមើលជាមុនទេ។</p>";
    return;
  }
  const s = state.previewSlides[state.currentSlideIdx];
  $("slide-counter").textContent = `${state.currentSlideIdx + 1} / ${state.previewSlides.length}`;
  stage.className = "slide-stage" + (s.layout_type === "cover" ? " cover" : "");

  let bodyHtml = "";
  if (s.workflow_steps && s.workflow_steps.length) {
    bodyHtml += `<div class="stage-workflow">${s.workflow_steps
      .map((st, idx) => `<div class="wf-step"><strong>${idx + 1}. ${escapeHtml(st.title)}</strong><span>${escapeHtml(st.description)}</span></div>`)
      .join("")}</div>`;
  } else if (s.flowchart_nodes && s.flowchart_nodes.length) {
    bodyHtml += `<div class="stage-workflow">${s.flowchart_nodes
      .map((nd) => `<div class="wf-step"><strong>[${escapeHtml(nd.node_type.toUpperCase())}] ${escapeHtml(nd.label)}</strong></div>`)
      .join("")}</div>`;
  } else if (s.comparison_columns && s.comparison_columns.length) {
    bodyHtml += `<div class="stage-workflow">${s.comparison_columns
      .map((col) => `<div class="wf-step"><strong>${escapeHtml(col.title)}</strong>${col.points.map((p) => `<div>• ${escapeHtml(p)}</div>`).join("")}</div>`)
      .join("")}</div>`;
  } else if (s.table && (s.table.headers?.length || s.table.rows?.length)) {
    const hdr = s.table.headers?.length ? `<thead><tr>${s.table.headers.map((h) => `<th>${escapeHtml(h)}</th>`).join("")}</tr></thead>` : "";
    const rows = (s.table.rows || []).map((r) => `<tr>${r.map((c) => `<td>${escapeHtml(c)}</td>`).join("")}</tr>`).join("");
    bodyHtml += `<table class="stage-table">${hdr}<tbody>${rows}</tbody></table>`;
  } else if (s.chart && s.chart.categories?.length) {
    const maxV = Math.max(...s.chart.values, 1);
    bodyHtml += `<div class="stack" style="gap:6px;margin-top:8px;">${s.chart.categories
      .map((cat, i) => {
        const val = s.chart.values[i] || 0;
        const pct = Math.round((val / maxV) * 100);
        return `<div style="font-size:0.78rem;"><div>${escapeHtml(cat)} — <strong>${val}</strong></div><div style="height:10px;background:#e2e8f0;border-radius:6px;overflow:hidden;"><div style="width:${pct}%;height:100%;background:#0f2342;"></div></div></div>`;
      })
      .join("")}</div>`;
  } else if (s.layout_type === "kpi_cards" && s.bullets && s.bullets.length) {
    const kh = ["ក", "ខ", "គ", "ឃ", "ង"];
    bodyHtml += `<div class="stage-workflow">${s.bullets
      .slice(0, 5)
      .map((b, i) => `<div class="wf-step" style="border:1.5px dashed #0d7a86;text-align:center;"><div>${escapeHtml(b)}</div><div style="margin-top:6px;display:inline-block;padding:2px 10px;border-radius:999px;background:#0a2a72;color:#fff;font-weight:700;">${kh[i % 5]}</div></div>`)
      .join("")}</div>`;
  } else if (s.bullets && s.bullets.length) {
    bodyHtml += `<ul class="stage-bullets">${s.bullets.map((b) => `<li>${escapeHtml(b)}</li>`).join("")}</ul>`;
  }

  const animBadge = s.has_animation ? `<span class="stage-badge" style="background:#059669;margin-left:6px;">ANIMATED</span>` : "";
  stage.innerHTML = `
    <div>
      <span class="stage-badge">${escapeHtml(s.layout_type || "slide").toUpperCase()}</span>${animBadge}
      <div class="stage-title">${escapeHtml(s.title)}</div>
      ${s.subtitle ? `<div class="stage-sub">${escapeHtml(s.subtitle)}</div>` : ""}
      ${bodyHtml}
    </div>
    ${s.callout_text ? `<div style="margin-top:10px;padding:6px 10px;border-radius:8px;background:#fefce8;border:1px solid #fde68a;color:#854d0e;font-size:0.78rem;">${escapeHtml(s.callout_text)}</div>` : ""}
  `;

  const noteBox = $("speaker-note-box");
  if (s.teacher_note) {
    noteBox.textContent = "កំណត់ចំណាំអ្នកបង្រៀន/អ្នកបង្ហាញ៖ " + s.teacher_note;
    noteBox.classList.remove("hidden");
  } else {
    noteBox.classList.add("hidden");
  }
}

document.addEventListener("DOMContentLoaded", init);

function _tokenSuffix(hasQuery = false) {
  if (!state.authToken) return "";
  return `${hasQuery ? "&" : "?"}token=${encodeURIComponent(state.authToken)}`;
}

async function loadAnimationLibrary() {
  const label = $("anim-count-label");
  if (state.animAssets.length > 0) {
    renderAnimationLibrary();
    return;
  }
  if (label) label.textContent = "កំពុងទាញយកបញ្ជីរូបភាពមនុស្សមានចលនាពិត 1,321+ ម៉ូត...";
  try {
    const resp = await apiFetch(`/api/assets/catalog?category=all&color=${encodeURIComponent(state.animColor)}`);
    const data = await safeJson(resp);
    if (!resp.ok) throw new Error(data.detail || "Failed");
    state.animAssets = data.items || [];
    const catCounts = data.categories || {};
    document.querySelectorAll(".anim-fpill").forEach((pill) => {
      const catKey = pill.dataset.animcat;
      if (catKey === "all") {
        pill.textContent = `ទាំងអស់ (${data.all_total || state.animAssets.length})`;
      } else if (catCounts[catKey] !== undefined) {
        const baseTxt = pill.textContent.replace(/\s*\([\d,]+\)\s*$/, "").trim();
        pill.textContent = `${baseTxt} (${catCounts[catKey]})`;
      }
    });
    const btnFeatured = $("btn-dl-featured-anims");
    if (btnFeatured && catCounts.featured !== undefined) {
      btnFeatured.textContent = `⭐ 1-Click ទាញយក ${catCounts.featured} ម៉ូតពិសេសគ្មានស្រមោល (.ZIP)`;
    }
    const btnAll = $("btn-dl-all-anims");
    if (btnAll) {
      btnAll.textContent = `📦 1-Click ទាញយកទាំងអស់ ${data.all_total || state.animAssets.length} ម៉ូតមានចលនា (.ZIP)`;
    }
    renderAnimationLibrary();
  } catch (err) {
    if (label) label.textContent = "មិនអាចផ្ទុកឃ្លាំងរូបភាពមានចលនាបានទេ៖ " + (err.message || err);
  }
}

function openAnimLightbox(it) {
  const modal = $("anim-lightbox-modal");
  if (!modal) return;
  const colEnc = encodeURIComponent(state.animColor || "#0d7a86");
  const tokAnd = _tokenSuffix(true);
  const encId = encodeURIComponent(it.id);
  $("anim-lightbox-title").textContent = it.label_km || it.label_en;
  $("anim-lightbox-sub").textContent = `${it.label_en} • Motion: ${it.motion_type || "kinetic"}`;
  $("anim-lightbox-img").src = `/api/assets/preview/${encId}?color=${colEnc}&fmt=gif${tokAnd}`;
  $("anim-lb-dl-gif").href = `/api/assets/download/${encId}?color=${colEnc}${tokAnd}`;
  $("anim-lb-dl-hd").href = `/api/assets/download-hd/${encId}?color=${colEnc}${tokAnd}`;
  $("anim-lb-dl-svg").href = `/api/assets/download-svg/${encId}?color=${colEnc}${tokAnd}`;
  modal.classList.remove("hidden");
}

function renderAnimationLibrary() {
  const grid = $("anim-gallery-grid");
  const label = $("anim-count-label");
  const moreBtn = $("btn-anim-load-more");
  if (!grid) return;

  const q = (state.animSearch || "").trim().toLowerCase();
  const cat = state.animCategory || "featured";
  const filtered = (state.animAssets || []).filter((it) => {
    if (cat === "featured") {
      if (!it.featured) return false;
    } else if (cat === "human_gestures") {
      if (!(it.has_human || it.featured)) return false;
    } else if (cat !== "all" && it.category !== cat) {
      return false;
    }
    if (q) {
      return (
        it.id.toLowerCase().includes(q) ||
        it.label_km.toLowerCase().includes(q) ||
        it.label_en.toLowerCase().includes(q) ||
        it.category.toLowerCase().includes(q) ||
        (Array.isArray(it.tags) && it.tags.some((t) => String(t).toLowerCase().includes(q)))
      );
    }
    return true;
  });

  const showItems = filtered.slice(0, state.animLimit);
  if (label) {
    label.textContent = `បង្ហាញ ${showItems.length} នៃ ${filtered.length} រូបភាពមានចលនា (សរុប ${state.animAssets.length} ម៉ូតវិជ្ជាជីវៈ • ចុចលើរូបដើម្បីមើលចលនាធំ)`;
  }
  if (moreBtn) {
    moreBtn.classList.toggle("hidden", showItems.length >= filtered.length);
  }

  const colEnc = encodeURIComponent(state.animColor || "#0d7a86");
  const tokAnd = _tokenSuffix(true);
  grid.innerHTML = showItems
    .map((it) => {
      const encId = encodeURIComponent(it.id);
      const previewFmt = it.featured ? "gif" : "svg";
      const previewUrl = `/api/assets/preview/${encId}?color=${colEnc}&fmt=${previewFmt}${tokAnd}`;
      const pngUrl = `/api/assets/download-hd/${encId}?color=${colEnc}${tokAnd}`;
      const gifUrl = `/api/assets/download/${encId}?color=${colEnc}${tokAnd}`;
      const svgUrl = `/api/assets/download-svg/${encId}?color=${colEnc}${tokAnd}`;
      const badgeHtml = it.featured ? `<span class="anim-badge-studio">STUDIO GIF</span>` : "";
      return `
      <div class="anim-card">
        <div class="anim-gif-wrap" data-anim-id="${escapeHtml(it.id)}" title="ចុចដើម្បីមើលចលនាពេញទំហំ">
          ${badgeHtml}
          <img loading="lazy" src="${escapeHtml(previewUrl)}" alt="${escapeHtml(it.label_en)}" />
        </div>
        <div class="anim-card-title">${escapeHtml(it.label_km)}</div>
        <div class="anim-card-sub">${escapeHtml(it.label_en)}</div>
        <div class="anim-dl-actions">
          <a class="anim-dl-btn" href="${escapeHtml(gifUrl)}" download>GIF</a>
          <a class="anim-dl-btn hd" href="${escapeHtml(pngUrl)}" download>HD PNG</a>
          <a class="anim-dl-btn svg-btn" href="${escapeHtml(svgUrl)}" download>SVG</a>
        </div>
      </div>`;
    })
    .join("");

  grid.querySelectorAll(".anim-gif-wrap").forEach((wrap) => {
    wrap.addEventListener("click", () => {
      const aid = wrap.dataset.animId;
      const found = (state.animAssets || []).find((x) => x.id === aid);
      if (found) openAnimLightbox(found);
    });
  });
}

function bindAnimationLibrary() {
  document.querySelectorAll(".anim-fpill").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".anim-fpill").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.animCategory = btn.dataset.animcat || "featured";
      state.animLimit = 60;
      if (state.animAssets.length === 0) {
        loadAnimationLibrary();
      } else {
        renderAnimationLibrary();
      }
    });
  });

  document.querySelectorAll("#anim-color-swatches .swatch-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("#anim-color-swatches .swatch-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.animColor = btn.dataset.hex || "#0d7a86";
      renderAnimationLibrary();
    });
  });

  const searchEl = $("anim-search");
  if (searchEl) {
    searchEl.addEventListener("input", () => {
      state.animSearch = searchEl.value || "";
      state.animLimit = 60;
      renderAnimationLibrary();
    });
  }

  const moreBtn = $("btn-anim-load-more");
  if (moreBtn) {
    moreBtn.addEventListener("click", () => {
      state.animLimit += 120;
      renderAnimationLibrary();
    });
  }

  const closeLb = $("btn-close-anim-lightbox");
  const lbModal = $("anim-lightbox-modal");
  if (closeLb && lbModal) {
    closeLb.addEventListener("click", () => lbModal.classList.add("hidden"));
    lbModal.addEventListener("click", (e) => {
      if (e.target === lbModal) lbModal.classList.add("hidden");
    });
  }

  async function _triggerZipDownload(btn, catName, forcedFmt = "") {
    const origTxt = btn.textContent;
    const fmt = forcedFmt || ($("anim-zip-fmt") && $("anim-zip-fmt").value) || "gif";
    const colHex = state.animColor || "#0d7a86";
    const readyBox = $("anim-zip-ready-box");
    const readyMeta = $("anim-zip-ready-meta");
    const readyLink = $("anim-zip-ready-link");
    btn.disabled = true;
    btn.textContent = catName === "all" && fmt === "gif"
      ? "កំពុងរៀបចំកញ្ចប់ទាំង 1,321 ម៉ូតមានចលនា (.ZIP) — សូមរង់ចាំបន្តិច..."
      : "កំពុងវេចខ្ចប់ & ផ្ទៀងផ្ទាត់ឯកសារ .ZIP — សូមរង់ចាំ...";
    try {
      const resp = await apiFetch("/api/assets/prepare-zip", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ category: catName, fmt, color: colHex }),
      });
      const data = await safeJson(resp);
      if (!resp.ok || !data.download_url) throw new Error(data.detail || `HTTP ${resp.status}`);
      const tokSuffix = _tokenSuffix(data.download_url.includes("?"));
      const fullUrl = `${data.download_url}${tokSuffix}`;
      if (readyBox && readyMeta && readyLink) {
        readyMeta.textContent = `✅ រួចរាល់ 100%៖ ${data.file_count} រូបភាព (${data.size_mb} MB) • ឯកសារ ${data.filename}`;
        readyLink.href = fullUrl;
        readyLink.setAttribute("download", data.filename);
        readyBox.classList.remove("hidden");
      }
      const a = document.createElement("a");
      a.href = fullUrl;
      a.download = data.filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
    } catch (err) {
      alert("មានបញ្ហាទាញយក ZIP៖ " + (err.message || err));
    } finally {
      btn.disabled = false;
      btn.textContent = origTxt;
    }
  }

  const btnFeatured = $("btn-dl-featured-anims");
  if (btnFeatured) btnFeatured.addEventListener("click", () => _triggerZipDownload(btnFeatured, "featured", "gif"));
  const btnAll = $("btn-dl-all-anims");
  if (btnAll) btnAll.addEventListener("click", () => _triggerZipDownload(btnAll, "all"));
  const btnCat = $("btn-dl-cat-anims");
  if (btnCat) btnCat.addEventListener("click", () => _triggerZipDownload(btnCat, state.animCategory || "featured"));
}
