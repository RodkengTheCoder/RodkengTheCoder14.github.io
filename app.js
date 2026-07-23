(() => {
  "use strict";

  const BASE = Array.isArray(window.BASE_QUESTIONS) ? window.BASE_QUESTIONS : [];
  const TOTAL = 2000;
  const PAGE_SIZE = 20;
  const STORE_KEY = "excel-formula-lab-progress-v1";

  const CONTEXTS = [
    "ยอดขายหน้าร้าน", "คลังสินค้า", "ฝ่ายบุคคล", "บัญชีและการเงิน",
    "จัดซื้อ", "บริการลูกค้า", "การตลาด", "วางแผนการผลิต",
    "บริหารโครงการ", "ธุรกิจโรงแรม", "ขนส่งและโลจิสติกส์", "ร้านค้าออนไลน์",
    "วิเคราะห์ผู้บริหาร", "งานสำนักงานประจำวัน"
  ];

  const CATEGORIES = [
    { id:"sum", name:"รวมและนับ", icon:"∑", test:/^(SUM|SUMIF|SUMIFS|COUNT|COUNTA|COUNTBLANK|COUNTIF|COUNTIFS|SUBTOTAL|AGGREGATE)/ },
    { id:"logic", name:"ตรรกะและข้อผิดพลาด", icon:"◇", test:/^(IF|IFS|AND|OR|NOT|XOR|SWITCH|IFERROR|IFNA|ISERROR|ISNA)/ },
    { id:"lookup", name:"ค้นหาและอ้างอิง", icon:"⌕", test:/^(VLOOKUP|HLOOKUP|XLOOKUP|LOOKUP|INDEX|MATCH|XMATCH|OFFSET|INDIRECT|ADDRESS|CHOOSE|ROW|ROWS|COLUMN|COLUMNS)/ },
    { id:"text", name:"ข้อความและการจัดรูปแบบ", icon:"Aa", test:/^(LEFT|RIGHT|MID|LEN|TRIM|CLEAN|UPPER|LOWER|PROPER|CONCAT|CONCATENATE|TEXTJOIN|TEXT|VALUE|FIND|SEARCH|SUBSTITUTE|REPLACE|EXACT|REPT|CHAR|CODE)/ },
    { id:"date", name:"วันที่และเวลา", icon:"◷", test:/^(DATE|TODAY|NOW|YEAR|MONTH|DAY|HOUR|MINUTE|SECOND|WEEKDAY|WEEKNUM|ISOWEEKNUM|EOMONTH|EDATE|DATEDIF|NETWORKDAYS|WORKDAY|YEARFRAC|DAYS|TIME)/ },
    { id:"math", name:"คณิตศาสตร์", icon:"±", test:/^(ROUND|ROUNDUP|ROUNDDOWN|MROUND|CEILING|FLOOR|INT|TRUNC|MOD|ABS|POWER|SQRT|RAND|RANDBETWEEN|SUMPRODUCT|PRODUCT|GCD|LCM)/ },
    { id:"stats", name:"สถิติและวิเคราะห์", icon:"▥", test:/^(AVERAGE|AVERAGEIF|AVERAGEIFS|MAX|MIN|MEDIAN|MODE|LARGE|SMALL|RANK|PERCENTILE|QUARTILE|STDEV|VAR|CORREL|FORECAST|TREND)/ },
    { id:"dynamic", name:"สูตรสมัยใหม่ Microsoft 365", icon:"✦", test:/^(FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|TAKE|DROP|VSTACK|HSTACK|CHOOSECOLS|CHOOSEROWS|TOCOL|TOROW|WRAPROWS|WRAPCOLS|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|TEXTSPLIT|TEXTBEFORE|TEXTAFTER)/ },
    { id:"finance", name:"การเงินและธุรกิจ", icon:"฿", test:/^(PMT|PV|FV|NPV|XNPV|IRR|XIRR|RATE|NPER|IPMT|PPMT|SLN|DB|DDB)/ },
    { id:"info", name:"ข้อมูลและฟังก์ชันอื่น", icon:"i", test:/.*/ }
  ];

  const LEVEL_LABEL = { beginner:"พื้นฐาน", intermediate:"ปานกลาง", advanced:"ขั้นสูง" };
  const state = {
    page:1, search:"", difficulty:"all", status:"all",
    categories:new Set(CATEGORIES.map(c => c.id)),
    selected:new Set(), progress:{}, theme:"light",
    session:[], sessionIndex:0, sessionResults:[], practiceMode:"tiles",
    sessionSeen:new Set(),
    answerTokens:[], poolTokens:[]
  };

  function loadState() {
    try {
      const saved = JSON.parse(localStorage.getItem(STORE_KEY) || "{}");
      state.progress = saved.progress || {};
      state.theme = saved.theme || (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light");
    } catch (_) {}
    document.body.classList.toggle("dark", state.theme === "dark");
  }

  function saveState() {
    localStorage.setItem(STORE_KEY, JSON.stringify({ progress:state.progress, theme:state.theme }));
  }

  function shiftRows(text, offset) {
    return String(text || "").replace(/(\$?[A-Z]{1,3}\$?)(\d+)/g, (_, col, row) => col + (Number(row) + offset));
  }

  function categoryFor(fn) {
    const key = String(fn || "").toUpperCase().split(/[.(]/)[0];
    return CATEGORIES.find(c => c.test.test(key)) || CATEGORIES.at(-1);
  }

  function levelFor(q) {
    const fn = String(q.fn || "").toUpperCase();
    if (/^(SUM|AVERAGE|MAX|MIN|COUNT|COUNTA|LEFT|RIGHT|LEN|ROUND|TODAY|YEAR|MONTH|DAY)$/.test(fn) && q.tokens.length <= 5) return "beginner";
    if (q.tokens.length >= 10 || /^(LET|LAMBDA|SUMPRODUCT|INDEX|MATCH|FILTER|XLOOKUP|SUMIFS|COUNTIFS|NETWORKDAYS|WORKDAY|PMT|NPV|IRR)/.test(fn)) return "advanced";
    return "intermediate";
  }

  function buildQuestions() {
    if (!BASE.length) return [];
    return Array.from({ length:TOTAL }, (_, i) => {
      const source = BASE[i % BASE.length];
      const variant = Math.floor(i / BASE.length);
      const offset = variant * 3;
      const category = categoryFor(source.fn);
      const formula = shiftRows(source.f, offset);
      return {
        id:i + 1,
        fn:String(source.fn || "FORMULA"),
        formula,
        tokens:(source.tokens || [formula]).map(token => shiftRows(token, offset)),
        description:`สถานการณ์${CONTEXTS[variant % CONTEXTS.length]} — ${shiftRows(source.desc, offset)}`,
        guide:shiftRows(source.guide, offset),
        use:source.use || "ประยุกต์ใช้สูตร Excel กับงานจริง",
        version:source.tag || (/^(FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|TAKE|DROP|VSTACK|HSTACK|LET|LAMBDA|XLOOKUP|XMATCH)/.test(source.fn) ? "365" : "ทั่วไป"),
        category:category.id,
        categoryName:category.name,
        level:levelFor(source)
      };
    });
  }

  const QUESTIONS = buildQuestions();
  const byId = new Map(QUESTIONS.map(q => [q.id, q]));
  const $ = selector => document.querySelector(selector);
  const $$ = selector => [...document.querySelectorAll(selector)];

  function escapeHTML(value) {
    return String(value).replace(/[&<>"']/g, c => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;" })[c]);
  }

  function filteredQuestions() {
    const term = state.search.trim().toLocaleLowerCase("th");
    return QUESTIONS.filter(q => {
      const progress = state.progress[q.id];
      const statusOK = state.status === "all" ||
        (state.status === "new" && !progress) ||
        (state.status === "done" && !!progress) ||
        (state.status === "correct" && progress?.correct);
      const searchOK = !term || `${q.fn} ${q.description} ${q.use} ${q.categoryName}`.toLocaleLowerCase("th").includes(term);
      return state.categories.has(q.category) && (state.difficulty === "all" || q.level === state.difficulty) && statusOK && searchOK;
    });
  }

  function renderCategoryChips() {
    const counts = Object.fromEntries(CATEGORIES.map(c => [c.id, QUESTIONS.filter(q => q.category === c.id).length]));
    $("#categoryChips").innerHTML = CATEGORIES.map(c => `
      <label class="category-chip ${state.categories.has(c.id) ? "active" : ""}">
        <input type="checkbox" value="${c.id}" ${state.categories.has(c.id) ? "checked" : ""}>
        <span>${c.icon}</span>${c.name}<i>${counts[c.id].toLocaleString("th-TH")}</i>
      </label>`).join("");
    $$("#categoryChips input").forEach(input => input.addEventListener("change", () => {
      input.checked ? state.categories.add(input.value) : state.categories.delete(input.value);
      input.closest("label").classList.toggle("active", input.checked);
      state.page = 1;
      renderLibrary();
    }));
  }

  function renderLibrary() {
    const filtered = filteredQuestions();
    const pages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
    if (state.page > pages) state.page = pages;
    const start = (state.page - 1) * PAGE_SIZE;
    const visible = filtered.slice(start, start + PAGE_SIZE);

    $("#resultSummary").textContent = `พบ ${filtered.length.toLocaleString("th-TH")} ข้อ`;
    $("#selectionCount").textContent = `เลือก ${state.selected.size.toLocaleString("th-TH")} ข้อ`;
    $("#selectPageCheckbox").checked = visible.length > 0 && visible.every(q => state.selected.has(q.id));
    $("#selectPageCheckbox").indeterminate = visible.some(q => state.selected.has(q.id)) && !visible.every(q => state.selected.has(q.id));
    $("#emptyState").hidden = filtered.length > 0;
    $("#exerciseList").hidden = filtered.length === 0;

    $("#exerciseList").innerHTML = visible.map(q => {
      const result = state.progress[q.id];
      return `<article class="exercise-card ${state.selected.has(q.id) ? "selected" : ""}">
        <input class="exercise-check" type="checkbox" aria-label="เลือกโจทย์ ${q.id}" data-id="${q.id}" ${state.selected.has(q.id) ? "checked" : ""}>
        <div class="exercise-main">
          <div class="exercise-meta">
            <span class="qid">ข้อ ${String(q.id).padStart(4,"0")}</span>
            <span class="badge">${escapeHTML(q.categoryName)}</span>
            <span class="badge level-${q.level}">${LEVEL_LABEL[q.level]}</span>
            ${q.version === "365" ? '<span class="badge">Microsoft 365</span>' : ""}
            ${result ? `<span class="badge done">${result.correct ? "ตอบถูกแล้ว" : "เคยทำแล้ว"}</span>` : ""}
          </div>
          <h3>${escapeHTML(q.description)}</h3>
          <div class="exercise-sub"><code>${escapeHTML(q.fn)}</code><span>${escapeHTML(q.use)}</span></div>
        </div>
        <button class="button button-secondary compact exercise-action" data-practice-id="${q.id}" type="button">ฝึกข้อนี้ →</button>
      </article>`;
    }).join("");

    $$(".exercise-check").forEach(box => box.addEventListener("change", () => {
      const id = Number(box.dataset.id);
      box.checked ? state.selected.add(id) : state.selected.delete(id);
      renderLibrary();
    }));
    $$("[data-practice-id]").forEach(btn => btn.addEventListener("click", () => startPractice(Number(btn.dataset.practiceId))));
    renderPagination(pages);
  }

  function renderPagination(pages) {
    const current = state.page;
    const candidates = [...new Set([1, current - 1, current, current + 1, pages].filter(n => n >= 1 && n <= pages))];
    let html = `<button class="page-btn" data-page="${current - 1}" ${current === 1 ? "disabled" : ""} aria-label="หน้าก่อนหน้า">‹</button>`;
    let previous = 0;
    candidates.forEach(n => {
      if (n - previous > 1) html += `<span class="page-btn" aria-hidden="true">…</span>`;
      html += `<button class="page-btn ${n === current ? "active" : ""}" data-page="${n}">${n}</button>`;
      previous = n;
    });
    html += `<button class="page-btn" data-page="${current + 1}" ${current === pages ? "disabled" : ""} aria-label="หน้าถัดไป">›</button>`;
    $("#pagination").innerHTML = html;
    $$("#pagination [data-page]").forEach(btn => btn.addEventListener("click", () => {
      state.page = Number(btn.dataset.page);
      renderLibrary();
      $("#view-library").scrollIntoView({ behavior:"smooth", block:"start" });
    }));
  }

  function switchTab(name) {
    $$(".tab").forEach(tab => {
      const active = tab.dataset.tab === name;
      tab.classList.toggle("active", active);
      tab.setAttribute("aria-selected", active ? "true" : "false");
    });
    $$(".view").forEach(view => view.classList.toggle("active", view.id === `view-${name}`));
    if (name === "progress") renderProgress();
    if (name === "cheatsheet") renderCheatSheet();
    window.scrollTo({ top:document.querySelector(".course-nav").offsetTop - 75, behavior:"smooth" });
  }

  function shuffled(tokens) {
    const array = tokens.map((text, index) => ({ text, key:`${index}-${Math.random()}` }));
    for (let i = array.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [array[i], array[j]] = [array[j], array[i]];
    }
    return array;
  }

  function shuffledIds(ids) {
    const array = ids.slice();
    for (let i = array.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [array[i], array[j]] = [array[j], array[i]];
    }
    return array;
  }

  function randomQueueEasyToHard(ids) {
    const order = ["beginner", "intermediate", "advanced"];
    return order.flatMap(level => shuffledIds(ids.filter(id => byId.get(id)?.level === level)));
  }

  function startPractice(preferredId) {
    const filtered = filteredQuestions().map(q => q.id);
    let queue = state.selected.size ? [...state.selected] : filtered;
    if (!queue.length) queue = QUESTIONS.map(q => q.id);
    queue = randomQueueEasyToHard(queue);
    if (preferredId && queue.includes(preferredId)) {
      queue = [preferredId, ...queue.filter(id => id !== preferredId)];
    }
    state.session = queue;
    state.sessionIndex = 0;
    state.sessionResults = [];
    state.sessionSeen = new Set();
    loadPracticeQuestion();
    switchTab("practice");
  }

  function currentQuestion() {
    return byId.get(state.session[state.sessionIndex]);
  }

  function loadPracticeQuestion() {
    const q = currentQuestion();
    if (!q) return;
    state.sessionSeen.add(q.id);
    state.answerTokens = [];
    state.poolTokens = shuffled(q.tokens);
    $("#formulaInput").value = "";
    $("#feedback").hidden = true;
    $("#hintBox").hidden = true;
    $("#nextQuestion").hidden = true;
    $("#checkAnswer").hidden = false;
    $("#practiceMeta").innerHTML = `<span class="badge">${escapeHTML(q.categoryName)}</span> <span class="badge level-${q.level}">${LEVEL_LABEL[q.level]}</span> ${q.version === "365" ? '<span class="badge">Microsoft 365</span>' : ""}`;
    $("#practiceCounter").textContent = `ข้อ ${state.sessionIndex + 1} / ${state.session.length}`;
    $("#practiceTitle").textContent = `${q.fn} — ${q.use}`;
    $("#practiceDescription").textContent = q.description;
    $("#hintBox").innerHTML = `<strong>คำใบ้:</strong> ${escapeHTML(q.guide)}`;
    renderTokens();
    renderSessionStats();
  }

  function randomNextQuestion() {
    if (!state.session.length) {
      startPractice();
      return;
    }
    let available = state.session.filter(id => !state.sessionSeen.has(id));
    if (!available.length) {
      state.sessionSeen = new Set([currentQuestion()?.id].filter(Boolean));
      available = state.session.filter(id => !state.sessionSeen.has(id));
    }
    const ranked = randomQueueEasyToHard(available);
    const nextId = ranked[0];
    if (!nextId) return;
    state.sessionIndex = state.session.indexOf(nextId);
    loadPracticeQuestion();
    showToast(`สุ่มโจทย์${LEVEL_LABEL[byId.get(nextId).level]}ให้แล้ว`);
  }

  function renderTokens() {
    $("#tokenPool").innerHTML = state.poolTokens.map((item, i) => `<button class="token" data-pool-index="${i}" type="button">${escapeHTML(item.text)}</button>`).join("");
    $("#answerZone").innerHTML = state.answerTokens.map((item, i) => `<button class="token" data-answer-index="${i}" type="button">${escapeHTML(item.text)}</button>`).join("");
    $$("[data-pool-index]").forEach(btn => btn.addEventListener("click", () => {
      state.answerTokens.push(state.poolTokens.splice(Number(btn.dataset.poolIndex), 1)[0]);
      renderTokens();
    }));
    $$("[data-answer-index]").forEach(btn => btn.addEventListener("click", () => {
      state.poolTokens.push(state.answerTokens.splice(Number(btn.dataset.answerIndex), 1)[0]);
      renderTokens();
    }));
  }

  function normalizeFormula(value) {
    return String(value || "").replace(/\s+/g,"").replace(/;/g,",").toUpperCase();
  }

  function checkAnswer() {
    const q = currentQuestion();
    if (!q) return;
    const answer = state.practiceMode === "typing"
      ? $("#formulaInput").value
      : state.answerTokens.map(t => t.text).join("");
    const correct = normalizeFormula(answer) === normalizeFormula(q.formula);
    const prior = state.progress[q.id];
    const attempts = (prior?.attempts || 0) + 1;
    state.progress[q.id] = { correct:prior?.correct || correct, attempts, lastAt:Date.now() };
    state.sessionResults.push(correct);
    saveState();

    const feedback = $("#feedback");
    feedback.hidden = false;
    feedback.className = `feedback ${correct ? "correct" : "incorrect"}`;
    feedback.innerHTML = correct
      ? `<strong>เยี่ยมมาก! สูตรถูกต้อง</strong><span> คุณเชื่อมส่วนประกอบของ ${escapeHTML(q.fn)} ได้ครบแล้ว</span>`
      : `<strong>ยังไม่ถูก ลองสังเกตลำดับอาร์กิวเมนต์</strong><code>เฉลย: ${escapeHTML(q.formula)}</code>`;
    $("#checkAnswer").hidden = true;
    $("#nextQuestion").hidden = false;
    renderSessionStats();
    renderHeroProgress();
    showToast(correct ? "บันทึกคำตอบที่ถูกต้องแล้ว" : "บันทึกผลแล้ว ลองข้อถัดไปได้เลย");
  }

  function renderSessionStats() {
    const done = state.sessionResults.length;
    const correct = state.sessionResults.filter(Boolean).length;
    const total = state.session.length;
    $("#sessionDone").textContent = done;
    $("#sessionTotal").textContent = total.toLocaleString("th-TH");
    $("#sessionCorrect").textContent = correct;
    $("#sessionAverage").textContent = `${done ? Math.round(correct / done * 100) : 0}%`;
    $("#sessionRing").style.setProperty("--progress", `${total ? done / total * 100 : 0}%`);
  }

  function renderProgress() {
    const results = Object.values(state.progress);
    const done = results.length;
    const correct = results.filter(r => r.correct).length;
    let streak = 0;
    const ordered = Object.values(state.progress).sort((a,b) => b.lastAt - a.lastAt);
    for (const item of ordered) { if (item.correct) streak++; else break; }
    $("#metricDone").textContent = done.toLocaleString("th-TH");
    $("#metricCorrect").textContent = correct.toLocaleString("th-TH");
    $("#metricAccuracy").textContent = `${done ? Math.round(correct / done * 100) : 0}%`;
    $("#metricStreak").textContent = streak.toLocaleString("th-TH");

    $("#categoryProgress").innerHTML = CATEGORIES.map(category => {
      const ids = QUESTIONS.filter(q => q.category === category.id).map(q => q.id);
      const categoryDone = ids.filter(id => state.progress[id]).length;
      const pct = ids.length ? Math.round(categoryDone / ids.length * 100) : 0;
      return `<div class="progress-row"><strong>${category.icon} ${category.name}</strong><div class="bar"><i style="width:${pct}%"></i></div><span>${categoryDone}/${ids.length}</span></div>`;
    }).join("");
  }

  function uniqueFunctions() {
    const map = new Map();
    QUESTIONS.forEach(q => {
      if (!map.has(q.fn)) map.set(q.fn, q);
    });
    return [...map.values()].sort((a,b) => a.fn.localeCompare(b.fn));
  }

  function renderCheatSheet() {
    const term = $("#cheatSearch").value.trim().toLocaleLowerCase("th");
    const items = uniqueFunctions().filter(q => !term || `${q.fn} ${q.use} ${q.categoryName}`.toLocaleLowerCase("th").includes(term));
    $("#cheatCount").textContent = `${items.length} ฟังก์ชัน`;
    $("#cheatTable").innerHTML = items.map(q => `<tr>
      <td>${escapeHTML(q.fn)}${q.version === "365" ? ' <span class="badge">365</span>' : ""}</td>
      <td>${escapeHTML(q.use)}</td>
      <td><code>${escapeHTML(q.formula)}</code></td>
      <td>${escapeHTML(q.categoryName)}</td>
    </tr>`).join("");
  }

  function renderHeroProgress() {
    const done = Object.keys(state.progress).length;
    $("#heroProgress").textContent = `${Math.round(done / TOTAL * 100)}%`;
  }

  let toastTimer;
  function showToast(message) {
    const toast = $("#toast");
    toast.textContent = message;
    toast.classList.add("show");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => toast.classList.remove("show"), 2200);
  }

  function bindEvents() {
    $$(".tab").forEach(tab => tab.addEventListener("click", () => switchTab(tab.dataset.tab)));
    $$("[data-tab-target]").forEach(btn => btn.addEventListener("click", () => switchTab(btn.dataset.tabTarget)));
    ["#heroPractice","#headerPractice"].forEach(selector => $(selector).addEventListener("click", () => startPractice()));
    $("#practiceSelectedTop").addEventListener("click", () => startPractice());
    $("#backToLibrary").addEventListener("click", () => switchTab("library"));
    $("#searchInput").addEventListener("input", e => { state.search = e.target.value; state.page = 1; renderLibrary(); });
    $("#difficultyFilter").addEventListener("change", e => { state.difficulty = e.target.value; state.page = 1; renderLibrary(); });
    $("#statusFilter").addEventListener("change", e => { state.status = e.target.value; state.page = 1; renderLibrary(); });
    $("#cheatSearch").addEventListener("input", renderCheatSheet);
    $("#selectAllCategories").addEventListener("click", () => { state.categories = new Set(CATEGORIES.map(c => c.id)); state.page = 1; renderCategoryChips(); renderLibrary(); });
    $("#clearCategories").addEventListener("click", () => { state.categories.clear(); state.page = 1; renderCategoryChips(); renderLibrary(); });
    $("#resetFilters").addEventListener("click", () => {
      state.search = ""; state.difficulty = "all"; state.status = "all"; state.categories = new Set(CATEGORIES.map(c => c.id)); state.page = 1;
      $("#searchInput").value = ""; $("#difficultyFilter").value = "all"; $("#statusFilter").value = "all";
      renderCategoryChips(); renderLibrary();
    });
    $("#selectPageCheckbox").addEventListener("change", e => {
      const visible = filteredQuestions().slice((state.page - 1) * PAGE_SIZE, state.page * PAGE_SIZE);
      visible.forEach(q => e.target.checked ? state.selected.add(q.id) : state.selected.delete(q.id));
      renderLibrary();
    });
    $("#selectAllFiltered").addEventListener("click", () => {
      filteredQuestions().forEach(q => state.selected.add(q.id));
      renderLibrary(); showToast(`เลือกแล้ว ${state.selected.size.toLocaleString("th-TH")} ข้อ`);
    });
    $("#clearSelection").addEventListener("click", () => { state.selected.clear(); renderLibrary(); });
    $$(".mode-switch button").forEach(btn => btn.addEventListener("click", () => {
      state.practiceMode = btn.dataset.practiceMode;
      $$(".mode-switch button").forEach(b => b.classList.toggle("active", b === btn));
      $("#tileMode").hidden = state.practiceMode !== "tiles";
      $("#typingMode").hidden = state.practiceMode !== "typing";
    }));
    $("#hintButton").addEventListener("click", () => { $("#hintBox").hidden = !$("#hintBox").hidden; });
    $("#resetAnswer").addEventListener("click", () => {
      const q = currentQuestion(); if (!q) return;
      state.answerTokens = []; state.poolTokens = shuffled(q.tokens); $("#formulaInput").value = ""; renderTokens();
    });
    $("#randomQuestion").addEventListener("click", randomNextQuestion);
    $("#checkAnswer").addEventListener("click", checkAnswer);
    $("#formulaInput").addEventListener("keydown", e => { if (e.key === "Enter" && !$("#checkAnswer").hidden) checkAnswer(); });
    $("#nextQuestion").addEventListener("click", () => {
      if (state.sessionIndex < state.session.length - 1) { state.sessionIndex++; loadPracticeQuestion(); }
      else { showToast("จบรอบฝึกแล้ว เก่งมาก!"); renderProgress(); switchTab("progress"); }
    });
    $("#themeToggle").addEventListener("click", () => {
      state.theme = state.theme === "dark" ? "light" : "dark";
      document.body.classList.toggle("dark", state.theme === "dark");
      saveState();
    });
    $("#resetProgress").addEventListener("click", () => {
      if (!confirm("ต้องการล้างความคืบหน้าทั้งหมดใช่ไหม? การเลือกนี้ย้อนกลับไม่ได้")) return;
      state.progress = {}; saveState(); renderProgress(); renderLibrary(); renderHeroProgress(); showToast("ล้างความคืบหน้าแล้ว");
    });
  }

  function init() {
    loadState();
    renderCategoryChips();
    renderLibrary();
    renderHeroProgress();
    renderProgress();
    renderCheatSheet();
    bindEvents();
    $("#heroFunctionCount").textContent = `${uniqueFunctions().length}+`;
    $("#heroCategoryCount").textContent = CATEGORIES.length;
  }

  init();
})();
