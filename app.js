(() => {
  "use strict";

  const STORAGE_KEY = "growthquest_v3";

  /** @typedef {{id:string,title:string,description:string,targetDate:string|null,targetAmount:number|null,createdAt:string}} Goal */
  /** @typedef {{id:string,title:string,goalId:string|null,createdAt:string,completedDates:string[]}} Habit */
  /** @typedef {{id:string,date:string,amount:number,source:string}} IncomeEntry */
  /** @typedef {{id:string,date:string,amount:number,category:string}} ExpenseEntry */
  /** @typedef {{id:string,text:string,date:string}} QuickTask */
  /** @typedef {{id:string,text:string,date:string,createdAt:string,syncedToSheets:boolean}} EmotionLog */

  function loadState() {
    const empty = {
      goals: [], habits: [], incomes: [], expenses: [], schedule: [],
      todayTasks: [], emotionLogs: [], completedTasks: [],
      lastSeenReportMonth: null, lastRecurringExpenseMonth: null,
      googleClientId: null, googleSpreadsheetId: null, googleFeelingsSheetReady: false, lastSyncedMonth: null,
      googleSheetStyled: false, googleSummarySheetReady: false, googleSheetMigratedJa: false,
      googleTxSplitByMonth: false, sheetSyncSig: {},
      hiddenChips: { expense: ["食品", "衛生", "管理士代", "歯医者代"], income: [] },
    };
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return empty;
      const parsed = JSON.parse(raw);
      return {
        goals: parsed.goals || [],
        schedule: parsed.schedule || [],
        habits: parsed.habits || [],
        incomes: parsed.incomes || [],
        expenses: parsed.expenses || [],
        todayTasks: parsed.todayTasks || [],
        emotionLogs: parsed.emotionLogs || [],
        completedTasks: parsed.completedTasks || [],
        lastSeenReportMonth: parsed.lastSeenReportMonth ?? null,
        lastRecurringExpenseMonth: parsed.lastRecurringExpenseMonth ?? null,
        googleClientId: parsed.googleClientId ?? null,
        googleSpreadsheetId: parsed.googleSpreadsheetId ?? null,
        googleFeelingsSheetReady: parsed.googleFeelingsSheetReady ?? false,
        lastSyncedMonth: parsed.lastSyncedMonth ?? null,
        googleSheetStyled: parsed.googleSheetStyled ?? false,
        googleSummarySheetReady: parsed.googleSummarySheetReady ?? false,
        googleSheetMigratedJa: parsed.googleSheetMigratedJa ?? false,
        googleTxSplitByMonth: parsed.googleTxSplitByMonth ?? false,
        sheetSyncSig: parsed.sheetSyncSig && typeof parsed.sheetSyncSig === "object" ? parsed.sheetSyncSig : {},
        hiddenChips: parsed.hiddenChips && typeof parsed.hiddenChips === "object" ? { expense: parsed.hiddenChips.expense || [], income: parsed.hiddenChips.income || [] } : { expense: ["食品", "衛生", "管理士代", "歯医者代"], income: [] },
      };
    } catch (e) {
      console.error("state load failed", e);
      return empty;
    }
  }

  function saveState() {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    // 収入・支出に変更があれば(Google連携中のみ)Googleシートへ自動で反映する
    scheduleSheetAutoSync();
  }

  function uid() {
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  }

  function pad2(n) { return String(n).padStart(2, "0"); }
  function dateKey(d) { return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`; }
  function dateOnly(d) { const x = new Date(d); x.setHours(0, 0, 0, 0); return x; }
  /** "YYYY-MM-DD" 文字列をタイムゾーンの影響を受けずにローカル日付として解釈する */
  function parseDateKey(s) {
    const [y, m, d] = s.split("-").map(Number);
    return new Date(y, m - 1, d);
  }
  function monthKeyNum(year, month) { return year * 12 + month; }
  function formatYen(n) { return `¥${Math.round(n).toLocaleString("ja-JP")}`; }
  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  }

  let state = loadState();

  // Googleシート自動同期の状態(saveStateから参照されるため、早めに宣言しておく)
  const sheetAutoSync = { running: false, again: false, backoffUntil: 0, lastError: "" };
  let sheetOpDepth = 0; // 手動の同期処理(サインイン等)の最中は自動同期を待たせる
  // 月が変わったら自動で追加する固定費(毎月1日付けの支出として計上)
  const RECURRING_MONTHLY_EXPENSES = [
    { category: "家賃", amount: 35000 },
    { category: "携帯代+アプリ", amount: 15000 },
    { category: "イラストレーター", amount: 9000 },
    { category: "ジム", amount: 3300 },
    { category: "クラウド", amount: 3300 },
  ];

  const WEEKDAY_LABELS = ["Su", "Mo", "Tu", "We", "Th", "Fr", "Sa"];
  const MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  function formatMonthYear(year, month) { return `${MONTH_NAMES[month]} ${year}`; }
  let today = new Date();

  // ---------------------------------------------------------------------
  // Tab navigation
  // ---------------------------------------------------------------------
  const views = {
    home: document.getElementById("view-home"),
    habits: document.getElementById("view-habits"),
    income: document.getElementById("view-income"),
    expense: document.getElementById("view-expense"),
    schedule: document.getElementById("view-schedule"),
    bonsai: document.getElementById("view-bonsai"),
  };
  const topbarTitle = document.getElementById("topbar-title");
  const titles = { home: "Growth Quest", habits: "Habits", income: "Income", expense: "Expense", schedule: "Schedule", bonsai: "Bonsai" };

  function renderView(name) {
    if (name === "home") renderHome();
    if (name === "habits") { habitEditKey = null; renderHabitsView(true); }
    if (name === "income") renderIncomeView();
    if (name === "expense") renderExpenseView();
    if (name === "schedule") renderSchedule();
  }

  function activeViewName() {
    return Object.entries(views).find(([, el]) => el.classList.contains("active"))[0];
  }

  // 盆栽画面をスクロールなしで収めるため、表示領域いっぱいの高さにそろえる
  function fitBonsai() {
    const bf = document.getElementById("bonsai-frame");
    const v = document.getElementById("views");
    if (!bf || !v || !v.classList.contains("bonsai-mode")) return;
    const cs = getComputedStyle(v);
    const h = v.clientHeight - parseFloat(cs.paddingTop) - parseFloat(cs.paddingBottom);
    bf.style.height = Math.max(300, h - 6) + "px";
  }
  window.addEventListener("resize", fitBonsai);
  window.addEventListener("orientationchange", () => setTimeout(fitBonsai, 200));

  function showView(name) {
    Object.entries(views).forEach(([key, el]) => el.classList.toggle("active", key === name));
    document.querySelectorAll(".tab-btn").forEach(btn => btn.classList.toggle("active", btn.dataset.view === (name === "bonsai" ? "home" : name)));
    topbarTitle.textContent = titles[name];
    fab.style.display = name === "habits" ? "flex" : "none";
    document.getElementById("views").classList.toggle("bonsai-mode", name === "bonsai");
    if (name === "bonsai") {
      const bf = document.getElementById("bonsai-frame");
      if (bf && !bf.getAttribute("src")) bf.setAttribute("src", bf.dataset.src);
      fitBonsai();
    }
    renderView(name);
  }

  document.querySelectorAll(".tab-btn").forEach(btn => {
    btn.addEventListener("click", () => showView(btn.dataset.view));
  });

  document.getElementById("open-bonsai-btn").addEventListener("click", () => showView("bonsai"));

  // ---------------------------------------------------------------------
  // FAB (add button) — behavior depends on active tab
  // ---------------------------------------------------------------------
  const fab = document.getElementById("fab");
  fab.addEventListener("click", () => {
    const active = activeViewName();
    if (active === "habits") openHabitSheet();
  });

  // ---------------------------------------------------------------------
  // Sheet helpers
  // ---------------------------------------------------------------------
  function openSheet(id) { document.getElementById(id).classList.add("open"); }
  function closeSheet(id) { document.getElementById(id).classList.remove("open"); }

  document.querySelectorAll("[data-close-sheet]").forEach(btn => {
    btn.addEventListener("click", () => closeSheet(btn.dataset.closeSheet));
  });
  document.querySelectorAll(".sheet-overlay").forEach(overlay => {
    overlay.addEventListener("click", (e) => {
      if (e.target === overlay) overlay.classList.remove("open");
    });
  });

  document.getElementById("settings-btn").addEventListener("click", () => {
    document.getElementById("google-client-id-input").value = state.googleClientId || "";
    updateGoogleStatusUI();
    openSheet("sheet-settings");
  });

  // ---------------------------------------------------------------------
  // Backup / transfer (export all data as a JSON file, import it back)
  // ---------------------------------------------------------------------
  function showBackupFeedback(text) {
    const el = document.getElementById("backup-feedback");
    el.textContent = text;
  }

  document.getElementById("export-backup-btn").addEventListener("click", () => {
    const json = JSON.stringify(state, null, 2);
    const blob = new Blob([json], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const stamp = dateKey(new Date());
    a.href = url;
    a.download = `growth-quest-backup-${stamp}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showBackupFeedback("Backup file saved. Check your Files app / Downloads.");
  });

  document.getElementById("import-backup-btn").addEventListener("click", () => {
    document.getElementById("import-backup-input").click();
  });

  document.getElementById("import-backup-input").addEventListener("change", (e) => {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(String(reader.result));
        if (typeof parsed !== "object" || parsed === null) throw new Error("invalid file");
        state = {
          goals: parsed.goals || [],
          schedule: parsed.schedule || [],
          habits: parsed.habits || [],
          incomes: parsed.incomes || [],
          expenses: parsed.expenses || [],
          todayTasks: parsed.todayTasks || [],
          emotionLogs: parsed.emotionLogs || [],
          completedTasks: parsed.completedTasks || [],
          lastSeenReportMonth: parsed.lastSeenReportMonth ?? null,
          lastRecurringExpenseMonth: parsed.lastRecurringExpenseMonth ?? null,
          googleClientId: parsed.googleClientId ?? null,
          googleSpreadsheetId: parsed.googleSpreadsheetId ?? null,
          googleFeelingsSheetReady: parsed.googleFeelingsSheetReady ?? false,
          lastSyncedMonth: parsed.lastSyncedMonth ?? null,
          googleSheetStyled: parsed.googleSheetStyled ?? false,
          googleSummarySheetReady: parsed.googleSummarySheetReady ?? false,
          googleSheetMigratedJa: parsed.googleSheetMigratedJa ?? false,
          googleTxSplitByMonth: parsed.googleTxSplitByMonth ?? false,
          sheetSyncSig: parsed.sheetSyncSig && typeof parsed.sheetSyncSig === "object" ? parsed.sheetSyncSig : {},
          hiddenChips: parsed.hiddenChips && typeof parsed.hiddenChips === "object" ? { expense: parsed.hiddenChips.expense || [], income: parsed.hiddenChips.income || [] } : { expense: ["食品", "衛生", "管理士代", "歯医者代"], income: [] },
        };
        saveState();
        showBackupFeedback("Backup restored. Reloading…");
        setTimeout(() => location.reload(), 800);
      } catch (err) {
        console.error("import failed", err);
        showBackupFeedback("Couldn't read that file — make sure it's a Growth Quest backup JSON.");
      }
      e.target.value = "";
    };
    reader.readAsText(file);
  });

  // ---------------------------------------------------------------------
  // GOALS
  // ---------------------------------------------------------------------
  const goalTitleInput = document.getElementById("goal-title-input");
  const goalDescInput = document.getElementById("goal-desc-input");
  const goalHasDateInput = document.getElementById("goal-has-date-input");
  const goalDateInput = document.getElementById("goal-date-input");
  const goalHasAmountInput = document.getElementById("goal-has-amount-input");
  const goalAmountInput = document.getElementById("goal-amount-input");
  const goalDeleteBtn = document.getElementById("goal-delete-btn");
  const goalSheetTitle = document.getElementById("goal-sheet-title");
  let editingGoalId = null;

  goalHasDateInput.addEventListener("change", () => {
    goalDateInput.classList.toggle("hidden-field", !goalHasDateInput.checked);
  });
  goalHasAmountInput.addEventListener("change", () => {
    goalAmountInput.classList.toggle("hidden-field", !goalHasAmountInput.checked);
  });

  function openGoalSheet(goal) {
    editingGoalId = goal ? goal.id : null;
    goalSheetTitle.textContent = goal ? "Edit Goal" : "Add Goal";
    goalTitleInput.value = goal ? goal.title : "";
    goalDescInput.value = goal ? goal.description : "";
    goalHasDateInput.checked = !!(goal && goal.targetDate);
    goalDateInput.value = (goal && goal.targetDate) || "";
    goalDateInput.classList.toggle("hidden-field", !goalHasDateInput.checked);
    goalHasAmountInput.checked = !!(goal && goal.targetAmount);
    goalAmountInput.value = (goal && goal.targetAmount) || "";
    goalAmountInput.classList.toggle("hidden-field", !goalHasAmountInput.checked);
    goalDeleteBtn.classList.toggle("hidden-field", !goal);
    openSheet("sheet-goal");
  }

  document.getElementById("goal-save-btn").addEventListener("click", () => {
    const title = goalTitleInput.value.trim();
    if (!title) return;
    const targetDate = goalHasDateInput.checked ? goalDateInput.value || null : null;
    const targetAmount = goalHasAmountInput.checked ? (Number(goalAmountInput.value) || null) : null;

    if (editingGoalId) {
      const goal = state.goals.find(g => g.id === editingGoalId);
      goal.title = title;
      goal.description = goalDescInput.value.trim();
      goal.targetDate = targetDate;
      goal.targetAmount = targetAmount;
    } else {
      state.goals.push({
        id: uid(),
        title,
        description: goalDescInput.value.trim(),
        targetDate,
        targetAmount,
        createdAt: new Date().toISOString(),
      });
    }
    saveState();
    closeSheet("sheet-goal");
    renderGoals();
    renderHabitGoalOptions();
    renderHome();
  });

  goalDeleteBtn.addEventListener("click", () => {
    if (!editingGoalId) return;
    state.goals = state.goals.filter(g => g.id !== editingGoalId);
    state.habits.forEach(h => { if (h.goalId === editingGoalId) h.goalId = null; });
    saveState();
    closeSheet("sheet-goal");
    renderGoals();
    renderHabitGoalOptions();
    renderHome();
  });

  /** 目標に紐づく習慣の「継続率(チェック日数 / 習慣作成からの経過日数)」の平均 */
  function goalCompletionRate(goalId) {
    const habits = state.habits.filter(h => h.goalId === goalId);
    if (habits.length === 0) return 0;
    const todayD = dateOnly(new Date());
    const rates = habits.map(h => {
      const created = dateOnly(new Date(h.createdAt));
      const days = Math.max(1, Math.round((todayD - created) / 86400000) + 1);
      return h.completedDates.length / days;
    });
    return rates.reduce((a, b) => a + b, 0) / rates.length;
  }

  /** 目標作成日以降に記録された収入の合計から、金額目標までの距離を算出 */
  function goalMoneyProgress(goal) {
    if (!goal.targetAmount) return null;
    const created = dateOnly(new Date(goal.createdAt));
    const total = state.incomes
      .filter(inc => dateOnly(parseDateKey(inc.date)) >= created)
      .reduce((sum, inc) => sum + inc.amount, 0);
    return {
      total,
      remaining: Math.max(0, goal.targetAmount - total),
      pct: Math.min(1, total / goal.targetAmount),
    };
  }

  /** 期限日までの残り日数(過ぎていれば負の値) */
  function goalDaysRemaining(goal) {
    if (!goal.targetDate) return null;
    const todayD = dateOnly(new Date());
    const target = dateOnly(new Date(goal.targetDate));
    return Math.round((target - todayD) / 86400000);
  }

  function goalDistanceHtml(goal) {
    const parts = [];
    const money = goalMoneyProgress(goal);
    if (money) {
      parts.push(`<div class="money-line">${formatYen(money.total)} / ${formatYen(goal.targetAmount)} (${formatYen(money.remaining)} to go)</div>`);
    }
    const days = goalDaysRemaining(goal);
    if (days !== null) {
      if (days < 0) parts.push(`<div class="days-line overdue">${Math.abs(days)} days overdue</div>`);
      else if (days === 0) parts.push(`<div class="days-line">Due today</div>`);
      else parts.push(`<div class="days-line">${days} days left</div>`);
    }
    return parts.length ? `<div class="goal-distance">${parts.join("")}</div>` : "";
  }

  /** 目標の「現在地」を0〜1で算出。金額目標 > 紐づく習慣の継続率 > 期限までの経過度合い、の優先順で採用 */
  function goalProgressRatio(goal) {
    const money = goalMoneyProgress(goal);
    if (money) return { ratio: money.pct, source: "Funding progress" };

    const linkedHabits = state.habits.filter(h => h.goalId === goal.id);
    if (linkedHabits.length > 0) return { ratio: Math.min(1, goalCompletionRate(goal.id)), source: "Habit consistency" };

    if (goal.targetDate) {
      const created = dateOnly(new Date(goal.createdAt)).getTime();
      const target = dateOnly(new Date(goal.targetDate)).getTime();
      const now = dateOnly(new Date()).getTime();
      if (target <= created) return null;
      return { ratio: Math.max(0, Math.min(1, (now - created) / (target - created))), source: "Time elapsed" };
    }
    return null;
  }

  /** ゴールへの道のりをRPG風のクエストマップ(SVG)として描画 */
  function questMapSvg(ratio, sourceLabel) {
    const r = Math.max(0, Math.min(1, ratio));
    const P0 = { x: 22, y: 110 }, P1 = { x: 108, y: 134 }, P2 = { x: 206, y: 12 }, P3 = { x: 294, y: 24 };
    const bez = (t) => {
      const mt = 1 - t;
      return {
        x: mt * mt * mt * P0.x + 3 * mt * mt * t * P1.x + 3 * mt * t * t * P2.x + t * t * t * P3.x,
        y: mt * mt * mt * P0.y + 3 * mt * mt * t * P1.y + 3 * mt * t * t * P2.y + t * t * t * P3.y,
      };
    };
    const pathD = `M ${P0.x} ${P0.y} C ${P1.x} ${P1.y}, ${P2.x} ${P2.y}, ${P3.x} ${P3.y}`;
    const checkpoints = [0.2, 0.4, 0.6, 0.8].map(t => ({ t, ...bez(t) }));
    const start = bez(0);
    const end = bez(1);
    const cur = bez(r);

    const checkpointDots = checkpoints.map(cp => {
      const done = r >= cp.t - 0.001;
      return `<circle cx="${cp.x}" cy="${cp.y}" r="6" style="fill:${done ? "var(--success)" : "var(--surface)"};stroke:${done ? "var(--success)" : "var(--border)"};stroke-width:2" />`;
    }).join("");

    return `
      <div class="quest-map">
        <svg viewBox="0 0 320 150" class="quest-svg" preserveAspectRatio="xMidYMid meet">
          <path d="${pathD}" style="fill:none;stroke:var(--border);stroke-width:3;stroke-dasharray:2 7;stroke-linecap:round" />
          ${checkpointDots}
          <text x="${start.x}" y="${start.y + 22}" font-size="16" text-anchor="middle">🚩</text>
          <text x="${end.x}" y="${end.y - 10}" font-size="20" text-anchor="middle">🏁</text>
          <circle cx="${cur.x}" cy="${cur.y}" r="9" style="fill:var(--accent);stroke:var(--surface);stroke-width:2.5" />
          <text x="${cur.x}" y="${cur.y - 16}" font-size="12" font-weight="700" text-anchor="middle" style="fill:var(--accent)">${Math.round(r * 100)}%</text>
        </svg>
        <div class="quest-map-caption">Position based on ${sourceLabel}</div>
      </div>
    `;
  }

  function renderGoals() {
    const list = document.getElementById("goal-list");
    list.innerHTML = "";
    document.getElementById("goal-empty").classList.toggle("show", state.goals.length === 0);

    state.goals.forEach(goal => {
      const li = document.createElement("li");
      li.className = "goal-row";
      const progress = goalProgressRatio(goal);
      const progressHtml = progress
        ? questMapSvg(progress.ratio, progress.source)
        : `<div class="bar-track"><div class="bar-fill" style="width:0%"></div></div>`;
      li.innerHTML = `
        <div class="goal-title"></div>
        <div class="goal-desc"></div>
        ${goalDistanceHtml(goal)}
        ${progressHtml}
      `;
      li.querySelector(".goal-title").textContent = goal.title;
      const descEl = li.querySelector(".goal-desc");
      if (goal.description) {
        descEl.textContent = goal.description;
      } else {
        descEl.remove();
      }
      li.addEventListener("click", () => openGoalSheet(goal));
      list.appendChild(li);
    });
  }

  // ---------------------------------------------------------------------
  // HABITS (spreadsheet-style daily checklist)
  // ---------------------------------------------------------------------
  const habitTitleInput = document.getElementById("habit-title-input");
  const habitGoalSelect = document.getElementById("habit-goal-select");
  const habitDeleteBtn = document.getElementById("habit-delete-btn");
  const habitSheetTitle = document.getElementById("habit-sheet-title");
  let editingHabitId = null;

  let viewMonth = { year: today.getFullYear(), month: today.getMonth() };
  // チェックできるのは「選択中の日」の列だけ(初期値は今日)。日付をタッチすると別の日に切り替わる
  let habitEditKey = null;
  function currentHabitEditKey() { return habitEditKey || dateKey(new Date()); }

  function renderHabitGoalOptions() {
    habitGoalSelect.innerHTML = '<option value="">None</option>';
    state.goals.forEach(g => {
      const opt = document.createElement("option");
      opt.value = g.id;
      opt.textContent = g.title;
      habitGoalSelect.appendChild(opt);
    });
  }

  function openHabitSheet(habit) {
    editingHabitId = habit ? habit.id : null;
    habitSheetTitle.textContent = habit ? "Edit Habit" : "Add Habit";
    habitTitleInput.value = habit ? habit.title : "";
    habitGoalSelect.value = (habit && habit.goalId) || "";
    habitDeleteBtn.classList.toggle("hidden-field", !habit);
    openSheet("sheet-habit");
  }

  document.getElementById("habit-save-btn").addEventListener("click", () => {
    const title = habitTitleInput.value.trim();
    if (!title) return;
    const goalId = habitGoalSelect.value || null;

    if (editingHabitId) {
      const habit = state.habits.find(h => h.id === editingHabitId);
      habit.title = title;
      habit.goalId = goalId;
    } else {
      state.habits.push({
        id: uid(),
        title,
        goalId,
        createdAt: new Date().toISOString(),
        completedDates: [],
      });
    }
    saveState();
    closeSheet("sheet-habit");
    renderHabitsView();
    renderHome();
  });

  habitDeleteBtn.addEventListener("click", () => {
    if (!editingHabitId) return;
    state.habits = state.habits.filter(h => h.id !== editingHabitId);
    saveState();
    closeSheet("sheet-habit");
    renderHabitsView();
    renderHome();
  });

  function toggleHabitDate(habit, key) {
    const idx = habit.completedDates.indexOf(key);
    if (idx >= 0) {
      habit.completedDates.splice(idx, 1);
    } else {
      habit.completedDates.push(key);
      // 習慣を作った日より前の日(前日など)にチェックしたら、その日から始めていたことにする
      // (そうしないと、その日の達成率・達成数の集計に含まれないため)
      const day = parseDateKey(key);
      if (day < dateOnly(new Date(habit.createdAt))) habit.createdAt = day.toISOString();
    }
    saveState();
  }

  function daysInMonth(year, month) {
    const count = new Date(year, month + 1, 0).getDate();
    return Array.from({ length: count }, (_, i) => new Date(year, month, i + 1));
  }

  /** その日時点で存在していた習慣のうち、完了した数/全体数 */
  function dayStats(date, habits) {
    const key = dateKey(date);
    const existing = habits.filter(h => dateOnly(new Date(h.createdAt)) <= date);
    const done = existing.filter(h => h.completedDates.includes(key)).length;
    const total = existing.length;
    return { done, total, notDone: total - done, pct: total === 0 ? 0 : Math.round((done / total) * 100) };
  }

  /** 指定した月の日次データから習慣の月間平均達成率(%)を算出。当月の場合は今日までで計算 */
  function monthlyHabitRate(year, month) {
    const days = daysInMonth(year, month);
    const todayOnly = dateOnly(new Date());
    const relevantDays = days.filter(d => d <= todayOnly);
    let doneSum = 0, totalSum = 0;
    relevantDays.forEach(d => {
      const s = dayStats(dateOnly(d), state.habits);
      doneSum += s.done; totalSum += s.total;
    });
    return totalSum === 0 ? 0 : Math.round((doneSum / totalSum) * 100);
  }

  const habitGrid = document.getElementById("habit-grid-table");
  const habitGridScroll = document.getElementById("habit-grid-scroll");

  function buildHabitGrid() {
    const days = daysInMonth(viewMonth.year, viewMonth.month);
    const todayKeyStr = dateKey(new Date());
    const todayOnly = dateOnly(new Date());
    const editKey = currentHabitEditKey();

    let head = '<thead><tr><th class="col-name">Habit</th>';
    days.forEach(d => {
      const isWeekend = d.getDay() === 0 || d.getDay() === 6;
      const k = dateKey(d);
      const isFutureDay = d > todayOnly;
      const isEdit = k === editKey;
      head += `<th class="day-head${isWeekend ? " weekend" : ""}${isEdit ? " today" : ""}${!isEdit && k === todayKeyStr ? " todaymark" : ""}${isFutureDay ? "" : " pickable"}" data-date="${k}">
        <span class="wd">${WEEKDAY_LABELS[d.getDay()]}</span><span class="dn">${d.getDate()}</span>
      </th>`;
    });
    head += "</tr></thead>";

    let body = "<tbody>";
    state.habits.forEach(habit => {
      body += `<tr><td class="col-name" data-habit-edit="${habit.id}"><span class="habit-name-text">${escapeHtml(habit.title)}</span></td>`;
      days.forEach(d => {
        const key = dateKey(d);
        const done = habit.completedDates.includes(key);
        const isFuture = d > todayOnly;
        const isEdit = key === editKey;
        const classes = ["habit-cell-btn"];
        if (done) classes.push("done");
        if (isFuture) classes.push("future");
        else if (!isEdit) classes.push("dim"); // 選択中の日以外は薄く表示して押せない(日付をタッチして切り替える)
        if (isEdit) classes.push("today-col");
        body += `<td><button type="button" class="${classes.join(" ")}" data-habit="${habit.id}" data-date="${key}"><span class="box">✓</span></button></td>`;
      });
      body += "</tr>";
    });
    body += "</tbody>";

    let foot = "<tfoot>";
    foot += '<tr><td class="col-name">Rate</td>' + days.map(d => `<td>${dayStats(dateOnly(d), state.habits).pct}%</td>`).join("") + "</tr>";
    foot += '<tr><td class="col-name">Done</td>' + days.map(d => `<td>${dayStats(dateOnly(d), state.habits).done}</td>`).join("") + "</tr>";
    foot += '<tr><td class="col-name">Left</td>' + days.map(d => `<td>${dayStats(dateOnly(d), state.habits).notDone}</td>`).join("") + "</tr>";
    foot += "</tfoot>";

    habitGrid.innerHTML = head + body + foot;
  }

  habitGrid.addEventListener("click", (e) => {
    const head = e.target.closest(".day-head.pickable");
    if (head) {
      habitEditKey = head.dataset.date === dateKey(new Date()) ? null : head.dataset.date;
      renderHabitsView();
      return;
    }
    const cellBtn = e.target.closest(".habit-cell-btn");
    if (cellBtn && !cellBtn.classList.contains("future") && !cellBtn.classList.contains("dim")) {
      const habit = state.habits.find(h => h.id === cellBtn.dataset.habit);
      if (habit) {
        toggleHabitDate(habit, cellBtn.dataset.date);
        renderHabitsView();
        renderHome();
      }
      return;
    }
    const nameCell = e.target.closest(".col-name[data-habit-edit]");
    if (nameCell) {
      const habit = state.habits.find(h => h.id === nameCell.dataset.habitEdit);
      if (habit) openHabitSheet(habit);
    }
  });

  document.getElementById("habit-edit-note").addEventListener("click", () => { habitEditKey = null; renderHabitsView(true); });

  document.getElementById("month-prev").addEventListener("click", () => {
    viewMonth.month -= 1;
    if (viewMonth.month < 0) { viewMonth.month = 11; viewMonth.year -= 1; }
    habitEditKey = null;
    renderHabitsView(true);
  });
  document.getElementById("month-next").addEventListener("click", () => {
    viewMonth.month += 1;
    if (viewMonth.month > 11) { viewMonth.month = 0; viewMonth.year += 1; }
    habitEditKey = null;
    renderHabitsView(true);
  });

  function renderHabitsView(jumpToToday = false) {
    document.getElementById("month-label").textContent = formatMonthYear(viewMonth.year, viewMonth.month);
    document.getElementById("habit-count-stat").textContent = String(state.habits.length);
    const noteEl = document.getElementById("habit-edit-note");
    if (noteEl) {
      const editing = habitEditKey && habitEditKey !== dateKey(new Date());
      noteEl.classList.toggle("hidden-field", !editing);
      if (editing) {
        const d = parseDateKey(habitEditKey);
        noteEl.textContent = `Editing ${WEEKDAY_LABELS[d.getDay()]} ${d.getMonth() + 1}/${d.getDate()} · tap to go back to today`;
      }
    }

    const hasHabits = state.habits.length > 0;
    document.getElementById("habit-empty").classList.toggle("show", !hasHabits);
    document.querySelector(".grid-card").style.display = hasHabits ? "" : "none";
    document.getElementById("habit-chart-card").style.display = hasHabits ? "" : "none";
    if (!hasHabits) return;

    const prevScrollLeft = habitGridScroll.scrollLeft;
    buildHabitGrid();
    if (jumpToToday) {
      const todayHead = habitGrid.querySelector(".day-head.today");
      if (todayHead) todayHead.scrollIntoView({ inline: "center", block: "nearest" });
      else habitGridScroll.scrollLeft = 0;
    } else {
      habitGridScroll.scrollLeft = prevScrollLeft;
    }

    document.getElementById("habit-rate-stat").textContent = `${monthlyHabitRate(viewMonth.year, viewMonth.month)}%`;

    const days = daysInMonth(viewMonth.year, viewMonth.month);
    const todayOnly = dateOnly(new Date());
    const relevantDays = days.filter(d => d <= todayOnly);
    const points = relevantDays.map(d => {
      const s = dayStats(dateOnly(d), state.habits);
      return { date: d, rate: s.total === 0 ? 0 : s.done / s.total };
    });
    drawAreaChart(document.getElementById("habit-chart"), points, "--success");
  }

  window.addEventListener("resize", () => {
    if (views.habits.classList.contains("active")) renderHabitsView();
  });

  // ---------------------------------------------------------------------
  // INCOME (daily entries + monthly/yearly view)
  // ---------------------------------------------------------------------
  let incomeView = { year: today.getFullYear(), month: today.getMonth() };
  const incomeDateInput = document.getElementById("income-date-input");
  const incomeAmountInput = document.getElementById("income-amount-input");
  const incomeSourceInput = document.getElementById("income-source-input");
  const incomeDeleteBtn = document.getElementById("income-delete-btn");
  let editingIncomeId = null;

  /** 過去に使った内容(カテゴリ)を、よく使う順(同数なら新しい順)に並べる */
  function rankedValues(list, key, excluded = new Set()) {
    const stat = new Map();
    list.forEach(x => {
      const v = String(x[key] || "").trim();
      if (!v || excluded.has(v)) return;
      const cur = stat.get(v) || { count: 0, last: "" };
      cur.count++;
      if (x.date > cur.last) cur.last = x.date;
      stat.set(v, cur);
    });
    return [...stat.entries()].sort((a, b) => b[1].count - a[1].count || b[1].last.localeCompare(a[1].last)).map(([v]) => v);
  }

  /** カテゴリ欄を押すと、過去に使った内容が下にずらっと出る(タップで入力、長押しでその項目を非表示) */
  function renderQuickChips(containerId, inputId, values, kind) {
    const box = document.getElementById(containerId);
    const input = document.getElementById(inputId);
    if (!box || !input) return;
    box._values = values;
    box._kind = kind;

    const build = () => {
      const typed = input.value.trim();
      const exact = box._values.includes(typed);
      // 入力途中なら絞り込み。選択済み(完全一致)のときは全件出して選び直せるようにする
      const items = (!typed || exact) ? box._values : box._values.filter(v => v.toLowerCase().includes(typed.toLowerCase()));
      box.innerHTML = "";
      items.slice(0, 30).forEach(v => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "suggest-item" + (v === typed ? " current" : "");
        b.setAttribute("role", "option");
        b.textContent = v;
        let timer = null, longPressed = false;
        const cancel = () => { clearTimeout(timer); timer = null; };
        b.addEventListener("pointerdown", (e) => {
          e.preventDefault(); // 入力欄からフォーカスを外さない(外れると先に閉じてしまうため)
          longPressed = false;
          timer = setTimeout(() => {
            longPressed = true;
            if (confirm(`「${v}」を選択肢に出さないようにしますか?\n(設定の「Show hidden category options」でいつでも戻せます)`)) {
              state.hiddenChips[box._kind].push(v);
              saveState();
              if (box._kind === "income") updateIncomeSourceOptions(); else updateExpenseCategoryOptions();
              build();
            }
          }, 650);
        });
        ["pointerup", "pointerleave", "pointercancel"].forEach(ev => b.addEventListener(ev, cancel));
        b.addEventListener("contextmenu", (e) => e.preventDefault());
        b.addEventListener("click", () => {
          if (longPressed) { longPressed = false; return; }
          input.value = v;
          box.classList.remove("open");
          input.blur();
        });
        box.appendChild(b);
      });
      return items.length;
    };
    box._build = build;

    if (!input.dataset.chipBound) {
      const open = () => { if (box._build && box._build() > 0) box.classList.add("open"); else box.classList.remove("open"); };
      input.addEventListener("focus", open);
      input.addEventListener("click", open);
      input.addEventListener("input", open);
      input.addEventListener("blur", () => setTimeout(() => box.classList.remove("open"), 120));
      input.dataset.chipBound = "1";
    }
    if (box.classList.contains("open")) { if (build() === 0) box.classList.remove("open"); }
  }

  function updateIncomeSourceOptions() {
    renderQuickChips("income-source-chips", "income-quick-source", rankedValues(state.incomes, "source", new Set(state.hiddenChips.income)), "income");
    const datalist = document.getElementById("income-source-list");
    const unique = [...new Set(state.incomes.map(i => i.source).filter(Boolean))];
    datalist.innerHTML = unique.map(s => `<option value="${escapeHtml(s)}"></option>`).join("");
  }

  function openIncomeSheet(entry) {
    editingIncomeId = entry.id;
    incomeDateInput.value = entry.date;
    incomeAmountInput.value = entry.amount;
    incomeSourceInput.value = entry.source;
    updateIncomeSourceOptions();
    openSheet("sheet-income");
  }

  document.getElementById("income-save-btn").addEventListener("click", () => {
    if (!editingIncomeId) return;
    const entry = state.incomes.find(i => i.id === editingIncomeId);
    entry.date = incomeDateInput.value || entry.date;
    entry.amount = Number(incomeAmountInput.value) || 0;
    entry.source = incomeSourceInput.value.trim();
    saveState();
    closeSheet("sheet-income");
    renderIncomeView();
    renderGoals();
    renderHome();
  });

  // 常時表示のクイック入力フォーム
  const incomeQuickDate = document.getElementById("income-quick-date");
  const incomeQuickAmount = document.getElementById("income-quick-amount");
  const incomeQuickSource = document.getElementById("income-quick-source");
  incomeQuickDate.value = dateKey(new Date());

  function addIncomeQuick() {
    const amount = Number(incomeQuickAmount.value) || 0;
    if (amount <= 0) { incomeQuickAmount.focus(); return; }
    const date = incomeQuickDate.value || dateKey(new Date());
    const source = incomeQuickSource.value.trim();
    state.incomes.push({ id: uid(), date, amount, source });
    saveState();
    incomeQuickAmount.value = "";
    incomeQuickSource.value = "";
    incomeQuickAmount.focus();
    renderIncomeView();
    renderGoals();
    renderHome();
  }
  document.getElementById("income-quick-add-btn").addEventListener("click", addIncomeQuick);
  incomeQuickSource.addEventListener("keydown", (e) => { if (e.key === "Enter") addIncomeQuick(); });

  incomeDeleteBtn.addEventListener("click", () => {
    if (!editingIncomeId) return;
    state.incomes = state.incomes.filter(i => i.id !== editingIncomeId);
    saveState();
    closeSheet("sheet-income");
    renderIncomeView();
    renderGoals();
    renderHome();
  });

  document.getElementById("income-month-prev").addEventListener("click", () => {
    incomeView.month -= 1;
    if (incomeView.month < 0) { incomeView.month = 11; incomeView.year -= 1; }
    renderIncomeView();
  });
  document.getElementById("income-month-next").addEventListener("click", () => {
    incomeView.month += 1;
    if (incomeView.month > 11) { incomeView.month = 0; incomeView.year += 1; }
    renderIncomeView();
  });

  function renderLedgerList(listEl, emptyEl, entries, kind) {
    listEl.innerHTML = "";
    emptyEl.classList.toggle("show", entries.length === 0);
    entries.slice().sort((a, b) => b.date.localeCompare(a.date)).forEach(entry => {
      const li = document.createElement("li");
      li.className = "ledger-row";
      const d = parseDateKey(entry.date);
      const label = kind === "income" ? entry.source : entry.category;
      li.innerHTML = `
        <div class="ledger-date">${d.getMonth() + 1}/${d.getDate()}(${WEEKDAY_LABELS[d.getDay()]})</div>
        <div class="ledger-source"></div>
        <div class="ledger-amount ${kind}-amount">${kind === "income" ? "+" : "-"}${formatYen(entry.amount)}</div>
      `;
      li.querySelector(".ledger-source").textContent = label || (kind === "income" ? "Income" : "Expense");
      li.addEventListener("click", () => {
        if (kind === "income") openIncomeSheet(entry); else openExpenseSheet(entry);
      });
      listEl.appendChild(li);
    });
  }

  function renderIncomeView() {
    updateIncomeSourceOptions();
    document.getElementById("income-month-label").textContent = formatMonthYear(incomeView.year, incomeView.month);

    const monthEntries = state.incomes.filter(i => {
      const d = parseDateKey(i.date);
      return d.getFullYear() === incomeView.year && d.getMonth() === incomeView.month;
    });
    renderLedgerList(document.getElementById("income-list"), document.getElementById("income-empty"), monthEntries, "income");

    const monthTotal = monthEntries.reduce((s, i) => s + i.amount, 0);
    document.getElementById("income-month-total-stat").textContent = formatYen(monthTotal);
    document.getElementById("income-list-total").textContent = formatYen(monthTotal);

    const yearEntries = state.incomes.filter(i => parseDateKey(i.date).getFullYear() === incomeView.year);
    const yearTotal = yearEntries.reduce((s, i) => s + i.amount, 0);
    document.getElementById("income-year-total-label").textContent = `${incomeView.year} Total`;
    document.getElementById("income-year-total-stat").textContent = formatYen(yearTotal);

    const dailyAmounts = dailyAmountsForMonth(monthEntries, incomeView.year, incomeView.month);
    drawBarChart(document.getElementById("income-chart"), dailyAmounts, todayHighlightIndex(incomeView.year, incomeView.month), "--success", (i) => `${i + 1}`);
  }

  /** 指定月の日数分の配列を作り、entries を日ごとに合計する */
  function dailyAmountsForMonth(entries, year, month) {
    const count = new Date(year, month + 1, 0).getDate();
    return Array.from({ length: count }, (_, i) =>
      entries.filter(e => parseDateKey(e.date).getDate() === i + 1).reduce((s, e) => s + e.amount, 0)
    );
  }

  /** 表示中の月が今日を含む場合、今日の日(0始まり)のインデックスを返す。それ以外は -1 */
  function todayHighlightIndex(year, month) {
    const now = new Date();
    if (year !== now.getFullYear() || month !== now.getMonth()) return -1;
    return now.getDate() - 1;
  }

  window.addEventListener("resize", () => {
    if (views.income.classList.contains("active")) renderIncomeView();
  });

  // ---------------------------------------------------------------------
  // EXPENSE (daily entries + monthly/yearly view)
  // ---------------------------------------------------------------------
  let expenseView = { year: today.getFullYear(), month: today.getMonth() };
  const expenseDateInput = document.getElementById("expense-date-input");
  const expenseAmountInput = document.getElementById("expense-amount-input");
  const expenseCategoryInput = document.getElementById("expense-category-input");
  const expenseDeleteBtn = document.getElementById("expense-delete-btn");
  let editingExpenseId = null;

  const DEFAULT_EXPENSE_CATEGORIES = ["Groceries", "Rent", "Transport", "Utilities", "Entertainment", "Health", "Other"];

  function updateExpenseCategoryOptions() {
    // 月初に自動追加される固定費(家賃など)と、非表示にしたものはタブに出さない
    const excluded = new Set([...RECURRING_MONTHLY_EXPENSES.map(r => r.category), ...state.hiddenChips.expense]);
    renderQuickChips("expense-category-chips", "expense-quick-category", rankedValues(state.expenses, "category", excluded), "expense");
    const datalist = document.getElementById("expense-category-list");
    const used = state.expenses.map(e => e.category).filter(Boolean);
    const unique = [...new Set([...DEFAULT_EXPENSE_CATEGORIES, ...used])];
    datalist.innerHTML = unique.map(c => `<option value="${escapeHtml(c)}"></option>`).join("");
  }

  function openExpenseSheet(entry) {
    editingExpenseId = entry.id;
    expenseDateInput.value = entry.date;
    expenseAmountInput.value = entry.amount;
    expenseCategoryInput.value = entry.category;
    updateExpenseCategoryOptions();
    openSheet("sheet-expense");
  }

  document.getElementById("expense-save-btn").addEventListener("click", () => {
    if (!editingExpenseId) return;
    const entry = state.expenses.find(e => e.id === editingExpenseId);
    entry.date = expenseDateInput.value || entry.date;
    entry.amount = Number(expenseAmountInput.value) || 0;
    entry.category = expenseCategoryInput.value.trim();
    saveState();
    closeSheet("sheet-expense");
    renderExpenseView();
    renderHome();
  });

  // 常時表示のクイック入力フォーム
  const expenseQuickDate = document.getElementById("expense-quick-date");
  const expenseQuickAmount = document.getElementById("expense-quick-amount");
  const expenseQuickCategory = document.getElementById("expense-quick-category");
  expenseQuickDate.value = dateKey(new Date());

  function addExpenseQuick() {
    const amount = Number(expenseQuickAmount.value) || 0;
    if (amount <= 0) { expenseQuickAmount.focus(); return; }
    const date = expenseQuickDate.value || dateKey(new Date());
    const category = expenseQuickCategory.value.trim();
    state.expenses.push({ id: uid(), date, amount, category });
    saveState();
    expenseQuickAmount.value = "";
    expenseQuickCategory.value = "";
    expenseQuickAmount.focus();
    renderExpenseView();
    renderHome();
  }
  document.getElementById("expense-quick-add-btn").addEventListener("click", addExpenseQuick);
  expenseQuickCategory.addEventListener("keydown", (e) => { if (e.key === "Enter") addExpenseQuick(); });

  expenseDeleteBtn.addEventListener("click", () => {
    if (!editingExpenseId) return;
    state.expenses = state.expenses.filter(e => e.id !== editingExpenseId);
    saveState();
    closeSheet("sheet-expense");
    renderExpenseView();
    renderHome();
  });

  document.getElementById("expense-month-prev").addEventListener("click", () => {
    expenseView.month -= 1;
    if (expenseView.month < 0) { expenseView.month = 11; expenseView.year -= 1; }
    renderExpenseView();
  });
  document.getElementById("expense-month-next").addEventListener("click", () => {
    expenseView.month += 1;
    if (expenseView.month > 11) { expenseView.month = 0; expenseView.year += 1; }
    renderExpenseView();
  });

  function renderExpenseView() {
    updateExpenseCategoryOptions();
    document.getElementById("expense-month-label").textContent = formatMonthYear(expenseView.year, expenseView.month);

    const monthEntries = state.expenses.filter(e => {
      const d = parseDateKey(e.date);
      return d.getFullYear() === expenseView.year && d.getMonth() === expenseView.month;
    });
    renderLedgerList(document.getElementById("expense-list"), document.getElementById("expense-empty"), monthEntries, "expense");

    const monthTotal = monthEntries.reduce((s, e) => s + e.amount, 0);
    document.getElementById("expense-month-total-stat").textContent = formatYen(monthTotal);
    document.getElementById("expense-list-total").textContent = formatYen(monthTotal);

    const yearEntries = state.expenses.filter(e => parseDateKey(e.date).getFullYear() === expenseView.year);
    const yearTotal = yearEntries.reduce((s, e) => s + e.amount, 0);
    document.getElementById("expense-year-total-label").textContent = `${expenseView.year} Total`;
    document.getElementById("expense-year-total-stat").textContent = formatYen(yearTotal);

    const dailyAmounts = dailyAmountsForMonth(monthEntries, expenseView.year, expenseView.month);
    drawBarChart(document.getElementById("expense-chart"), dailyAmounts, todayHighlightIndex(expenseView.year, expenseView.month), "--danger", (i) => `${i + 1}`);
  }

  window.addEventListener("resize", () => {
    if (views.expense.classList.contains("active")) renderExpenseView();
  });

  function drawBarChart(canvas, values, highlightIndex, highlightColorVar, labelFn) {
    const dpr = window.devicePixelRatio || 1;
    const rect = canvas.getBoundingClientRect();
    const w = rect.width || 320;
    const h = 180;
    canvas.width = w * dpr;
    canvas.height = h * dpr;
    const ctx = canvas.getContext("2d");
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, w, h);

    const padding = { top: 12, right: 8, bottom: 18, left: 44 };
    const plotW = w - padding.left - padding.right;
    const plotH = h - padding.top - padding.bottom;
    const maxVal = Math.max(1, ...values);

    const styles = getComputedStyle(document.documentElement);
    const highlight = styles.getPropertyValue(highlightColorVar).trim() || "#6c4fd6";
    const gridColor = styles.getPropertyValue("--border").trim() || "#e7e3f5";
    const labelColor = styles.getPropertyValue("--text-secondary").trim() || "#6b6580";

    ctx.strokeStyle = gridColor;
    ctx.lineWidth = 1;
    ctx.font = "10px -apple-system, sans-serif";
    ctx.fillStyle = labelColor;
    ctx.textBaseline = "middle";
    [0, 0.5, 1].forEach(f => {
      const y = padding.top + plotH * (1 - f);
      ctx.beginPath();
      ctx.setLineDash([3, 3]);
      ctx.moveTo(padding.left, y);
      ctx.lineTo(w - padding.right, y);
      ctx.stroke();
      ctx.setLineDash([]);
      const label = f === 0 ? "¥0" : `¥${Math.round((maxVal * f) / 1000).toLocaleString("ja-JP")}k`;
      ctx.fillText(label, 2, y);
    });

    const count = values.length;
    const barSlot = plotW / count;
    const barWidth = Math.max(2, barSlot * (count > 20 ? 0.65 : 0.55));
    const labelStep = Math.max(1, Math.ceil(count / 8));
    ctx.textAlign = "center";
    ctx.textBaseline = "top";
    values.forEach((v, i) => {
      const barH = maxVal === 0 ? 0 : (v / maxVal) * plotH;
      const x = padding.left + barSlot * i + (barSlot - barWidth) / 2;
      const y = padding.top + plotH - barH;
      ctx.fillStyle = i === highlightIndex ? highlight : hexToRgba(highlight, 0.4);
      ctx.beginPath();
      const r = Math.min(4, barWidth / 2);
      ctx.moveTo(x, y + barH);
      ctx.lineTo(x, y + r);
      ctx.arcTo(x, y, x + r, y, r);
      ctx.lineTo(x + barWidth - r, y);
      ctx.arcTo(x + barWidth, y, x + barWidth, y + r, r);
      ctx.lineTo(x + barWidth, y + barH);
      ctx.closePath();
      if (i === highlightIndex) {
        ctx.shadowColor = hexToRgba(highlight, 0.7);
        ctx.shadowBlur = 10;
      }
      ctx.fill();
      ctx.shadowBlur = 0;

      if (i % labelStep === 0 || i === count - 1) {
        ctx.fillStyle = labelColor;
        ctx.font = "9.5px -apple-system, sans-serif";
        ctx.fillText(labelFn(i), x + barWidth / 2, padding.top + plotH + 4);
      }
    });
  }

  // ---------------------------------------------------------------------
  // HOME (growth ring + all-time chart + 収支 + per-goal progress)
  // ---------------------------------------------------------------------
  function todayRate() {
    const todayOnly = dateOnly(new Date());
    const s = dayStats(todayOnly, state.habits);
    return s.total === 0 ? 0 : s.done / s.total;
  }

  function renderRing() {
    const rate = todayRate();
    const circumference = 2 * Math.PI * 84;
    const ringFg = document.getElementById("ring-fg");
    ringFg.style.strokeDashoffset = String(circumference * (1 - rate));
    document.getElementById("ring-percent").textContent = `${Math.round(rate * 100)}%`;
  }

  function drawAreaChart(canvas, points, colorVarName) {
    if (points.length < 2) { canvas.parentElement.style.display = "none"; return; }
    canvas.parentElement.style.display = "block";

    const dpr = window.devicePixelRatio || 1;
    const rect = canvas.getBoundingClientRect();
    const w = rect.width || 320;
    const h = 180;
    canvas.width = w * dpr;
    canvas.height = h * dpr;
    const ctx = canvas.getContext("2d");
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, w, h);

    const padding = { top: 12, right: 10, bottom: 8, left: 34 };
    const plotW = w - padding.left - padding.right;
    const plotH = h - padding.top - padding.bottom;

    const styles = getComputedStyle(document.documentElement);
    const color = styles.getPropertyValue(colorVarName).trim() || "#2ea36b";
    const gridColor = styles.getPropertyValue("--border").trim() || "#e7e3f5";
    const labelColor = styles.getPropertyValue("--text-secondary").trim() || "#6b6580";

    ctx.strokeStyle = gridColor;
    ctx.lineWidth = 1;
    ctx.font = "10px -apple-system, sans-serif";
    ctx.fillStyle = labelColor;
    ctx.textBaseline = "middle";
    [0.25, 0.5, 0.75].forEach(f => {
      const y = padding.top + plotH * (1 - f);
      ctx.beginPath();
      ctx.setLineDash([3, 3]);
      ctx.moveTo(padding.left, y);
      ctx.lineTo(w - padding.right, y);
      ctx.stroke();
      ctx.setLineDash([]);
      ctx.fillText(`${Math.round(f * 100)}%`, 2, y);
    });

    const xFor = (i) => padding.left + (plotW * i) / (points.length - 1);
    const yFor = (rate) => padding.top + plotH * (1 - rate);

    ctx.beginPath();
    ctx.moveTo(xFor(0), yFor(points[0].rate));
    points.forEach((p, i) => ctx.lineTo(xFor(i), yFor(p.rate)));
    ctx.lineTo(xFor(points.length - 1), padding.top + plotH);
    ctx.lineTo(xFor(0), padding.top + plotH);
    ctx.closePath();
    const gradient = ctx.createLinearGradient(0, padding.top, 0, padding.top + plotH);
    gradient.addColorStop(0, hexToRgba(color, 0.35));
    gradient.addColorStop(1, hexToRgba(color, 0));
    ctx.fillStyle = gradient;
    ctx.fill();

    ctx.beginPath();
    points.forEach((p, i) => {
      const x = xFor(i), y = yFor(p.rate);
      if (i === 0) ctx.moveTo(x, y); else ctx.lineTo(x, y);
    });
    ctx.strokeStyle = color;
    ctx.lineWidth = 2.5;
    ctx.lineJoin = "round";
    ctx.lineCap = "round";
    ctx.shadowColor = hexToRgba(color, 0.85);
    ctx.shadowBlur = 8;
    ctx.stroke();
    ctx.shadowBlur = 0;

    const lastX = xFor(points.length - 1), lastY = yFor(points[points.length - 1].rate);
    ctx.beginPath();
    ctx.arc(lastX, lastY, 4, 0, Math.PI * 2);
    ctx.fillStyle = color;
    ctx.shadowColor = hexToRgba(color, 0.9);
    ctx.shadowBlur = 10;
    ctx.fill();
    ctx.shadowBlur = 0;
  }

  function hexToRgba(hex, alpha) {
    const h = hex.replace("#", "");
    const bigint = parseInt(h.length === 3 ? h.split("").map(c => c + c).join("") : h, 16);
    const r = (bigint >> 16) & 255, g = (bigint >> 8) & 255, b = bigint & 255;
    return `rgba(${r},${g},${b},${alpha})`;
  }

  /** 指定年月の収入合計・支出合計 */
  function monthlyBalance(year, month) {
    const incomeTotal = state.incomes
      .filter(i => { const d = parseDateKey(i.date); return d.getFullYear() === year && d.getMonth() === month; })
      .reduce((s, i) => s + i.amount, 0);
    const expenseTotal = state.expenses
      .filter(e => { const d = parseDateKey(e.date); return d.getFullYear() === year && d.getMonth() === month; })
      .reduce((s, e) => s + e.amount, 0);
    return { incomeTotal, expenseTotal, net: incomeTotal - expenseTotal };
  }

  document.getElementById("view-report-btn").addEventListener("click", () => {
    const now = new Date();
    showMonthlyReport(now.getFullYear(), now.getMonth(), false);
    closeSheet("sheet-settings");
  });

  // --- Daily Quests(チェックすると消える。未達成のものは日をまたいでも残り続ける) ---
  function getTodayTasks() {
    return state.todayTasks;
  }

  function renderTodayTasks() {
    const tasks = getTodayTasks();
    const list = document.getElementById("today-task-list");
    list.innerHTML = "";
    document.getElementById("today-task-empty").classList.toggle("show", tasks.length === 0);
    tasks.forEach(task => {
      const li = document.createElement("li");
      li.className = "today-task-row";
      li.innerHTML = `<button type="button" class="today-task-check"><span class="box">✓</span></button><span class="today-task-text"></span>`;
      li.querySelector(".today-task-text").textContent = task.text;
      li.querySelector(".today-task-check").addEventListener("click", () => {
        state.todayTasks = state.todayTasks.filter(t => t.id !== task.id);
        // 画面からは消えるが、Googleシートの「やること」に履歴として残すため記録しておく
        state.completedTasks.push({ id: task.id, text: task.text, date: task.date, doneAt: new Date().toISOString() });
        saveState();
        renderTodayTasks();
      });
      list.appendChild(li);
    });
  }

  function addTodayTaskFromInput() {
    const input = document.getElementById("task-quick-input");
    const text = input.value.trim();
    if (!text) return;
    state.todayTasks.push({ id: uid(), text, date: dateKey(new Date()) });
    saveState();
    input.value = "";
    renderTodayTasks();
  }
  document.getElementById("task-quick-add-btn").addEventListener("click", addTodayTaskFromInput);
  document.getElementById("task-quick-input").addEventListener("keydown", (e) => {
    if (e.key === "Enter") addTodayTaskFromInput();
  });

  // --- 今日の気持ち(消さずに記録として貯める。連携中ならGoogle Sheetsにも即時保存) ---
  function renderEmotionLog() {
    const list = document.getElementById("emotion-log-list");
    list.innerHTML = "";
    const entries = state.emotionLogs.slice().sort((a, b) => b.createdAt.localeCompare(a.createdAt)).slice(0, 30);
    document.getElementById("emotion-log-empty").classList.toggle("show", entries.length === 0);
    entries.forEach(entry => {
      const row = document.createElement("div");
      row.className = "emotion-log-row";
      const d = parseDateKey(entry.date);
      row.innerHTML = `<div class="emotion-log-date"></div><div class="emotion-log-text"></div>`;
      row.querySelector(".emotion-log-date").textContent = `${d.getMonth() + 1}/${d.getDate()}(${WEEKDAY_LABELS[d.getDay()]})`;
      row.querySelector(".emotion-log-text").textContent = entry.text;
      if (state.googleClientId) {
        const badge = document.createElement("div");
        badge.className = "emotion-log-sync" + (entry.syncedToSheets ? " synced" : "");
        badge.textContent = entry.syncedToSheets ? "☁️ Saved to Sheets" : "Not synced";
        row.appendChild(badge);
      }
      list.appendChild(row);
    });
  }

  function showEmotionSyncFeedback(text) {
    const el = document.getElementById("emotion-sync-feedback");
    el.textContent = text;
    el.classList.toggle("show", !!text);
  }

  document.getElementById("emotion-save-btn").addEventListener("click", async () => {
    const input = document.getElementById("emotion-input");
    const text = input.value.trim();
    if (!text) return;
    const entry = { id: uid(), text, date: dateKey(new Date()), createdAt: new Date().toISOString(), syncedToSheets: false };
    state.emotionLogs.push(entry);
    saveState();
    input.value = "";
    renderEmotionLog();

    if (!isSheetConnected()) return;

    const btn = document.getElementById("emotion-save-btn");
    btn.disabled = true;
    showEmotionSyncFeedback("Saving to Google Sheets…");
    // 保存時の saveState() で自動同期が始まっている。終わるのを待って結果を表示する
    await waitForSheetIdle();
    btn.disabled = false;
    renderEmotionLog();
    if (entry.syncedToSheets) {
      showEmotionSyncFeedback("Saved to Google Sheets");
    } else {
      showEmotionSyncFeedback("Couldn't save to Google Sheets yet. Tap the ☁ badge to retry.");
    }
  });

  function renderHome() {
    renderRing();
    renderTodayTasks();
    renderEmotionLog();
  }

  // ---------------------------------------------------------------------
  // 月次レポート
  // ---------------------------------------------------------------------
  function groupSum(entries, keyFn) {
    const map = new Map();
    entries.forEach(e => {
      const key = keyFn(e) || "Other";
      map.set(key, (map.get(key) || 0) + e.amount);
    });
    return [...map.entries()].sort((a, b) => b[1] - a[1]);
  }

  function showMonthlyReport(year, month, isAutoPopup) {
    const { incomeTotal, expenseTotal, net } = monthlyBalance(year, month);
    const monthEntries = {
      incomes: state.incomes.filter(i => { const d = parseDateKey(i.date); return d.getFullYear() === year && d.getMonth() === month; }),
      expenses: state.expenses.filter(e => { const d = parseDateKey(e.date); return d.getFullYear() === year && d.getMonth() === month; }),
    };
    const habitRate = monthlyHabitRate(year, month);
    const bySource = groupSum(monthEntries.incomes, i => i.source);
    const byCategory = groupSum(monthEntries.expenses, e => e.category);

    const isCurrentMonth = year === today.getFullYear() && month === today.getMonth();
    document.getElementById("report-title").textContent = `${formatMonthYear(year, month)} Report${isCurrentMonth ? " (in progress)" : ""}`;

    let html = `
      <div class="report-summary">
        <div class="balance-item"><div class="balance-label">Income</div><div class="balance-value income">${formatYen(incomeTotal)}</div></div>
        <div class="balance-item"><div class="balance-label">Expense</div><div class="balance-value expense">${formatYen(expenseTotal)}</div></div>
        <div class="balance-item"><div class="balance-label">Net</div><div class="balance-value net ${net >= 0 ? "positive" : "negative"}">${formatYen(net)}</div></div>
      </div>
      <div class="report-section-title">Habit average this month</div>
      <div class="report-list-row"><span>${habitRate}%</span></div>
    `;

    html += `<div class="report-section-title">Income breakdown</div>`;
    html += bySource.length
      ? bySource.map(([name, total]) => `<div class="report-list-row"><span>${escapeHtml(name)}</span><span class="report-row-value">${formatYen(total)}</span></div>`).join("")
      : `<p class="empty-note show">No income this month</p>`;

    html += `<div class="report-section-title">Expense breakdown</div>`;
    html += byCategory.length
      ? byCategory.map(([name, total]) => `<div class="report-list-row"><span>${escapeHtml(name)}</span><span class="report-row-value">${formatYen(total)}</span></div>`).join("")
      : `<p class="empty-note show">No expenses this month</p>`;

    if (isAutoPopup) {
      html += `<p class="empty-note show" style="margin-top:16px">Last month just wrapped up, so here's its report automatically.</p>`;
    }

    document.getElementById("report-body").innerHTML = html;
    openSheet("sheet-report");
  }

  /** 前回アプリを開いてから月が変わっていたら、固定費(家賃・携帯代など)を新しい月の1日付けで自動追加する。
   *  初回起動時は過去分を遡って追加しないよう、今月を基準として記録するだけにする。 */
  function maybeAddRecurringExpenses() {
    const curKey = monthKeyNum(today.getFullYear(), today.getMonth());
    if (state.lastRecurringExpenseMonth === null) {
      state.lastRecurringExpenseMonth = curKey;
      saveState();
      return;
    }
    if (state.lastRecurringExpenseMonth === curKey) return;

    const dateStr = `${today.getFullYear()}-${pad2(today.getMonth() + 1)}-01`;
    RECURRING_MONTHLY_EXPENSES.forEach(item => {
      state.expenses.push({ id: uid(), date: dateStr, amount: item.amount, category: item.category });
    });
    state.lastRecurringExpenseMonth = curKey;
    saveState();
  }

  /** 前回アプリを開いてから月が変わっていたら、直前の月のレポートを自動表示する。
   *  ただしこれは「アプリを開いたタイミング」での判定であり、月末ちょうどに通知されるわけではない。 */
  function maybeShowMonthlyReport() {
    const curKey = monthKeyNum(today.getFullYear(), today.getMonth());
    if (state.lastSeenReportMonth === null) {
      state.lastSeenReportMonth = curKey;
      saveState();
      return;
    }
    if (state.lastSeenReportMonth === curKey) return;

    const prevKey = state.lastSeenReportMonth;
    const prevYear = Math.floor(prevKey / 12);
    const prevMonth = prevKey % 12;
    const hasData =
      state.incomes.some(i => { const d = parseDateKey(i.date); return d.getFullYear() === prevYear && d.getMonth() === prevMonth; }) ||
      state.expenses.some(e => { const d = parseDateKey(e.date); return d.getFullYear() === prevYear && d.getMonth() === prevMonth; }) ||
      state.habits.some(h => h.completedDates.some(k => { const d = parseDateKey(k); return d.getFullYear() === prevYear && d.getMonth() === prevMonth; }));

    state.lastSeenReportMonth = curKey;
    saveState();

    if (hasData) showMonthlyReport(prevYear, prevMonth, true);

    // 前の月の最終状態も含め、未反映の月は自動同期(scheduleSheetAutoSync)が拾う
    scheduleSheetAutoSync();
  }

  // ---------------------------------------------------------------------
  // Google Sheets 連携(収入・支出の取引明細を月ごとに自動送信)
  // ---------------------------------------------------------------------
  const GOOGLE_SHEETS_SCOPE = "https://www.googleapis.com/auth/spreadsheets";
  // Google Sheets側の表記は日本語で統一する(アプリ本体のUIは英語のまま)
  const SPREADSHEET_TITLE = "成長クエスト家計簿";
  const SHEET_TX = "取引";
  const SHEET_MOODS = "気持ち";
  const SHEET_SUMMARY = "サマリー";
  const TYPE_INCOME = "収入";
  const TYPE_EXPENSE = "支出";
  let googleTokenClient = null;
  let googleAccessToken = null;
  let googleTokenExpiresAt = 0;

  function isGisReady() {
    return typeof google !== "undefined" && google.accounts && google.accounts.oauth2;
  }

  function ensureTokenClient() {
    if (!isGisReady() || !state.googleClientId) return null;
    if (!googleTokenClient || googleTokenClient.__clientId !== state.googleClientId) {
      googleTokenClient = google.accounts.oauth2.initTokenClient({
        client_id: state.googleClientId,
        scope: GOOGLE_SHEETS_SCOPE,
        callback: () => {},
      });
      googleTokenClient.__clientId = state.googleClientId;
    }
    return googleTokenClient;
  }

  /** アクセストークンを取得する。interactive=false なら、既存のGoogleセッションがある場合のみ
   *  ポップアップなしで取得を試み、失敗したら null を返す(ブラウザのポップアップブロックを避けるため)。 */
  let googleTokenInFlight = null;
  function requestGoogleToken(interactive) {
    if (googleAccessToken && Date.now() < googleTokenExpiresAt) return Promise.resolve(googleAccessToken);
    // GISのトークンクライアントはコールバックが1つしか持てないため、同時に複数要求しない
    if (googleTokenInFlight) return googleTokenInFlight;

    let settledEarly = false;
    const p = new Promise((resolve) => {
      const client = ensureTokenClient();
      if (!client) { settledEarly = true; resolve(null); return; }

      let settled = false;
      const finish = (value) => {
        if (settled) return;
        settled = true;
        settledEarly = true;
        clearTimeout(timeoutId);
        googleTokenInFlight = null;
        resolve(value);
      };
      // ポップアップがブロックされた場合など、コールバックが一切呼ばれないケースがあるため
      // 一定時間で必ず抜けられるようにする
      const timeoutId = setTimeout(() => finish(null), 20000);

      client.callback = (resp) => {
        if (!resp || resp.error) { finish(null); return; }
        googleAccessToken = resp.access_token;
        googleTokenExpiresAt = Date.now() + (Number(resp.expires_in || 3600) * 1000 - 60000);
        finish(googleAccessToken);
      };
      try {
        // "consent" だと毎回フル同意画面を強制してしまい、短時間に何度も叩くとGoogle側の
        // 連続認可リクエストに対するレート制限に引っかかりやすい。空文字ならGoogle側が状況に応じて判断する。
        client.requestAccessToken({ prompt: "" });
      } catch (e) {
        finish(null);
      }
    });
    if (!settledEarly) googleTokenInFlight = p;
    return p;
  }

  /** A1表記のシート名は常にシングルクォートで囲む(数字始まりの「2026年9月」等も安全に扱える) */
  function a1(title, range) { return `'${String(title).replace(/'/g, "''")}'!${range}`; }
  function colLetter(n) { let s = ""; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }

  /** APIのエラー応答から原因メッセージを取り出して Error にする(画面に出して原因を特定できるように) */
  async function apiError(res, label) {
    let detail = "";
    try { const j = await res.json(); detail = j && j.error && j.error.message ? j.error.message : ""; } catch (e) { /* 本文なし */ }
    return new Error(`${label}: ${res.status}${detail ? " " + detail : ""}`);
  }

  /** シートの先頭(A1)から rows をそのまま書き込む。列幅・行数ぶんの明示的な範囲を指定し、RAWで解釈ずれを避ける */
  async function putRows(token, sheetTitle, rows) {
    const width = Math.max(1, ...rows.map(r => r.length));
    const range = a1(sheetTitle, `A1:${colLetter(width)}${rows.length}`);
    return fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}/values/${encodeURIComponent(range)}?valueInputOption=RAW`,
      { method: "PUT", headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" }, body: JSON.stringify({ range, majorDimension: "ROWS", values: rows }) }
    );
  }

  /** シートの値を全消去する(列だけ指定して行数の上限に依存しない) */
  async function clearSheetValues(token, sheetTitle, lastCol) {
    const range = a1(sheetTitle, `A:${lastCol}`);
    return fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}/values/${encodeURIComponent(range)}:clear`,
      { method: "POST", headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" }, body: "{}" }
    );
  }

  async function ensureSpreadsheet(token) {
    if (state.googleSpreadsheetId) return state.googleSpreadsheetId;
    const res = await fetch("https://sheets.googleapis.com/v4/spreadsheets", {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({
        properties: { title: SPREADSHEET_TITLE },
        sheets: [
          { properties: { title: SHEET_SUMMARY } },
          { properties: { title: SHEET_MOODS } },
        ],
      }),
    });
    if (!res.ok) throw await apiError(res, `create spreadsheet failed`);
    const data = await res.json();
    state.googleSpreadsheetId = data.spreadsheetId;
    state.googleFeelingsSheetReady = true;
    state.googleSummarySheetReady = true;
    state.googleSheetMigratedJa = true; // 最初から日本語表記で作成しているので移行不要
    state.googleTxSplitByMonth = true; // 最初から月ごとのタブで作成しているので移行不要
    saveState();
    await appendRowsToRange(token, a1(SHEET_MOODS, "A:B"), [["日時", "内容"]]);
    try { const now = new Date(); await syncMonthTransactionsSheet(token, now.getFullYear(), now.getMonth()); } catch (e) { console.error("initial transactions failed", e); }
    try { await syncSummarySheet(token); } catch (e) { console.error("initial summary failed", e); }
    try { await applySheetFormatting(token); } catch (e) { console.error("initial sheet styling failed", e); }
    return state.googleSpreadsheetId;
  }

  /** 既存のスプレッドシートに「気持ち」シートがまだ無ければ追加する(スプレッドシート作成時にも
   *  一緒に作られるので、通常は新規作成時以外は再チェックのみで済む) */
  async function ensureFeelingsSheetTab(token) {
    if (state.googleFeelingsSheetReady) return;
    const metaRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}?fields=sheets.properties.title`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (!metaRes.ok) throw await apiError(metaRes, `get spreadsheet meta failed`);
    const meta = await metaRes.json();
    const hasFeelingsSheet = (meta.sheets || []).some(s => s.properties.title === SHEET_MOODS || s.properties.title === "Moods");
    if (!hasFeelingsSheet) {
      const batchRes = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}:batchUpdate`, {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({ requests: [{ addSheet: { properties: { title: SHEET_MOODS } } }] }),
      });
      if (!batchRes.ok) throw await apiError(batchRes, `add feelings sheet failed`);
      await appendRowsToRange(token, a1(SHEET_MOODS, "A:B"), [["日時", "内容"]]);
    }
    state.googleFeelingsSheetReady = true;
    saveState();
  }

  /** サマリータブがまだ無ければ、一番左のタブとして追加する */
  async function ensureSummarySheetTab(token) {
    if (state.googleSummarySheetReady) return;
    const metaRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}?fields=sheets.properties.title`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (!metaRes.ok) throw await apiError(metaRes, `get spreadsheet meta failed`);
    const meta = await metaRes.json();
    const hasSummary = (meta.sheets || []).some(s => s.properties.title === SHEET_SUMMARY);
    if (!hasSummary) {
      const batchRes = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}:batchUpdate`, {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({ requests: [{ addSheet: { properties: { title: SHEET_SUMMARY, index: 0 } } }] }),
      });
      if (!batchRes.ok) throw await apiError(batchRes, `add summary sheet failed`);
    }
    state.googleSummarySheetReady = true;
    saveState();
  }

  /** 古い英語表記(Transactions/Moods/Growth Quest Finances)で作られた既存のスプレッドシートを、
   *  タブ名・ヘッダー・種類の値(Income/Expense)ごと日本語に置き換える。一度だけ実行すればよい移行処理。 */
  async function migrateSheetNamesIfNeeded(token) {
    if (state.googleSheetMigratedJa) return;
    const metaRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}?fields=properties.title,sheets.properties(sheetId,title)`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (!metaRes.ok) throw await apiError(metaRes, `get spreadsheet meta failed`);
    const meta = await metaRes.json();
    const sheetsByTitle = {};
    (meta.sheets || []).forEach(s => { sheetsByTitle[s.properties.title] = s.properties; });

    const renameRequests = [];
    if (sheetsByTitle["Transactions"]) {
      renameRequests.push({ updateSheetProperties: { properties: { sheetId: sheetsByTitle["Transactions"].sheetId, title: SHEET_TX }, fields: "title" } });
    }
    if (sheetsByTitle["Moods"]) {
      renameRequests.push({ updateSheetProperties: { properties: { sheetId: sheetsByTitle["Moods"].sheetId, title: SHEET_MOODS }, fields: "title" } });
    }
    if (meta.properties && meta.properties.title !== SPREADSHEET_TITLE) {
      renameRequests.push({ updateSpreadsheetProperties: { properties: { title: SPREADSHEET_TITLE }, fields: "title" } });
    }
    if (renameRequests.length > 0) {
      const renameRes = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}:batchUpdate`, {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({ requests: renameRequests }),
      });
      if (!renameRes.ok) throw await apiError(renameRes, `rename sheets failed`);
    }

    // 旧「取引」タブ自体は migrateToMonthlyTransactionTabs が月ごとのタブへの移行時に削除するので、
    // ここではリネームだけ行えば十分。
    if (sheetsByTitle["Moods"]) {
      await fetch(
        `https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}/values/${encodeURIComponent(SHEET_MOODS + "!A1:B1")}?valueInputOption=USER_ENTERED`,
        { method: "PUT", headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" }, body: JSON.stringify({ values: [["日時", "内容"]] }) }
      );
    }

    state.googleSheetMigratedJa = true;
    saveState();
  }

  /** 収入・支出を月別/年別/全期間で集計し、サマリータブの中身をまるごと書き直す */
  function buildSummaryRows() {
    const monthMap = new Map();
    const yearMap = new Map();
    const addTo = (map, key, income, expense, extra) => {
      const cur = map.get(key) || { income: 0, expense: 0, ...extra };
      cur.income += income;
      cur.expense += expense;
      map.set(key, cur);
    };
    state.incomes.forEach(i => {
      const d = parseDateKey(i.date);
      const y = d.getFullYear(), m = d.getMonth();
      addTo(monthMap, `${y}-${pad2(m + 1)}`, i.amount, 0, { year: y, month: m });
      addTo(yearMap, y, i.amount, 0, {});
    });
    state.expenses.forEach(e => {
      const d = parseDateKey(e.date);
      const y = d.getFullYear(), m = d.getMonth();
      addTo(monthMap, `${y}-${pad2(m + 1)}`, 0, e.amount, { year: y, month: m });
      addTo(yearMap, y, 0, e.amount, {});
    });

    const monthRows = [...monthMap.keys()].sort().reverse().map(k => { // 新しい月が上
      const v = monthMap.get(k);
      return [`${v.year}年${v.month + 1}月`, v.income, v.expense, v.income - v.expense];
    });
    const yearRows = [...yearMap.keys()].sort((a, b) => b - a).map(y => { // 新しい年が上
      const v = yearMap.get(y);
      return [`${y}年 合計`, v.income, v.expense, v.income - v.expense];
    });
    const totalIncome = state.incomes.reduce((s, i) => s + i.amount, 0);
    const totalExpense = state.expenses.reduce((s, e) => s + e.amount, 0);

    const rows = [["年月", "収入", "支出", "差額"]];
    rows.push(...monthRows);
    rows.push(["", "", "", ""]);
    rows.push(["年別合計", "", "", ""]);
    rows.push(...yearRows);
    rows.push(["", "", "", ""]);
    rows.push(["全期間合計", totalIncome, totalExpense, totalIncome - totalExpense]);
    return rows;
  }

  /** サマリータブを、今わかっている収入・支出の全データから毎回まるごと再生成する */
  async function syncSummarySheet(token) {
    const rows = buildSummaryRows();
    const attempt = async () => {
      const clearRes = await clearSheetValues(token, SHEET_SUMMARY, "D");
      if (!clearRes.ok) return { res: clearRes, label: "サマリーのクリア失敗" };
      return { res: await putRows(token, SHEET_SUMMARY, rows), label: "サマリーの書き込み失敗" };
    };
    let r = await attempt();
    if (!r.res.ok && r.res.status === 400) {
      // タブが消えていた/名前が変わっていた場合に備えて、タブを作り直してから一度だけやり直す
      await ensureNamedSheetTab(token, SHEET_SUMMARY);
      r = await attempt();
    }
    if (!r.res.ok) throw await apiError(r.res, r.label);
    if (!state.sheetSyncSig.summaryFmt) {
      // 収入・支出・差額の列(B〜D)を3桁区切りにする。列全体への設定なので一度で足りる
      const sheetId = await ensureNamedSheetTab(token, SHEET_SUMMARY);
      const fmtRes = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}:batchUpdate`, {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({ requests: [{
          repeatCell: { range: { sheetId, startRowIndex: 1, startColumnIndex: 1, endColumnIndex: 4 },
            cell: { userEnteredFormat: { numberFormat: { type: "NUMBER", pattern: "#,##0" } } }, fields: "userEnteredFormat.numberFormat" },
        }] }),
      });
      if (!fmtRes.ok) throw await apiError(fmtRes, "サマリーの数字書式の適用失敗");
      state.sheetSyncSig.summaryFmt = "1";
    }
    state.sheetSyncSig.summary = hashString(JSON.stringify(rows));
    saveState();
  }

  /** 収入(A〜C列)と支出(E〜G列)を左右に分けた2次元配列を組み立てる。
   *  1行目=区分見出し、2行目=列見出し、以降データ、最終行=合計・差額。 */
  // 円グラフ用の集計表の位置(0始まりの列番号): W列=22, Z列=25
  const CHART_INC_COL = 22;
  const CHART_EXP_COL = 25;

  /** 内容(カテゴリ)ごとの合計を、金額の大きい順に返す。内容が空のものは「未分類」にまとめる */
  function categoryTotals(list, key) {
    const map = new Map();
    list.forEach(x => {
      const name = String(x[key] || "").trim() || "未分類";
      map.set(name, (map.get(name) || 0) + x.amount);
    });
    return [...map.entries()].sort((a, b) => b[1] - a[1]);
  }

  function buildIncomeExpenseGrid(incomes, expenses) {
    const incomeRows = incomes.slice().sort((a, b) => a.date.localeCompare(b.date))
      .map(i => [i.date, i.source || "", i.amount]);
    const expenseRows = expenses.slice().sort((a, b) => a.date.localeCompare(b.date))
      .map(e => [e.date, e.category || "", e.amount]);
    const rowCount = Math.max(incomeRows.length, expenseRows.length);

    const grid = [
      [TYPE_INCOME, "", "", "", TYPE_EXPENSE, "", ""],
      ["日付", "内容", "金額", "", "日付", "内容", "金額"],
    ];
    for (let i = 0; i < rowCount; i++) {
      const inc = incomeRows[i] || ["", "", ""];
      const exp = expenseRows[i] || ["", "", ""];
      grid.push([...inc, "", ...exp]);
    }
    const totalIncome = incomes.reduce((s, i) => s + i.amount, 0);
    const totalExpense = expenses.reduce((s, e) => s + e.amount, 0);
    grid.totalsStart = grid.length; // 「合計」行の位置(書式用。配列の添字ではないのでJSON化には影響しない)
    grid.push(["合計", "", totalIncome, "", "合計", "", totalExpense]);
    grid.push(["差額(収入-支出)", "", totalIncome - totalExpense, "", "", "", ""]);

    // 円グラフ用のカテゴリ別集計を、右端(W〜X列=収入 / Z〜AA列=支出)に置く
    const incCats = categoryTotals(incomes, "source");
    const expCats = categoryTotals(expenses, "category");
    grid.incCount = incCats.length;
    grid.expCount = expCats.length;
    const setCell = (r, c, v) => {
      while (grid.length <= r) grid.push([]);
      const row = grid[r];
      while (row.length <= c) row.push("");
      row[c] = v;
    };
    setCell(0, CHART_INC_COL, "収入カテゴリ別"); setCell(0, CHART_INC_COL + 1, "金額");
    setCell(0, CHART_EXP_COL, "支出カテゴリ別"); setCell(0, CHART_EXP_COL + 1, "金額");
    incCats.forEach(([name, amt], i) => { setCell(i + 1, CHART_INC_COL, name); setCell(i + 1, CHART_INC_COL + 1, amt); });
    expCats.forEach(([name, amt], i) => { setCell(i + 1, CHART_EXP_COL, name); setCell(i + 1, CHART_EXP_COL + 1, amt); });
    return grid;
  }

  /** "2026年8月" のようなタブ名を作る */
  function monthSheetTitle(year, month) { return `${year}年${month + 1}月`; }

  /** 指定の年月の収入・支出だけを抜き出したグリッドを組み立てる */
  function buildMonthGrid(year, month) {
    const incomes = state.incomes.filter(i => { const d = parseDateKey(i.date); return d.getFullYear() === year && d.getMonth() === month; });
    const expenses = state.expenses.filter(e => { const d = parseDateKey(e.date); return d.getFullYear() === year && d.getMonth() === month; });
    return buildIncomeExpenseGrid(incomes, expenses);
  }

  /** 指定タブの中身(A〜G列)をまるごとクリアしてから書き直す */
  async function writeGridToSheet(token, sheetTitle, grid) {
    const clearRes = await clearSheetValues(token, sheetTitle, "AA");
    if (!clearRes.ok) throw await apiError(clearRes, `「${sheetTitle}」のクリア失敗`);
    const res = await putRows(token, sheetTitle, grid);
    if (!res.ok) throw await apiError(res, `「${sheetTitle}」の書き込み失敗`);
  }

  const chartIdsBySheet = {}; // sheetId -> そのタブに既にある円グラフのID(作り直す時に消すため)

  /** 指定タブがまだ無ければ追加し、そのタブの sheetId を返す(月ごとの取引タブ用) */
  async function ensureNamedSheetTab(token, title) {
    const metaRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}?fields=sheets(properties(sheetId,title),charts(chartId))`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (!metaRes.ok) throw await apiError(metaRes, `get spreadsheet meta failed`);
    const meta = await metaRes.json();
    (meta.sheets || []).forEach(sh => { chartIdsBySheet[sh.properties.sheetId] = (sh.charts || []).map(c => c.chartId); });
    const found = (meta.sheets || []).find(s => s.properties.title === title);
    if (found) return found.properties.sheetId;
    const batchRes = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}:batchUpdate`, {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({ requests: [{ addSheet: { properties: { title } } }] }),
    });
    if (!batchRes.ok) throw await apiError(batchRes, `タブ「${title}」の追加失敗`);
    const batchData = await batchRes.json();
    chartIdsBySheet[batchData.replies[0].addSheet.properties.sheetId] = [];
    return batchData.replies[0].addSheet.properties.sheetId;
  }

  /** 月ごとの取引タブに、ヘッダー色付け・見出し固定・合計行の強調を適用する。
   *  行が増減すると合計行の位置が変わるので、先にデータ行の書式をリセットしてから付け直す。 */
  async function styleNamedTransactionsSheet(token, sheetId, grid) {
    const pieRange = (col, count) => ({ sources: [{ sheetId, startRowIndex: 1, endRowIndex: 1 + count, startColumnIndex: col, endColumnIndex: col + 1 }] });
    const pie = (title, col, count, anchorCol) => ({
      addChart: { chart: {
        spec: { title, pieChart: { legendPosition: "RIGHT_LEGEND", domain: { sourceRange: pieRange(col, count) }, series: { sourceRange: pieRange(col + 1, count) } } },
        position: { overlayPosition: { anchorCell: { sheetId, rowIndex: 1, columnIndex: anchorCol }, widthPixels: 460, heightPixels: 300 } },
      } },
    });
    const requests = [
      {
        repeatCell: {
          range: { sheetId, startRowIndex: 2, startColumnIndex: 0, endColumnIndex: 7 },
          cell: { userEnteredFormat: {} },
          fields: "userEnteredFormat(backgroundColor,textFormat)",
        },
      },
      ...transactionsHeaderStyleRequests(sheetId, grid.totalsStart),
      // カテゴリ別集計(グラフ用データ)の見出し・3桁区切り
      ...[CHART_INC_COL, CHART_EXP_COL].flatMap(col => [
        { repeatCell: { range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: col, endColumnIndex: col + 2 },
            cell: { userEnteredFormat: { textFormat: { bold: true }, backgroundColor: { red: 0.93, green: 0.93, blue: 0.93 } } }, fields: "userEnteredFormat(textFormat,backgroundColor)" } },
        { repeatCell: { range: { sheetId, startRowIndex: 1, startColumnIndex: col + 1, endColumnIndex: col + 2 },
            cell: { userEnteredFormat: { numberFormat: { type: "NUMBER", pattern: "#,##0" } } }, fields: "userEnteredFormat.numberFormat" } },
      ]),
      // 円グラフは毎回作り直す(古いものを消してから、今のデータで追加)
      ...(chartIdsBySheet[sheetId] || []).map(chartId => ({ deleteEmbeddedObject: { objectId: chartId } })),
    ];
    if (grid.incCount > 0) requests.push(pie("収入のカテゴリ別内訳", CHART_INC_COL, grid.incCount, 8));
    if (grid.expCount > 0) requests.push(pie("支出のカテゴリ別内訳", CHART_EXP_COL, grid.expCount, 14));
    const res = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}:batchUpdate`, {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({ requests }),
    });
    if (!res.ok) throw await apiError(res, "書式の適用失敗");
  }

  /** 指定の年月の取引タブを、用意→書き込み→色付けまでまとめて行う */
  async function syncMonthTransactionsSheet(token, year, month) {
    const title = monthSheetTitle(year, month);
    const sheetId = await ensureNamedSheetTab(token, title);
    const grid = buildMonthGrid(year, month);
    await writeGridToSheet(token, title, grid);
    await styleNamedTransactionsSheet(token, sheetId, grid);
    // 書き込みに成功した時点の内容を記録しておく(以降、この内容から変わったら未反映とみなす)
    state.sheetSyncSig[`${year}-${month}`] = hashString(JSON.stringify(grid));
    saveState();
    return title;
  }

  /** 旧レイアウト(収入・支出が1本の「取引」タブに混在)を使っていた場合、
   *  既存データがある月ごとにタブを作り直し、古い「取引」タブは削除する。一度だけ実行すればよい移行処理。 */
  async function migrateToMonthlyTransactionTabs(token) {
    if (state.googleTxSplitByMonth) return;
    const monthKeys = new Set();
    state.incomes.forEach(i => { const d = parseDateKey(i.date); monthKeys.add(`${d.getFullYear()}-${d.getMonth()}`); });
    state.expenses.forEach(e => { const d = parseDateKey(e.date); monthKeys.add(`${d.getFullYear()}-${d.getMonth()}`); });
    for (const key of monthKeys) {
      const [y, m] = key.split("-").map(Number);
      await syncMonthTransactionsSheet(token, y, m);
    }
    const props = await getSheetPropertiesMap(token);
    if (props[SHEET_TX]) {
      const delRes = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}:batchUpdate`, {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({ requests: [{ deleteSheet: { sheetId: props[SHEET_TX].sheetId } }] }),
      });
      if (!delRes.ok) throw await apiError(delRes, `delete old transactions sheet failed`);
    }
    state.googleTxSplitByMonth = true;
    saveState();
  }

  /** サインイン後や月次同期のたびに呼ぶ: 旧英語表記の移行・気持ち/サマリータブの用意までまとめて行う */
  async function ensureModernSheetLayout(token) {
    await migrateSheetNamesIfNeeded(token);
    await ensureFeelingsSheetTab(token);
    await ensureSummarySheetTab(token);
    await migrateToMonthlyTransactionTabs(token);
  }

  async function appendRowsToRange(token, sheetRange, rows) {
    const range = encodeURIComponent(sheetRange);
    const res = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}/values/${range}:append?valueInputOption=USER_ENTERED`,
      {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({ values: rows }),
      }
    );
    if (!res.ok) throw await apiError(res, `append failed`);
    return res.json();
  }

  /** シートのタイトル→properties(sheetId, gridProperties 等)のマップを取得する */
  async function getSheetPropertiesMap(token) {
    const res = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}?fields=sheets.properties(sheetId,title,gridProperties)`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (!res.ok) throw await apiError(res, `get spreadsheet meta failed`);
    const meta = await res.json();
    const map = {};
    (meta.sheets || []).forEach(s => { map[s.properties.title] = s.properties; });
    return map;
  }

  /** ヘッダー行の色付け・固定・列幅を整える(何度呼んでも安全)リクエストを作る */
  function headerStyleRequests(sheetId, columnCount) {
    return [
      {
        repeatCell: {
          range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: columnCount },
          cell: {
            userEnteredFormat: {
              backgroundColor: { red: 1, green: 0.427, blue: 0.161 },
              textFormat: { bold: true, fontSize: 11, foregroundColor: { red: 1, green: 1, blue: 1 } },
              horizontalAlignment: "CENTER",
              verticalAlignment: "MIDDLE",
            },
          },
          fields: "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)",
        },
      },
      {
        updateSheetProperties: {
          properties: { sheetId, gridProperties: { frozenRowCount: 1 } },
          fields: "gridProperties.frozenRowCount",
        },
      },
      {
        updateDimensionProperties: {
          range: { sheetId, dimension: "COLUMNS", startIndex: 0, endIndex: columnCount },
          properties: { pixelSize: 150 },
          fields: "pixelSize",
        },
      },
    ];
  }

  /** 取引タブ専用: 収入(A〜C列・緑)と支出(E〜G列・赤)を左右に分けた2段見出しの色付けリクエストを作る */
  function transactionsHeaderStyleRequests(sheetId, totalsStartRowIndex) {
    const bandCell = (bg, fg) => ({
      userEnteredFormat: {
        backgroundColor: bg,
        textFormat: { bold: true, fontSize: 11, foregroundColor: fg },
        horizontalAlignment: "CENTER",
        verticalAlignment: "MIDDLE",
      },
    });
    const fields = "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)";
    const white = { red: 1, green: 1, blue: 1 };
    const requests = [
      { repeatCell: { range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 3 }, cell: bandCell({ red: 0.24, green: 0.62, blue: 0.38 }, white), fields } },
      { repeatCell: { range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 4, endColumnIndex: 7 }, cell: bandCell({ red: 0.85, green: 0.29, blue: 0.22 }, white), fields } },
      { repeatCell: { range: { sheetId, startRowIndex: 1, endRowIndex: 2, startColumnIndex: 0, endColumnIndex: 3 }, cell: bandCell({ red: 0.86, green: 0.96, blue: 0.89 }, { red: 0.11, green: 0.35, blue: 0.19 }), fields } },
      { repeatCell: { range: { sheetId, startRowIndex: 1, endRowIndex: 2, startColumnIndex: 4, endColumnIndex: 7 }, cell: bandCell({ red: 1, green: 0.9, blue: 0.88 }, { red: 0.5, green: 0.1, blue: 0.06 }), fields } },
      { updateSheetProperties: { properties: { sheetId, gridProperties: { frozenRowCount: 2 } }, fields: "gridProperties.frozenRowCount" } },
      { updateDimensionProperties: { range: { sheetId, dimension: "COLUMNS", startIndex: 0, endIndex: 3 }, properties: { pixelSize: 130 }, fields: "pixelSize" } },
      { updateDimensionProperties: { range: { sheetId, dimension: "COLUMNS", startIndex: 3, endIndex: 4 }, properties: { pixelSize: 24 }, fields: "pixelSize" } },
      { updateDimensionProperties: { range: { sheetId, dimension: "COLUMNS", startIndex: 4, endIndex: 7 }, properties: { pixelSize: 130 }, fields: "pixelSize" } },
    ];
    // 金額列(C列・G列)を 12,345 のように3桁区切りで表示する(列全体に設定するので、今後増える行にも効く)
    const numFmt = { userEnteredFormat: { numberFormat: { type: "NUMBER", pattern: "#,##0" } } };
    [[2, 3], [6, 7]].forEach(([c0, c1]) => requests.push({
      repeatCell: { range: { sheetId, startRowIndex: 2, startColumnIndex: c0, endColumnIndex: c1 }, cell: numFmt, fields: "userEnteredFormat.numberFormat" },
    }));
    if (typeof totalsStartRowIndex === "number") {
      // 「合計」「差額」の2行を太字+薄い色の帯にして目立たせる
      requests.push({
        repeatCell: {
          range: { sheetId, startRowIndex: totalsStartRowIndex, endRowIndex: totalsStartRowIndex + 2, startColumnIndex: 0, endColumnIndex: 7 },
          cell: { userEnteredFormat: { backgroundColor: { red: 0.94, green: 0.94, blue: 0.94 }, textFormat: { bold: true } } },
          fields: "userEnteredFormat(backgroundColor,textFormat)",
        },
      });
    }
    return requests;
  }

  /** 見やすいデザインに整える: ヘッダーの色付け・見出し固定・列幅に加えて、
   *  Transactionsシートは収入=緑/支出=赤の行に、Moodsシートは1行おきの帯色をつける。
   *  帯・条件付き書式は重複登録を避けるため googleSheetStyled フラグで一度だけ実行する。 */
  async function applySheetFormatting(token) {
    const props = await getSheetPropertiesMap(token);
    const moods = props[SHEET_MOODS];
    const summary = props[SHEET_SUMMARY];
    const requests = [];

    // 月ごとの取引タブは syncMonthTransactionsSheet 内で個別に色付けされるので、ここでは対象外
    if (moods) requests.push(...headerStyleRequests(moods.sheetId, 2));
    if (summary) requests.push(...headerStyleRequests(summary.sheetId, 4));

    if (!state.googleSheetStyled) {
      if (moods) {
        requests.push({
          addBanding: {
            bandedRange: {
              range: { sheetId: moods.sheetId, startRowIndex: 1, startColumnIndex: 0, endColumnIndex: 2 },
              rowProperties: {
                firstBandColor: { red: 1, green: 1, blue: 1 },
                secondBandColor: { red: 1, green: 0.96, blue: 0.92 },
              },
            },
          },
        });
      }
    }

    if (requests.length === 0) return;
    const res = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}:batchUpdate`, {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({ requests }),
    });
    if (!res.ok) throw await apiError(res, `format sheet failed`);
    state.googleSheetStyled = true;
    saveState();
  }

  // ---------------------------------------------------------------------
  // 収入・支出の自動同期
  //  - 月ごとの内容(グリッド)の「ハッシュ」を、シートへ書き込めた時点で state.sheetSyncSig に記録
  //  - 今のデータから作ったハッシュと食い違う月があれば「未反映」とみなして、その月のタブだけ書き直す
  //  - saveState のたびに判定するので、追加・編集・削除・固定費の自動追加・過去月の修正も全部拾える
  // ---------------------------------------------------------------------
  function hashString(str) {
    let h = 5381;
    for (let i = 0; i < str.length; i++) h = ((h << 5) + h + str.charCodeAt(i)) | 0;
    return `${(h >>> 0).toString(36)}:${str.length}`;
  }
  const sleep = (ms) => new Promise(r => setTimeout(r, ms));

  /** 全ての月を「未反映」扱いにする(キーは残すので、データが空になった月のタブも書き直される) */
  function invalidateSheetSigs() {
    const sigs = state.sheetSyncSig || (state.sheetSyncSig = {});
    Object.keys(sigs).forEach(k => { sigs[k] = ""; });
  }

  function isSheetConnected() { return !!(state.googleClientId && state.googleSpreadsheetId); }

  // ---------------------------------------------------------------------
  // 習慣・やること(Daily Quests)のシート
  // ---------------------------------------------------------------------
  const HABIT_DAY_COLS = 31; // B列〜AF列が1日〜31日、AG列=達成数、AH列=達成率

  /** 習慣タブ: 月ごとのブロック(新しい月が上)。アプリの習慣グリッドと同じ「習慣×日」の表 */
  function buildHabitsSheet() {
    const monthKey = (d) => d.getFullYear() * 12 + d.getMonth();
    const todayD = dateOnly(today);
    let minKey = monthKey(todayD);
    state.habits.forEach(h => {
      minKey = Math.min(minKey, monthKey(new Date(h.createdAt)));
      h.completedDates.forEach(k => { minKey = Math.min(minKey, monthKey(parseDateKey(k))); });
    });
    const grid = [];
    const blocks = [];
    if (!state.habits.length) {
      return { grid: [["習慣はまだありません"]], blocks };
    }
    for (let key = monthKey(todayD); key >= minKey; key--) {
      const y = Math.floor(key / 12), m = key % 12;
      const dim = daysInMonth(y, m).length;
      const monthStart = new Date(y, m, 1), monthEnd = new Date(y, m, dim);
      const habits = state.habits.filter(h => dateOnly(new Date(h.createdAt)) <= monthEnd);
      if (!habits.length) continue;
      const titleRow = grid.length;
      grid.push([`${y}年${m + 1}月`]);
      const header = ["習慣"];
      for (let d = 1; d <= HABIT_DAY_COLS; d++) header.push(d <= dim ? d : "");
      header.push("達成数", "達成率");
      grid.push(header);
      const firstRow = grid.length;
      habits.forEach(h => {
        const done = new Set(h.completedDates);
        const row = [h.title];
        let count = 0;
        for (let d = 1; d <= HABIT_DAY_COLS; d++) {
          if (d <= dim && done.has(`${y}-${pad2(m + 1)}-${pad2(d)}`)) { row.push("✓"); count++; } else row.push("");
        }
        const start = new Date(Math.max(monthStart, dateOnly(new Date(h.createdAt))));
        const end = new Date(Math.min(monthEnd, todayD));
        const considered = Math.max(0, Math.round((end - start) / 86400000) + 1);
        row.push(count, considered > 0 ? count / considered : "");
        grid.push(row);
      });
      blocks.push({ titleRow, headerRow: titleRow + 1, firstRow, lastRow: grid.length - 1 });
      grid.push([]); // ブロックの区切りの空行
    }
    return { grid, blocks };
  }

  function habitsStyleRequests(sheetId, built) {
    const total = HABIT_DAY_COLS + 3; // A + 31日 + 達成数 + 達成率
    const white = { red: 1, green: 1, blue: 1 };
    const reqs = [
      { repeatCell: { range: { sheetId }, cell: { userEnteredFormat: {} }, fields: "userEnteredFormat" } },
      { updateSheetProperties: { properties: { sheetId, gridProperties: { frozenRowCount: 0, frozenColumnCount: 1 } }, fields: "gridProperties.frozenRowCount,gridProperties.frozenColumnCount" } },
      { updateDimensionProperties: { range: { sheetId, dimension: "COLUMNS", startIndex: 0, endIndex: 1 }, properties: { pixelSize: 150 }, fields: "pixelSize" } },
      { updateDimensionProperties: { range: { sheetId, dimension: "COLUMNS", startIndex: 1, endIndex: 1 + HABIT_DAY_COLS }, properties: { pixelSize: 30 }, fields: "pixelSize" } },
      { updateDimensionProperties: { range: { sheetId, dimension: "COLUMNS", startIndex: 1 + HABIT_DAY_COLS, endIndex: total }, properties: { pixelSize: 70 }, fields: "pixelSize" } },
    ];
    built.blocks.forEach(b => {
      reqs.push(
        { repeatCell: { range: { sheetId, startRowIndex: b.titleRow, endRowIndex: b.titleRow + 1, startColumnIndex: 0, endColumnIndex: 1 },
            cell: { userEnteredFormat: { textFormat: { bold: true, fontSize: 13 } } }, fields: "userEnteredFormat.textFormat" } },
        { repeatCell: { range: { sheetId, startRowIndex: b.headerRow, endRowIndex: b.headerRow + 1, startColumnIndex: 0, endColumnIndex: total },
            cell: { userEnteredFormat: { backgroundColor: { red: 1, green: 0.427, blue: 0.161 }, textFormat: { bold: true, foregroundColor: white }, horizontalAlignment: "CENTER" } },
            fields: "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)" } },
        { repeatCell: { range: { sheetId, startRowIndex: b.firstRow, endRowIndex: b.lastRow + 1, startColumnIndex: 1, endColumnIndex: 1 + HABIT_DAY_COLS },
            cell: { userEnteredFormat: { horizontalAlignment: "CENTER", textFormat: { bold: true, foregroundColor: { red: 0.18, green: 0.62, blue: 0.32 } }, backgroundColor: { red: 0.95, green: 0.99, blue: 0.96 } } },
            fields: "userEnteredFormat(horizontalAlignment,textFormat,backgroundColor)" } },
        { repeatCell: { range: { sheetId, startRowIndex: b.firstRow, endRowIndex: b.lastRow + 1, startColumnIndex: 1 + HABIT_DAY_COLS, endColumnIndex: total },
            cell: { userEnteredFormat: { horizontalAlignment: "CENTER", textFormat: { bold: true } } }, fields: "userEnteredFormat(horizontalAlignment,textFormat)" } },
        { repeatCell: { range: { sheetId, startRowIndex: b.firstRow, endRowIndex: b.lastRow + 1, startColumnIndex: total - 1, endColumnIndex: total },
            cell: { userEnteredFormat: { numberFormat: { type: "PERCENT", pattern: "0%" } } }, fields: "userEnteredFormat.numberFormat" } },
      );
    });
    return reqs;
  }

  /** やることタブ: 未完了(Daily Quests に残っているもの)+ 完了した履歴 */
  function buildTasksSheet() {
    const fmt = (iso) => { const d = new Date(iso); return `${dateKey(d)} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`; };
    const grid = [["状態", "内容", "追加日", "完了日時"]];
    state.todayTasks.slice().sort((a, b) => a.date.localeCompare(b.date))
      .forEach(t => grid.push(["未完了", t.text, t.date, ""]));
    state.completedTasks.slice().sort((a, b) => b.doneAt.localeCompare(a.doneAt))
      .forEach(t => grid.push(["完了", t.text, t.date, fmt(t.doneAt)]));
    return { grid, blocks: [] };
  }

  function tasksStyleRequests(sheetId, built) {
    return [
      { repeatCell: { range: { sheetId, startRowIndex: 1 }, cell: { userEnteredFormat: {} }, fields: "userEnteredFormat" } },
      ...headerStyleRequests(sheetId, 4),
      { updateDimensionProperties: { range: { sheetId, dimension: "COLUMNS", startIndex: 1, endIndex: 2 }, properties: { pixelSize: 320 }, fields: "pixelSize" } },
    ];
  }

  /** 気持ちタブ: Mood Board の全記録を日時順に並べ直す(毎回まるごと再生成するので、過去の取りこぼしも直る) */
  function buildMoodsSheet() {
    const grid = [["日時", "内容"]];
    const ids = [];
    state.emotionLogs.slice().sort((a, b) => b.createdAt.localeCompare(a.createdAt)).forEach(e => { // 新しい順(上が最新)
      const d = new Date(e.createdAt);
      grid.push([`${e.date} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`, e.text]);
      ids.push(e.id);
    });
    return { grid, blocks: [], ids };
  }

  function moodsStyleRequests(sheetId) {
    return [
      { repeatCell: { range: { sheetId, startRowIndex: 1 }, cell: { userEnteredFormat: {} }, fields: "userEnteredFormat" } },
      ...headerStyleRequests(sheetId, 2),
      { updateDimensionProperties: { range: { sheetId, dimension: "COLUMNS", startIndex: 0, endIndex: 1 }, properties: { pixelSize: 150 }, fields: "pixelSize" } },
      { updateDimensionProperties: { range: { sheetId, dimension: "COLUMNS", startIndex: 1, endIndex: 2 }, properties: { pixelSize: 460 }, fields: "pixelSize" } },
      { repeatCell: { range: { sheetId, startRowIndex: 1, startColumnIndex: 1, endColumnIndex: 2 }, cell: { userEnteredFormat: { wrapStrategy: "WRAP" } }, fields: "userEnteredFormat.wrapStrategy" } },
    ];
  }

  const EXTRA_SHEETS = [
    { key: "moods", title: SHEET_MOODS, lastCol: "B", build: buildMoodsSheet, style: moodsStyleRequests },
    { key: "habits", title: "習慣", lastCol: "AH", build: buildHabitsSheet, style: habitsStyleRequests },
    { key: "tasks", title: "やること", lastCol: "D", build: buildTasksSheet, style: tasksStyleRequests },
  ];

  async function syncExtraSheet(token, def) {
    const built = def.build();
    const sheetId = await ensureNamedSheetTab(token, def.title);
    const clearRes = await clearSheetValues(token, def.title, def.lastCol);
    if (!clearRes.ok) throw await apiError(clearRes, `「${def.title}」のクリア失敗`);
    const res = await putRows(token, def.title, built.grid);
    if (!res.ok) throw await apiError(res, `「${def.title}」の書き込み失敗`);
    const styleRes = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${state.googleSpreadsheetId}:batchUpdate`, {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({ requests: def.style(sheetId, built) }),
    });
    if (!styleRes.ok) throw await apiError(styleRes, `「${def.title}」の書式適用失敗`);
    state.sheetSyncSig[def.key] = hashString(JSON.stringify(built.grid));
    if (built.ids) state.emotionLogs.forEach(e => { if (built.ids.includes(e.id)) e.syncedToSheets = true; });
    saveState();
  }

  /** 同期が必要な月(y,m)と、サマリーの再生成が必要かどうかを返す */
  function computeDirtySheetWork() {
    const sigs = state.sheetSyncSig || (state.sheetSyncSig = {});
    const keys = new Set(Object.keys(sigs).filter(k => /^\d+-\d+$/.test(k)));
    const addKey = (e) => { const d = parseDateKey(e.date); keys.add(`${d.getFullYear()}-${d.getMonth()}`); };
    state.incomes.forEach(addKey);
    state.expenses.forEach(addKey);
    const months = [];
    keys.forEach(key => {
      const [y, m] = key.split("-").map(Number);
      if (sigs[key] !== hashString(JSON.stringify(buildMonthGrid(y, m)))) months.push({ y, m });
    });
    months.sort((a, b) => (a.y * 12 + a.m) - (b.y * 12 + b.m));
    const summaryDirty = months.length > 0 || sigs.summary !== hashString(JSON.stringify(buildSummaryRows()));
    const extras = EXTRA_SHEETS.filter(def => sigs[def.key] !== hashString(JSON.stringify(def.build().grid)));
    return { months, summaryDirty, extras };
  }

  function hasPendingSheetWork() {
    if (!isSheetConnected()) return false;
    const w = computeDirtySheetWork();
    // fmtV2 が無い = 書式の更新(3桁区切りなど)がまだ既存タブに適用されていない
    return w.months.length > 0 || w.summaryDirty || w.extras.length > 0 || !(state.sheetSyncSig && state.sheetSyncSig.fmtV2);
  }

  /** 画面右上の「☁ Synced / Syncing… / Not synced」表示を更新する */
  function updateSyncBadge() {
    const el = document.getElementById("sync-badge");
    if (!el) return;
    const connected = isSheetConnected();
    el.classList.toggle("hidden-field", !connected);
    if (!connected) return;
    let cls, text;
    if (sheetAutoSync.running || sheetOpDepth > 0) { cls = "busy"; text = "Syncing…"; }
    else if (hasPendingSheetWork()) {
      cls = "pending";
      text = sheetAutoSync.lastError ? "Sync error · tap" : "Not synced · tap";
    }
    else { cls = "ok"; text = "Synced"; }
    el.className = `sync-badge ${cls}`;
    el.textContent = `☁ ${text}`;
    el.title = sheetAutoSync.lastError || "";
  }

  /** 手動の同期処理(サインイン・Update Sheet など)を囲む。実行中は自動同期を待たせ、終わったら改めて判定する */
  async function withSheetOp(fn) {
    sheetOpDepth++;
    updateSyncBadge();
    try {
      return await fn();
    } finally {
      sheetOpDepth--;
      updateSyncBadge();
      if (sheetOpDepth === 0) scheduleSheetAutoSync();
    }
  }

  /** 未反映の月・サマリー・気持ちをGoogleシートへ反映する。
   *  force=true: バックオフを無視する / full=true: 全ての月を無条件で書き直す(シート側を手で壊した時の修復用) */
  async function runSheetAutoSync({ force = false, full = false } = {}) {
    if (!isSheetConnected()) return { ok: false, reason: "not-connected" };
    if (sheetAutoSync.running || sheetOpDepth > 0) { sheetAutoSync.again = true; return { ok: false, reason: "busy" }; }
    if (!force && Date.now() < sheetAutoSync.backoffUntil) { updateSyncBadge(); return { ok: false, reason: "backoff" }; }
    if (full) invalidateSheetSigs();
    // 書式の仕様を変えたとき(3桁区切り追加など)は、既存のタブにも一度だけ適用し直す
    if (!state.sheetSyncSig.fmtV2) invalidateSheetSigs();

    const first = computeDirtySheetWork();
    if (!first.months.length && !first.summaryDirty && !first.extras.length) { updateSyncBadge(); return { ok: true, months: 0, moods: 0 }; }

    sheetAutoSync.running = true;
    updateSyncBadge();
    const result = { ok: true, months: 0, moods: 0 };
    try {
      // ボタン操作の中で呼ばれた場合は、この呼び出しがポップアップ許可の対象になる(awaitより前に実行される)
      const token = await requestGoogleToken(true);
      if (!token) throw new Error("Google sign-in needed — tap the ☁ badge to retry");
      await ensureSpreadsheet(token);
      await ensureModernSheetLayout(token);
      do {
        sheetAutoSync.again = false;
        const work = computeDirtySheetWork();
        for (const mo of work.months) {
          await syncMonthTransactionsSheet(token, mo.y, mo.m);
          result.months++;
          await sleep(300); // Sheets APIの毎分上限に引っかからないよう間隔を空ける
        }
        if (work.months.length || work.summaryDirty) await syncSummarySheet(token);
        for (const def of work.extras) { await syncExtraSheet(token, def); result.months++; await sleep(300); }
      } while (sheetAutoSync.again);

      state.sheetSyncSig.fmtV2 = "1";
      saveState();
      sheetAutoSync.backoffUntil = 0;
      sheetAutoSync.lastError = "";
    } catch (e) {
      console.error("sheet auto-sync failed", e);
      result.ok = false;
      result.message = e && e.message ? e.message : String(e);
      sheetAutoSync.lastError = result.message;
      sheetAutoSync.backoffUntil = Date.now() + 2 * 60 * 1000; // 失敗が続いても連打しない(手動で☁をタップすれば即再試行)
    } finally {
      sheetAutoSync.running = false;
      updateSyncBadge();
    }
    return result;
  }

  /** 自動同期が一段落する(実行中でなくなる)まで待つ。最大60秒 */
  async function waitForSheetIdle() {
    for (let i = 0; i < 300; i++) {
      if (!sheetAutoSync.running && sheetOpDepth === 0) break;
      await sleep(200);
    }
  }

  function scheduleSheetAutoSync() {
    if (!isSheetConnected()) return;
    if (sheetAutoSync.running || sheetOpDepth > 0) { sheetAutoSync.again = true; return; }
    runSheetAutoSync().catch(() => {});
  }

  function updateGoogleStatusUI() {
    updateSyncBadge();
    const box = document.getElementById("google-status-value");
    if (!state.googleClientId) {
      box.textContent = "Not connected (no client ID)";
      box.className = "settings-status-value";
    } else if (!state.googleSpreadsheetId) {
      box.textContent = "Client ID saved (not signed in)";
      box.className = "settings-status-value";
    } else {
      box.textContent = "Connected";
      box.className = "settings-status-value connected";
    }
  }

  function showGoogleFeedback(text) {
    const el = document.getElementById("google-feedback");
    el.textContent = text;
    el.classList.add("show");
  }

  document.getElementById("google-client-id-save-btn").addEventListener("click", () => {
    const value = document.getElementById("google-client-id-input").value.trim();
    state.googleClientId = value || null;
    googleTokenClient = null;
    googleAccessToken = null;
    saveState();
    updateGoogleStatusUI();
    showGoogleFeedback(value ? "Client ID saved" : "Client ID cleared");
  });

  document.getElementById("google-signin-btn").addEventListener("click", async () => {
    if (!state.googleClientId) { showGoogleFeedback("Save an OAuth Client ID first"); return; }
    if (!isGisReady()) { showGoogleFeedback("Couldn't load Google sign-in. Check your connection."); return; }
    showGoogleFeedback("Signing in…");
    const token = await requestGoogleToken(true);
    if (!token) { showGoogleFeedback("Google sign-in failed. Check for a blocked popup or an incorrect Client ID."); return; }
    if (sheetAutoSync.running) { showGoogleFeedback("A sync is already running — try again in a moment"); return; }
    try {
      await withSheetOp(async () => {
        await ensureSpreadsheet(token);
        await ensureModernSheetLayout(token);
        invalidateSheetSigs(); // 初回/再接続時は全ての月を書き直す
        const now = new Date();
        for (const mo of computeDirtySheetWork().months) {
          await syncMonthTransactionsSheet(token, mo.y, mo.m);
          await sleep(300);
        }
        await syncMonthTransactionsSheet(token, now.getFullYear(), now.getMonth());
        await syncSummarySheet(token);
        await applySheetFormatting(token);
      });
      updateGoogleStatusUI();
      showGoogleFeedback("Signed in — your spreadsheet is ready");
    } catch (e) {
      console.error("sign-in setup failed", e);
      showGoogleFeedback(`Couldn't set up the spreadsheet: ${e && e.message ? e.message : e}`);
    }
  });

  document.getElementById("google-sync-now-btn").addEventListener("click", async () => {
    const btn = document.getElementById("google-sync-now-btn");
    if (!isSheetConnected()) { showGoogleFeedback("Sign in first so a spreadsheet exists"); return; }
    btn.disabled = true;
    showGoogleFeedback("Syncing everything…");
    // full=true: シート側で手を加えた/タブを消した場合も含めて、全ての月をアプリのデータで書き直す
    const result = await runSheetAutoSync({ force: true, full: true });
    btn.disabled = false;
    updateGoogleStatusUI();
    renderEmotionLog();
    if (result.ok) {
      showGoogleFeedback(`Sheet fully updated (${result.months} tab(s) rewritten, incl. Mood Board)`);
    } else if (result.reason === "busy") {
      showGoogleFeedback("A sync is already running — try again in a moment");
    } else {
      showGoogleFeedback(`Sync failed (${result.message || result.reason}). Check your Client ID and sign-in status.`);
    }
  });

  document.getElementById("google-format-btn").addEventListener("click", async () => {
    if (!state.googleSpreadsheetId) { showGoogleFeedback("Sign in first so a spreadsheet exists"); return; }
    if (sheetAutoSync.running) { showGoogleFeedback("A sync is already running — try again in a moment"); return; }
    const btn = document.getElementById("google-format-btn");
    btn.disabled = true;
    showGoogleFeedback("Updating sheet…");
    const token = await requestGoogleToken(true);
    if (!token) { btn.disabled = false; showGoogleFeedback("Google sign-in failed"); return; }
    try {
      await withSheetOp(async () => {
        await ensureModernSheetLayout(token);
        invalidateSheetSigs();
        for (const mo of computeDirtySheetWork().months) {
          await syncMonthTransactionsSheet(token, mo.y, mo.m);
          await sleep(300);
        }
        await syncSummarySheet(token);
        await applySheetFormatting(token);
      });
      showGoogleFeedback("Sheet updated — Japanese labels, summary tab, and colors applied");
    } catch (e) {
      console.error("format sheet failed", e);
      showGoogleFeedback(`Couldn't update the sheet: ${e && e.message ? e.message : e}`);
    }
    btn.disabled = false;
  });

  document.getElementById("reset-hidden-chips-btn").addEventListener("click", () => {
    state.hiddenChips = { expense: [], income: [] };
    saveState();
    updateIncomeSourceOptions();
    updateExpenseCategoryOptions();
    showBackupFeedback("Hidden category tabs are back (fixed monthly costs stay hidden).");
  });

  document.getElementById("google-disconnect-btn").addEventListener("click", () => {
    state.googleClientId = null;
    state.googleSpreadsheetId = null;
    state.googleFeelingsSheetReady = false;
    state.lastSyncedMonth = null;
    state.googleSheetStyled = false;
    state.googleSummarySheetReady = false;
    state.googleSheetMigratedJa = false;
    state.googleTxSplitByMonth = false;
    state.sheetSyncSig = {};
    googleTokenClient = null;
    googleAccessToken = null;
    saveState();
    document.getElementById("google-client-id-input").value = "";
    updateGoogleStatusUI();
    renderEmotionLog();
    showGoogleFeedback("Disconnected");
  });

  // ---------------------------------------------------------------------
  // 日付が変わったら(アプリを開きっぱなしにしていても)「今日」を追従させる
  // ---------------------------------------------------------------------
  function checkDateRollover() {
    const now = new Date();
    if (dateKey(now) === dateKey(today)) return;

    const oldTodayKey = dateKey(today);
    today = now;
    habitEditKey = null;

    [
      [incomeQuickDate, "value"],
      [expenseQuickDate, "value"],
    ].forEach(([input]) => {
      if (input.value === oldTodayKey) input.value = dateKey(now);
    });

    maybeAddRecurringExpenses();
    renderView(activeViewName());
    maybeShowMonthlyReport();
  }
  setInterval(checkDateRollover, 30000);

  // ---------------------------------------------------------------------
  // Service worker (offline support / installability)
  // ---------------------------------------------------------------------
  if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => {
      navigator.serviceWorker.register("service-worker.js").catch(() => {});
    });
  }

  // ---------------------------------------------------------------------
  // Schedule(1日の時間割)とアラーム
  //  アラームは「アプリを画面に開いている間」だけ鳴る(Webアプリは閉じている/ロック中に音を出せない)。
  //  閉じていても知らせてほしい場合は、iPhoneのカレンダーに書き出す。
  // ---------------------------------------------------------------------
  const ALARM_FIRED_KEY = "growthquest_alarm_fired"; // どのアラームを今日鳴らしたか(同期対象外なので別キー)
  const WAKE_PREF_KEY = "growthquest_keep_awake";
  let editingScheduleId = null;
  let removedSchedule = null;
  let undoTimer = null;
  let audioCtx = null;
  let ringTimer = null;
  let ringStopTimer = null;
  let ringingItems = [];
  let snooze = null; // { at, items }
  let wakeLock = null;

  const toMinutes = (t) => { const [h, m] = String(t).split(":").map(Number); return h * 60 + m; };
  const nowMinutes = () => { const d = new Date(); return d.getHours() * 60 + d.getMinutes(); };
  const sortedSchedule = () => state.schedule.slice().sort((a, b) => a.start.localeCompare(b.start));
  const byId = (id) => document.getElementById(id);

  /** 予定の実際の終了時刻。開始と同じ、または日またぎにしては長すぎる(16時間超=入力ミス)場合は「終了なし」扱い */
  function effectiveEnd(item) {
    if (!item.end) return "";
    const length = (toMinutes(item.end) - toMinutes(item.start) + 24 * 60) % (24 * 60);
    return length > 0 && length <= 16 * 60 ? item.end : "";
  }

  /** 今がこの予定の時間帯かどうか。終了がなければ次の予定の開始まで。日をまたぐ指定(23:00〜6:00)も扱う */
  function isCurrentBlock(item, nextStart) {
    const now = nowMinutes();
    const start = toMinutes(item.start);
    const end = effectiveEnd(item) ? toMinutes(item.end) : (nextStart ? toMinutes(nextStart) : 24 * 60);
    return end > start ? now >= start && now < end : now >= start || now < end;
  }

  function loadFired() {
    try { return JSON.parse(localStorage.getItem(ALARM_FIRED_KEY)) || {}; } catch (e) { return {}; }
  }
  function markFired(item) {
    const fired = loadFired();
    fired[item.id] = `${dateKey(new Date())} ${item.start}`;
    localStorage.setItem(ALARM_FIRED_KEY, JSON.stringify(fired));
  }
  /** ちょうど今の時刻の予定を追加・編集した直後には鳴らさない */
  function muteIfAlreadyDue(item) {
    const diff = nowMinutes() - toMinutes(item.start);
    if (diff >= 0 && diff <= 2) markFired(item);
  }

  const toTime = (min) => `${pad2(Math.floor(min / 60))}:${pad2(min % 60)}`;

  const HOUR_PX = 42;  // 1時間分の高さ。どの時刻も同じ間隔にそろえる
  const DOT_Y = 8;     // 時刻の行の中で、点と区切りが来る高さ

  const DAY_START_MIN = 5 * 60 + 30; // 一覧は5時半から

  /** 枠の開始時刻(分)の一覧。5:30 → 6:00 → 7:00 … 23:00。それより早い予定があれば、その時刻の正時から */
  function scheduleSlots(items) {
    const earliest = items.length ? toMinutes(items[0].start) : DAY_START_MIN;
    const slots = earliest < DAY_START_MIN ? [] : [DAY_START_MIN];
    const firstHour = earliest < DAY_START_MIN ? Math.floor(earliest / 60) : 6;
    for (let h = firstHour; h < 24; h++) slots.push(h * 60);
    return slots;
  }

  /** 時刻(分)から、一覧の上端からの高さ(px)を出す */
  function timeToY(slots, min) {
    if (min <= slots[0]) return 0;
    let idx = slots.length - 1;
    while (slots[idx] > min) idx--;
    const next = idx + 1 < slots.length ? slots[idx + 1] : 24 * 60;
    return (idx + Math.min(1, (min - slots[idx]) / (next - slots[idx]))) * HOUR_PX;
  }

  const STEP = 30; // 枠の最小単位(分)。15分などの入力も、表示は30分の区切りにそろえる
  const floorStep = (min) => Math.floor(min / STEP) * STEP;
  const ceilStep = (min) => Math.ceil(min / STEP) * STEP;

  /** 予定ごとの、一覧に描く開始と終了(分)。開始は切り下げ、終了は切り上げる */
  function scheduleBlocks(items) {
    return items.map((item, n) => {
      const start = toMinutes(item.start);
      const s = floorStep(start);
      const hasEnd = !!effectiveEnd(item);
      const rawEnd = hasEnd ? toMinutes(item.end) : start + 60;
      const overnight = hasEnd && rawEnd < start;
      const next = items[n + 1];
      const nextStart = next ? toMinutes(next.start) : 24 * 60;
      let e = overnight ? 24 * 60 : ceilStep(hasEnd ? rawEnd : s + 60);
      // 時間が重ならない次の予定とは、切り上げた分で枠がかぶらないようにする
      const nextAt = floorStep(nextStart);
      if ((!hasEnd || rawEnd <= nextStart) && nextAt > s) e = Math.min(e, nextAt);
      e = Math.max(e, s + STEP);
      return { item, s, e: Math.min(e, 24 * 60), hasEnd, rawEnd, overnight, next };
    });
  }

  function addToDay(day, className, style, html = "") {
    const el = document.createElement("div");
    el.className = className;
    Object.assign(el.style, style);
    el.innerHTML = html;
    day.appendChild(el);
    return el;
  }

  /** 予定のカードと、🔔・✕。横に並べるときはボタンを出さない(タップで編集・削除) */
  function addScheduleCard(day, slots, block, lane, lanes) {
    const { item, s, e, hasEnd, rawEnd, overnight, next } = block;
    const top = timeToY(slots, s) + DOT_Y;
    const height = Math.max(16, timeToY(slots, e) - timeToY(slots, s) - 3);
    const current = isCurrentBlock(item, next && next.start);
    const long = e - s > 60;
    // 終了時刻の文字は、ちょうどの時刻(と日をまたぐ予定)だけ。30分は区切りの位置で表す
    const showEnd = hasEnd && lanes === 1 && (rawEnd % 60 === 0 || overnight);
    const card = addToDay(day,
      "day-card" + (long ? " long" : "") + (height < 26 ? " short" : "") + (current ? " current" : ""),
      { top: `${top}px`, height: `${height}px` },
      `<span class="sn-title"></span>${showEnd ? `<span class="sn-end">– ${escapeHtml(item.end)}</span>` : ""}`);
    card.querySelector(".sn-title").textContent = item.title;
    card.addEventListener("click", () => openScheduleSheet(item));
    if (lanes > 1) {
      card.style.left = `calc(70px + (100% - 70px) * ${lane} / ${lanes})`;
      card.style.width = `calc((100% - 70px) / ${lanes} - 4px)`;
      card.style.right = "auto";
      return;
    }
    const size = { top: `${top}px`, height: `${Math.min(32, height)}px` };
    const bell = document.createElement("button");
    bell.type = "button";
    bell.className = "schedule-bell" + (item.alarm ? " on" : "") + (height < 26 ? " short" : "");
    bell.setAttribute("aria-pressed", String(!!item.alarm));
    bell.setAttribute("aria-label", "Alarm");
    bell.textContent = item.alarm ? "🔔" : "🔕";
    Object.assign(bell.style, size);
    bell.addEventListener("click", () => {
      item.alarm = !item.alarm;
      if (item.alarm) muteIfAlreadyDue(item);
      saveState();
      renderSchedule();
    });
    const remove = document.createElement("button");
    remove.type = "button";
    remove.className = "schedule-remove" + (height < 26 ? " short" : "");
    remove.setAttribute("aria-label", "Delete");
    remove.textContent = "✕";
    Object.assign(remove.style, size);
    remove.addEventListener("click", () => removeScheduleItem(item.id));
    day.append(bell, remove);
  }

  /** 時刻に合わせて予定を置く、1日の一覧 */
  function renderSchedule() {
    const list = byId("schedule-list");
    const items = sortedSchedule();
    list.innerHTML = "";
    byId("schedule-ics-btn").classList.toggle("hidden-field", !items.some(i => i.alarm));
    byId("schedule-clear-btn").classList.toggle("hidden-field", items.length === 0);
    const slots = scheduleSlots(items);
    const blocks = scheduleBlocks(items);
    const now = nowMinutes();
    const day = document.createElement("li");
    day.className = "schedule-day";
    day.style.height = `${slots.length * HOUR_PX + DOT_Y}px`;
    list.appendChild(day);
    addToDay(day, "day-rail", {});

    // 左の時刻と点。30分の位置は、文字なしの小さな点だけ
    const marks = new Map(); // 予定が始まる30分単位の位置 → 今の予定かどうか
    blocks.forEach(b => marks.set(b.s, marks.get(b.s) || isCurrentBlock(b.item, b.next && b.next.start)));
    const dot = (min, kind) => addToDay(day,
      `day-dot ${kind}${marks.has(min) ? " start" : ""}${marks.get(min) ? " current" : ""}`,
      { top: `${timeToY(slots, min) + DOT_Y}px` });
    slots.forEach((from, idx) => {
      addToDay(day, "day-hour" + (marks.has(from) ? " start" : "") + (marks.get(from) ? " current" : ""),
        { top: `${idx * HOUR_PX}px` }, toTime(from));
      dot(from, "hour");
      const to = idx + 1 < slots.length ? slots[idx + 1] : 24 * 60;
      if (to - from === 60) dot(from + 30, "half");
    });

    // 前の日からまたいでいる予定(例: 23:00〜7:00)の朝の部分
    const tails = blocks.filter(b => b.overnight && ceilStep(b.rawEnd) > slots[0]);
    tails.forEach(b => {
      const el = addToDay(day, "day-free covered",
        { top: `${DOT_Y}px`, height: `${timeToY(slots, ceilStep(b.rawEnd)) - 3}px` });
      el.textContent = `${b.item.title}  – ${b.item.end}`;
      el.addEventListener("click", () => openScheduleSheet(b.item));
    });

    // 空いている時間の「＋」。1時間まるごと空きなら1つ、半分だけ空きならその半分
    const busy = (from, to) => blocks.some(b => b.s < to && b.e > from) || tails.some(b => ceilStep(b.rawEnd) > from);
    slots.forEach((from, idx) => {
      const to = idx + 1 < slots.length ? slots[idx + 1] : 24 * 60;
      let free = null;
      for (let t = from; t <= to; t += 30) {
        const open = t < to && !busy(t, t + 30);
        if (open && free === null) free = t;
        if (!open && free !== null) {
          const start = free, end = t;
          const height = timeToY(slots, end) - timeToY(slots, start) - 3;
          const el = addToDay(day, "day-free" + (height < 26 ? " short" : "") + (now >= start && now < end ? " current" : ""),
            { top: `${timeToY(slots, start) + DOT_Y}px`, height: `${height}px` }, "＋");
          el.addEventListener("click", () => openScheduleSheet(null, start));
          free = null;
        }
      }
    });

    // 時間が重なる予定は、まとまりごとに横に並べる
    let cluster = [], clusterEnd = -1;
    const flush = () => {
      const laneEnds = [];
      const placed = cluster.map(b => {
        let lane = laneEnds.findIndex(end => end <= b.s);
        if (lane < 0) lane = laneEnds.length;
        laneEnds[lane] = b.e;
        return [b, lane];
      });
      placed.forEach(([b, lane]) => addScheduleCard(day, slots, b, lane, laneEnds.length));
      cluster = [];
    };
    blocks.forEach(b => {
      if (cluster.length && b.s >= clusterEnd) flush();
      clusterEnd = cluster.length ? Math.max(clusterEnd, b.e) : b.e;
      cluster.push(b);
    });
    if (cluster.length) flush();
  }

  function removeScheduleItem(id) {
    const item = state.schedule.find(i => i.id === id);
    if (!item) return;
    state.schedule = state.schedule.filter(i => i.id !== id);
    saveState();
    showUndo([item], `Deleted ${item.start} ${item.title}`);
    renderSchedule();
  }

  function showUndo(items, text) {
    removedSchedule = items;
    byId("schedule-undo-text").textContent = text;
    byId("schedule-undo").classList.remove("hidden-field");
    clearTimeout(undoTimer);
    undoTimer = setTimeout(() => byId("schedule-undo").classList.add("hidden-field"), 7000);
  }

  function addScheduleFromInput() {
    const startEl = byId("schedule-start"), endEl = byId("schedule-end"), titleEl = byId("schedule-title");
    const title = titleEl.value.trim();
    if (!startEl.value) { startEl.focus(); return; }
    if (!title) { titleEl.focus(); return; }
    const item = { id: uid(), start: startEl.value, end: endEl.value !== startEl.value ? endEl.value : "", title, alarm: true };
    state.schedule.push(item);
    muteIfAlreadyDue(item);
    saveState();
    // 次の予定は前の終了時刻から始まることが多いので、開始時刻に入れておく
    startEl.value = item.end || toTime(Math.min((Math.floor(toMinutes(item.start) / 60) + 1) * 60, 23 * 60));
    endEl.value = "";
    titleEl.value = "";
    renderSchedule();
  }

  /** item があれば編集、なければ新規追加(startMin は時間軸でタップした時刻) */
  function openScheduleSheet(item, startMin) {
    editingScheduleId = item ? item.id : null;
    const start = item ? item.start : toTime(startMin);
    const end = item ? (item.end || "") : toTime(Math.min(startMin + 60, 24 * 60 - 1));
    byId("schedule-sheet-title").textContent = item ? "Edit Schedule" : "Add Schedule";
    byId("schedule-edit-start").value = start;
    byId("schedule-edit-end").value = end;
    byId("schedule-edit-title").value = item ? item.title : "";
    byId("schedule-edit-alarm").checked = item ? !!item.alarm : true;
    byId("schedule-delete-btn").classList.toggle("hidden-field", !item);
    openSheet("sheet-schedule");
  }

  // --- アラーム音 ---
  function unlockAudio() {
    const Ctx = window.AudioContext || window.webkitAudioContext;
    if (!Ctx) return;
    if (!audioCtx) audioCtx = new Ctx();
    if (audioCtx.state !== "running") audioCtx.resume().catch(() => {});
  }

  function beep() {
    if (!audioCtx || audioCtx.state !== "running") return;
    [0, 0.22, 0.44].forEach(offset => {
      const osc = audioCtx.createOscillator(), gain = audioCtx.createGain();
      const t = audioCtx.currentTime + offset;
      osc.type = "square";
      osc.frequency.value = 988;
      gain.gain.setValueAtTime(0.0001, t);
      gain.gain.exponentialRampToValueAtTime(0.5, t + 0.02);
      gain.gain.exponentialRampToValueAtTime(0.0001, t + 0.17);
      osc.connect(gain).connect(audioCtx.destination);
      osc.start(t);
      osc.stop(t + 0.18);
    });
  }

  function setAudioSession(type) {
    // iOS: "playback" にすると本体のマナーモードでも音が出る(対応している場合)
    try { if (navigator.audioSession) navigator.audioSession.type = type; } catch (e) { /* 未対応 */ }
  }

  function ringAlarm(items) {
    ringingItems = items;
    byId("alarm-overlay-time").textContent = items[0].start;
    byId("alarm-overlay-title").textContent = items.map(i => i.title).join(" / ");
    byId("alarm-overlay").classList.remove("hidden-field");
    setAudioSession("playback");
    unlockAudio();
    clearInterval(ringTimer);
    clearTimeout(ringStopTimer);
    beep();
    ringTimer = setInterval(beep, 1200);
    ringStopTimer = setTimeout(() => clearInterval(ringTimer), 90000); // 鳴りっぱなし防止
  }

  function stopAlarm() {
    clearInterval(ringTimer);
    clearTimeout(ringStopTimer);
    byId("alarm-overlay").classList.add("hidden-field");
    setAudioSession("auto");
  }

  function checkScheduleAlarms() {
    if (snooze && Date.now() >= snooze.at) { const items = snooze.items; snooze = null; ringAlarm(items); return; }
    const today_ = dateKey(new Date());
    const now = nowMinutes();
    const fired = loadFired();
    const due = state.schedule.filter(i => {
      const diff = now - toMinutes(i.start);
      return i.alarm && diff >= 0 && diff <= 2 && fired[i.id] !== `${today_} ${i.start}`;
    });
    if (due.length) { due.forEach(markFired); ringAlarm(due); }
  }

  // --- 画面をつけたままにする(開いている間しか鳴らせないため) ---
  async function applyWakeLock() {
    const btn = byId("wake-toggle-btn");
    const wanted = localStorage.getItem(WAKE_PREF_KEY) === "1";
    if (!("wakeLock" in navigator)) { btn.textContent = "Keep screen on: not supported"; btn.disabled = true; return; }
    btn.textContent = `Keep screen on: ${wanted ? "On" : "Off"}`;
    btn.classList.toggle("on", wanted);
    try {
      if (wanted && !wakeLock && !document.hidden) {
        wakeLock = await navigator.wakeLock.request("screen");
        wakeLock.addEventListener("release", () => { wakeLock = null; });
      } else if (!wanted && wakeLock) {
        await wakeLock.release();
        wakeLock = null;
      }
    } catch (e) {
      console.error("wake lock failed", e);
    }
  }

  // --- iPhoneカレンダーへ書き出し(毎日くり返し+通知) ---
  function buildIcs() {
    const esc = (t) => String(t).replace(/\\/g, "\\\\").replace(/;/g, "\;").replace(/,/g, "\\,").replace(/\r?\n/g, "\\n");
    const stamp = (d) => `${d.getFullYear()}${pad2(d.getMonth() + 1)}${pad2(d.getDate())}T${pad2(d.getHours())}${pad2(d.getMinutes())}00`;
    const atTime = (t) => { const d = new Date(); d.setHours(0, toMinutes(t), 0, 0); return d; };
    const lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Growth Quest//Schedule//EN", "CALSCALE:GREGORIAN"];
    sortedSchedule().filter(i => i.alarm).forEach(i => {
      const start = atTime(i.start);
      const end = effectiveEnd(i) ? atTime(i.end) : new Date(start.getTime() + 5 * 60000);
      if (end <= start) end.setDate(end.getDate() + 1);
      lines.push("BEGIN:VEVENT", `UID:gq-${i.id}@growthquest`, `DTSTAMP:${stamp(new Date())}`,
        `DTSTART:${stamp(start)}`, `DTEND:${stamp(end)}`, "RRULE:FREQ=DAILY", `SUMMARY:${esc(i.title)}`,
        "BEGIN:VALARM", "TRIGGER:PT0M", "ACTION:DISPLAY", `DESCRIPTION:${esc(i.title)}`, "END:VALARM", "END:VEVENT");
    });
    lines.push("END:VCALENDAR");
    return lines.join("\r\n") + "\r\n";
  }

  // iPhoneの時刻ダイヤルは空欄だと「今の時刻」から始まり、時だけ回すと今の分が残る(7:59など)。
  // あらかじめ :00 の時刻を入れておき、ダイヤルがそこから始まるようにする
  byId("schedule-start").value = "07:00";
  const prefillTime = (inputId, fallback) => {
    const input = byId(inputId);
    const fill = () => { if (!input.value) input.value = fallback(); };
    input.addEventListener("pointerdown", fill);
    input.addEventListener("focus", fill);
  };
  const hourAfter = (startId) => toTime(Math.min(toMinutes(byId(startId).value || "07:00") + 60, 23 * 60));
  prefillTime("schedule-start", () => "07:00");
  prefillTime("schedule-end", () => hourAfter("schedule-start"));
  prefillTime("schedule-edit-end", () => hourAfter("schedule-edit-start"));
  byId("schedule-add-btn").addEventListener("click", addScheduleFromInput);
  byId("schedule-title").addEventListener("keydown", (e) => { if (e.key === "Enter") addScheduleFromInput(); });
  byId("schedule-undo-btn").addEventListener("click", () => {
    if (!removedSchedule) return;
    state.schedule.push(...removedSchedule);
    removedSchedule.forEach(muteIfAlreadyDue);
    removedSchedule = null;
    saveState();
    byId("schedule-undo").classList.add("hidden-field");
    renderSchedule();
  });
  byId("schedule-clear-btn").addEventListener("click", () => {
    if (!state.schedule.length || !confirm("予定をすべて消しますか?(直後なら Undo で戻せます)")) return;
    const all = state.schedule;
    state.schedule = [];
    saveState();
    showUndo(all, `Deleted all ${all.length} items`);
    renderSchedule();
  });
  byId("schedule-save-btn").addEventListener("click", () => {
    const start = byId("schedule-edit-start").value;
    const title = byId("schedule-edit-title").value.trim();
    if (!start) return;
    if (!title) { byId("schedule-edit-title").focus(); return; }
    let item = state.schedule.find(i => i.id === editingScheduleId);
    if (!item) { item = { id: uid() }; state.schedule.push(item); }
    item.start = start;
    const endValue = byId("schedule-edit-end").value;
    item.end = endValue !== start ? endValue : "";
    item.title = title;
    item.alarm = byId("schedule-edit-alarm").checked;
    muteIfAlreadyDue(item);
    saveState();
    closeSheet("sheet-schedule");
    renderSchedule();
  });
  byId("schedule-delete-btn").addEventListener("click", () => { closeSheet("sheet-schedule"); removeScheduleItem(editingScheduleId); });
  byId("alarm-test-btn").addEventListener("click", () => {
    setAudioSession("playback");
    unlockAudio();
    setTimeout(beep, 120);
  });
  byId("wake-toggle-btn").addEventListener("click", () => {
    localStorage.setItem(WAKE_PREF_KEY, localStorage.getItem(WAKE_PREF_KEY) === "1" ? "0" : "1");
    applyWakeLock();
  });
  byId("schedule-ics-btn").addEventListener("click", () => {
    const url = URL.createObjectURL(new Blob([buildIcs()], { type: "text/calendar" }));
    const a = document.createElement("a");
    a.href = url;
    a.download = "growth-quest-schedule.ics";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  });
  byId("alarm-stop-btn").addEventListener("click", stopAlarm);
  byId("alarm-snooze-btn").addEventListener("click", () => { snooze = { at: Date.now() + 5 * 60000, items: ringingItems }; stopAlarm(); });

  // 音を鳴らすには一度画面を触る必要があるので、最初のタップで準備しておく
  document.addEventListener("click", unlockAudio, true);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) { applyWakeLock(); checkScheduleAlarms(); } });
  setInterval(checkScheduleAlarms, 1000);
  setInterval(() => { if (activeViewName() === "schedule") renderSchedule(); }, 30000);
  applyWakeLock();

  // ---------------------------------------------------------------------
  // Init
  // ---------------------------------------------------------------------
  maybeAddRecurringExpenses();
  renderHabitGoalOptions();
  renderGoals();
  renderHabitsView();
  renderIncomeView();
  renderExpenseView();
  renderHome();
  showView("home");
  maybeShowMonthlyReport();

  // --- Googleシート自動同期のトリガー ---
  const syncBadgeEl = document.getElementById("sync-badge");
  if (syncBadgeEl) {
    syncBadgeEl.addEventListener("click", async () => {
      if (sheetAutoSync.running) return;
      const r = await runSheetAutoSync({ force: true });
      if (!r.ok && r.reason !== "busy") showGoogleFeedback(`Sync failed (${r.message || r.reason})`);
      renderEmotionLog();
    });
  }
  // 画面のどこかをタップしたとき、未反映があれば反映を試みる(タップ中なのでGoogleのポップアップも許可される)
  document.addEventListener("click", (e) => {
    if (e.target.closest && e.target.closest("#sheet-settings, #sync-badge")) return; // 手動操作とぶつけない
    if (isSheetConnected()) scheduleSheetAutoSync();
  }, true);
  // アプリに戻ってきたとき、トークンが有効ならそのまま(ポップアップなしで)反映する
  document.addEventListener("visibilitychange", () => {
    if (document.hidden) return;
    updateSyncBadge();
    if (googleAccessToken && Date.now() < googleTokenExpiresAt) scheduleSheetAutoSync();
  });
  updateSyncBadge();
  // どの版が動いているか確認できるように、設定画面にバージョンを表示する(キャッシュ更新の確認用)
  if ("caches" in window) {
    caches.keys().then(keys => {
      const v = keys.map(k => (/^growthquest-(v\d+)$/.exec(k) || [])[1]).filter(Boolean).sort((a, b) => parseInt(a.slice(1)) - parseInt(b.slice(1))).pop();
      const el = document.getElementById("app-version");
      if (el) el.textContent = v || "unknown";
    }).catch(() => {});
  }
})();
