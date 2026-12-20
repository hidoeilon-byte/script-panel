// Scene panel UI. Talks to Word only through window.WordBridge.
(function () {
  var SCENE = "כותרת סצנה";
  var PAREN = "הערת בימוי";
  var lastPara = null;
  var customLocs = [];   // locations added by hand
  var locOpen = false;   // bank manager open
  var STYLES = [
    { name: "כותרת סצנה", label: "סצנה", key: "F1" },
    { name: "תיאור", label: "תיאור", key: "F2" },
    { name: "דמות", label: "דמות", key: "F3" },
    { name: "דיאלוג", label: "דיאלוג", key: "F4" },
    { name: "הערת בימוי", label: "הערה", key: "F8" }
  ];
  var COLORS = ["#c9b8f0", "#f4a3a3", "#f7e17a", "#9fe0a5", "#8fe3ea", "#f2a6e3", "#f8c48c", "#a9c8f5", "#d5d0c4"];

  var W = window.WordBridge;
  var scenes = [];      // [{h, s, q, p:[plotId], preview}]
  var plots = [];       // [{id, n, c}]
  var DEFAULT_MARKS = [
    { id: "m1", n: "לשכתב", c: "#f4a3a3" },
    { id: "m2", n: "לבדוק", c: "#f7e17a" },
    { id: "m3", n: "מוכן", c: "#9fe0a5" }
  ];
  var marks = DEFAULT_MARKS.slice();   // scene color marks [{id, n, c}]
  var mfilter = null;   // mark id
  var picking = -1;     // scene index with open color picker
  var mmanage = false;
  var loaded = false;
  var curScene = -1;
  var editing = -1;
  var view = "heads";   // heads | struct
  var lastSub = { script: "struct", notes: "todo", comparisons: "changes", analysis: "beats", tools: "tools" };
  var STAGES = ["מחולל", "אקפוזיציה", "מפנה 1", "מפנה 2", "שיא", "התרה"];
  // older names of the parts map to the short ones, so nothing saved before breaks
  var STAGE_OLD = { "אירוע מחולל": "מחולל", "אקספוזיציה": "אקפוזיציה", "נקודת מפנה": "מפנה 1", "נקודת מפנה שנייה": "מפנה 2", "נקודת שיא": "שיא" };
  function stNorm(v) { return STAGE_OLD[v] || v || ""; }
  var stageOpen = {};   // which parts of the structure are open (click the part header)
  var dragI = -1, sumEdit = -1;   // scene whose summary is being edited inside the parts   // remembered sub-tab per group
  var showSyn = true;
  var filter = null;    // plot id
  var collapsed = {};   // sequence start index -> true
  var manage = false;
  var sig = "";
  var busy = false;

  function $(id) { return document.getElementById(id); }
  function esc(t) { return String(t == null ? "" : t).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
  function markById(id) { for (var i = 0; i < marks.length; i++) if (marks[i].id === id) return marks[i]; return null; }
  function plotById(id) { for (var i = 0; i < plots.length; i++) if (plots[i].id === id) return plots[i]; return null; }
  function lsGet(k, d) { try { var v = localStorage.getItem(k); return v == null ? d : v; } catch (e) { return d; } }
  function lsSet(k, v) { try { localStorage.setItem(k, v); } catch (e) {} }

  showSyn = lsGet("showSyn", "1") !== "0";
  view = lsGet("view", "struct");
  if (view === "tools") view = "struct";
  if (view === "notes") view = "compare";
  if (view === "heads" || view === "feedback") view = "struct";
  lastSub[groupOf(view)] = view;
  if (lsGet("compact", "") === "1") document.body.classList.add("compact");

  // ---------- data
  function persist() {
    var any = plots.length || customLocs.length || scenes.some(function (s) { return s.s || s.q || s.m || (s.p && s.p.length); });
    if (!any && !W.loadData()) return;
    W.saveData({
      v: 2,
      plots: plots,
      marks: marks,
      locs: customLocs,
      scenes: scenes.map(function (s) { return { h: s.h, s: s.s, q: s.q, p: s.p, m: s.m || "", st: s.st || "" }; })
    });
  }

  function refreshScenes(force) {
    if (busy) return Promise.resolve();
    busy = true;
    return W.paragraphs().then(function (ps) {
      var heads = [], previews = [];
      ps.forEach(function (p, i) {
        if (p.style !== SCENE) return;
        heads.push(p.text.trim());
        var pv = "";
        for (var k = i + 1; k < ps.length && ps[k].style !== SCENE; k++) {
          if (ps[k].style === "תיאור" && ps[k].text.trim()) { pv = ps[k].text.trim(); break; }
        }
        previews.push(pv);
      });
      var newSig = JSON.stringify(heads) + "|" + JSON.stringify(previews);
      if (newSig === sig && !force) return;
      var old;
      if (!loaded) {
        var d = W.loadData() || { scenes: [], plots: [] };
        plots = d.plots || [];
        if (d.marks && d.marks.length) marks = d.marks;
        customLocs = d.locs || [];
        old = d.scenes || [];
        loaded = true;
      } else {
        old = scenes;
      }
      var map = alignScenes(old.map(function (s) { return s.h; }), heads);
      var changed = old.length !== heads.length || map.some(function (m, i) { return m !== i; }) ||
        heads.some(function (h, i) { return !old[i] || old[i].h !== h; });
      scenes = heads.map(function (h, i) {
        var o = map[i] >= 0 ? old[map[i]] : null;
        return { h: h, s: o ? o.s || "" : "", q: o ? o.q || "" : "", p: o ? (o.p || []).slice() : [], m: o ? o.m || "" : "", st: o ? o.st || "" : "", preview: previews[i] };
      });
      if (changed && sig) { editing = -1; persist(); }
      sig = newSig;
      render();
    }).catch(showErr).then(function () { busy = false; });
  }

  // ---------- style buttons
  // same order as Tab in the Word add-in (CycleType)
  var CYCLE = ["תיאור", "דמות", "דיאלוג", "הערת בימוי", "כותרת סצנה"];
  var IOS = false;   // set after Office.onReady

  function setType(st) {
    return W.applyStyle(st).then(function () {
      if (st === PAREN) { lastPara = { style: PAREN, text: "" }; return W.wrapParen(); }
    }).then(function () { refreshCursor(); refreshScenes(); }).catch(showErr);
  }

  function cycleType(dir) {
    return W.cursor().then(function (c) {
      var k = CYCLE.indexOf(c.style);
      var n = k < 0 ? (dir > 0 ? 0 : CYCLE.length - 1) : (k + dir + CYCLE.length) % CYCLE.length;
      return setType(CYCLE[n]);
    }).catch(showErr);
  }

  function buildStyleButtons() {
    try { IOS = Office.context.platform === Office.PlatformType.iOS; } catch (e) {}
    var box = $("styles");
    box.innerHTML = STYLES.map(function (s) {
      return '<button class="sbtn" data-style="' + esc(s.name) + '" title="' + esc(s.name) + '">' +
        '<span class="sl">' + esc(s.label) + '</span>' + (IOS ? "" : '<span class="sk">' + s.key + '</span>') + '</button>';
    }).join("") +
      '';
    if (IOS) {
      var hint = document.querySelector(".tabhint");
      if (hint) hint.textContent = "סוג הבא מחליף סוג שורה";
    }
    box.addEventListener("click", function (e) {
      var b = e.target.closest(".sbtn");
      if (!b) return;
      if (b.dataset.dir) { cycleType(+b.dataset.dir); return; }
      setType(b.dataset.style);
    });
  }

  function markStyle(style) {
    $("curstyle").textContent = style || "—";
    Array.prototype.forEach.call(document.querySelectorAll(".sbtn"), function (b) {
      b.classList.toggle("on", b.dataset.style === style);
    });
  }

  // ---------- rendering
  function chip(p, extra) {
    return '<span class="chip' + (extra || "") + '" data-plot="' + esc(p.id) + '" style="background:' + p.c + '">' + esc(p.n) + '</span>';
  }

  // three groups; each group has two sub-tabs
  var GROUPS = [
    { g: "script", t: "תסריט", subs: [["struct", "מבנה"]] },
    { g: "notes", t: "הערות", subs: [["todo", "שלי"], ["feedback", "משוב"], ["rewrite", "שכתוב"]] },
    { g: "comparisons", t: "השוואות", subs: [["changes", "דראפטים"], ["compare", "סינופסיס"]] },
    { g: "analysis", t: "ניתוח הסרט", subs: [["beats", "ביטים"], ["chars", "דמויות"], ["sugs", "הצעות"], ["motifs", "דימויים"]] }
  ];
  function groupOf(v) {
    return v === "struct" || v === "heads" ? "script" : v === "notes" || v === "todo" || v === "feedback" || v === "rewrite" || v === "answers" ? "notes" :
      v === "changes" || v === "compare" ? "comparisons" : v === "beats" || v === "chars" || v === "acts" || v === "sugs" || v === "talk" || v === "motifs" ? "analysis" : "script";
  }
  // the tools that are rarely used live in the ⋯ menu of the top bar
  var moreOpen = false;
  var MORE_ITEMS = [
    ["acts", "סימון פעולות", "Claude מזהה כל פעולה פיזית, וכל דמות מסומנת בצבע משלה."],
    ["force", "דראפט חדש עכשיו", "שומר דראפט חדש בלי לחכות לשינוי מהותי."],
    ["prevdraft", "דראפט קודם", "פותח את הדראפט הקודם לקריאה, לצד הקובץ."],
    ["check", "לפני הגשה", "בודק את הפורמט לפני שליחה לקרן."],
    ["new", "תסריט חדש", "פותח תסריט חדש בפורמט הקרן."]
  ];
  document.addEventListener("click", function (e) {
    if (!moreOpen || !e.target.closest) return;
    if (e.target.closest(".moremenu") || e.target.closest("#more")) return;
    moreOpen = false; renderBar();
  }, true);
  // ---------- how much changed since the last draft: 75% the script (the macro compares it), 25% the panel (compared here)
  var dp = null, dpOpen = false, dpBusy = false, dpAsked = 0;
  function panelItems() {
    var out = [];
    scenes.forEach(function (sc) {
      var k = String(sc.h || "").slice(0, 24);
      if (sc.s) out.push("ש:" + sc.s);
      if (sc.q) out.push("ת:" + sc.q);
      (sc.p || []).forEach(function (pl) { out.push("ק:" + k + ":" + pl); });
      if (sc.m) out.push("צ:" + k + ":" + sc.m);
    });
    (todos || W.loadTodo() || []).forEach(function (t) { out.push("ט:" + t.text + (t.done ? "✓" : "")); });
    (fbItems || W.loadFeedback() || []).forEach(function (f) { out.push("מ:" + f.text + (f.done ? "✓" : "")); });
    var nl = W.listNotes ? W.listNotes().catch(function () { return []; }) : Promise.resolve([]);
    return nl.then(function (ns) {
      (ns || []).forEach(function (n) { out.push("ה:" + n.text + (n.resolved ? "✓" : "") + "|" + ((n.replies || []).length)); });
      return out;
    });
  }
  // changed characters (added + removed items) against the size of the panel at the last draft
  function diffPct(a, b) {
    var cnt = {}, ch = 0, base = 0;
    a.forEach(function (x) { cnt[x] = (cnt[x] || 0) + 1; base += x.length; });
    b.forEach(function (x) { if (cnt[x]) cnt[x]--; else ch += x.length; });
    Object.keys(cnt).forEach(function (x) { ch += cnt[x] * x.length; });
    return Math.min(100, 100 * ch / Math.max(base, 300));
  }
  function dpOver(r) { return !!(r && r.last > 0 && r.err === null && (r.total >= (r.lim || 20) || r.bs !== r.cs)); }
  var dpFail = 0;   // a draft the macro could not open: don't ask again for it, every ask opened its window
  function dpCycle(force) {
    if (dpBusy || !W.readPct) return;
    dpBusy = true;
    W.readPct().then(function (r0) {
      if (!force && r0 && r0.err && r0.last) dpFail = r0.last;
      if (!force && dpFail && r0 && r0.last === dpFail) { dp = r0; renderBar(); return; }
      return panelItems().then(function (cur) {
        var snap = W.getSetting("scenePanel.draftSnap"), last = r0 && r0.last ? r0.last : (snap ? snap.n : 0);
        // a new draft was saved: what the panel holds now is the new starting point
        if (last && (!snap || snap.n !== last)) { snap = { n: last, items: cur }; W.setSetting("scenePanel.draftSnap", snap); }
        var pp = snap ? diffPct(snap.items, cur) : 0;
        dpAsked = Date.now();
        return W.sendRequest("pct", String(Math.round(pp * 10) / 10)).then(function () {
          return new Promise(function (res) { setTimeout(res, 3500); });
        }).then(function () { return W.readPct(); }).then(function (r) {
          if (r) dp = r; else if (r0) dp = r0; else dp = { none: true };
          dpFail = dp.err && dp.last ? dp.last : 0;
          if (dpOver(dp) && lsGet("dpWarn", "") !== String(dp.last)) { lsSet("dpWarn", String(dp.last)); dpOpen = true; }
          renderBar();
        });
      });
    }).catch(function () {}).then(function () { dpBusy = false; });
  }
  function dpChip() {
    var over = dpOver(dp), txt = !dp ? "…" : dp.none || dp.err || !dp.last ? "—" : Math.round(dp.total) + "%";
    return '<button class="icon dpct' + (over ? ' over' : '') + '" id="dpct" title="כמה השתנה מאז הדראפט האחרון">Δ ' + txt + '</button>';
  }
  function dpBox() {
    var h = '<div class="moremenu dpbox">';
    if (!dp || dp.none) h += '<div class="dph">שינוי מהדראפט</div><div class="dpn">' + (dp ? 'המאקרו לא ענה. אם הוא לא עודכן עדיין, זה יעבוד אחרי העדכון.' : 'בודק…') + '</div>';
    else if (!dp.last) h += '<div class="dph">עוד אין דראפט</div><div class="dpn">הדראפט הראשון נשמר בסגירה הראשונה של קובץ העבודה.</div>';
    else if (dp.err) h += '<div class="dph">שינוי מדראפט ' + dp.last + '</div><div class="dpn">לא הצלחתי לפתוח את הדראפט להשוואה.</div>';
    else {
      var lim = dp.lim || 20, over = dpOver(dp);
      h += '<div class="dph">שינוי מדראפט ' + dp.last + '</div>' +
        '<div class="dpbig' + (over ? ' over' : '') + '">' + Math.round(dp.total) + '%<small> מתוך ' + lim + '%</small></div>' +
        '<div class="cardbar"><span style="width:' + Math.min(100, 100 * dp.total / lim) + '%"></span></div>' +
        '<div class="dpn">טקסט התסריט: ' + Math.round(Math.min(100, dp.txt)) + '% (75% מהחישוב)</div>' +
        '<div class="dpn">החלונית (כותרות, הערות, משוב): ' + Math.round(dp.pp) + '% (25% מהחישוב)</div>' +
        '<div class="dpn">סצנות: ' + dp.bs + (dp.bs !== dp.cs ? ' ← ' + dp.cs : '') + '</div>' +
        (over ? '<div class="dpwarn">' + (dp.bs !== dp.cs ? 'נוספה או נמחקה סצנה.' : 'הגעת ל-' + lim + '% שינוי.') + ' כדאי לשמור דראפט חדש.</div>' +
          '<button class="lb on" id="dpsave">שמור דראפט ' + (dp.last + 1) + ' עכשיו</button>' : '');
    }
    return h + '<div class="dpfoot"><button class="linkbtn" id="dprefresh">רענן</button></div></div>';
  }
  document.addEventListener("click", function (e) {
    if (!dpOpen || !e.target.closest) return;
    if (e.target.closest(".dpbox") || e.target.closest("#dpct")) return;
    dpOpen = false; renderBar();
  }, true);
  setTimeout(dpCycle, 4000);
  setInterval(dpCycle, 180000);

  function renderBar() {
    var cur = groupOf(view), gb = GROUPS.filter(function (x) { return x.g === cur; })[0];
    $("bar").innerHTML =
      '<div class="seg">' + GROUPS.map(function (x) {
        return '<button data-group="' + x.g + '" class="' + (x.g === cur ? "on" : "") + '">' + x.t +
          (x.g === "notes" && openNotes() ? ' <span class="badge">' + openNotes() + '</span>' : '') + '</button>';
      }).join("") + '</div>' +
      (gb.subs.length > 1 ? '<div class="seg sub">' + gb.subs.map(function (sv) {
        return '<button data-view="' + sv[0] + '" class="' + (view === sv[0] ? "on" : "") + '">' + sv[1] + '</button>';
      }).join("") + '</div>' : '') +
      '<span class="cnt">' + (scenes.length ? scenes.length + " סצנות" : "") + '</span>' +
      '<button class="icon" id="barfold" title="הסתר או הצג את סרגל הכלים למעלה" aria-label="הסתר או הצג סרגל">' + (document.body.classList.contains("compact") ? "▾" : "▴") + '</button>' +
      '<span class="sp"></span>' +
      (view === "heads" ? '<label><input type="checkbox" id="showsyn"' + (showSyn ? " checked" : "") + '> תקצירים</label>' :
        view === "struct" ? '<button class="icon" id="fold" title="כווץ או פתח את כל הסיקוונסים">' + (allCollapsed() ? "⊞" : "⊟") + '</button>' : "") +
      dpChip() + (dpOpen ? dpBox() : '') +
      (view !== "rewrite" ? '' : '<button class="icon" id="selnote" title="הערה על הקטע המסומן: סמן טקסט בתסריט ולחץ" aria-label="הערה על המסומן">📌</button>') +
      '<button class="icon selask" id="selask" title="שאל את Claude רק על הטקסט המסומן" aria-label="שאל על המסומן">✳</button>' +
      '<button class="icon" id="more" title="עוד פעולות" aria-label="עוד פעולות">⋯</button>' +
      (moreOpen ? '<div class="moremenu">' + MORE_ITEMS.map(function (it) {
        return '<button class="moreitem" data-cmd="' + it[0] + '"><b>' + it[1] + '</b><span>' + it[2] + '</span></button>';
      }).join("") + '</div>' : '') +
      '<button class="icon" id="refresh" title="רענון" aria-label="רענון">↻</button>';
  }

  function renderMarkBar() {
    var mc = {};
    scenes.forEach(function (s) { if (s.m) mc[s.m] = (mc[s.m] || 0) + 1; });
    var html = '<div class="plots marks"><span class="lbl">צבע:</span>' + marks.map(function (m) {
      return '<span class="chip big' + (mfilter === m.id ? " sel" : "") + (mfilter && mfilter !== m.id ? " dim" : "") +
        '" data-mfilter="' + esc(m.id) + '" style="background:' + m.c + '" title="הצג רק סצנות בצבע הזה">' +
        esc(m.n) + ' <small>' + (mc[m.id] || 0) + '</small></span>';
    }).join("") + '<button class="icon" id="mmanage" title="ניהול צבעים">⚙</button></div>';
    if (mfilter) html += '<div class="fnote">מוצגות רק סצנות "' + esc((markById(mfilter) || {}).n) + '" · <a href="#" id="clearm">הצג הכל</a></div>';
    if (mmanage) {
      html += '<div class="manage">' + marks.map(function (m) {
        return '<div class="mrow" data-mid="' + esc(m.id) + '">' +
          '<button class="swatch mswatch" style="background:' + m.c + '" title="החלף צבע"></button>' +
          '<input class="mname mmname" value="' + esc(m.n) + '">' +
          '<button class="icon mmdel" title="מחק צבע">✕</button></div>';
      }).join("") + '<div class="mrow"><input class="mname mnew" placeholder="+ צבע חדש (שם ו-Enter)"></div></div>';
    }
    $("markbar").innerHTML = html;
  }

  function renderPlotBar() {
    renderMarkBar();
    var box = $("plotbar");
    if (!plots.length && view !== "struct") { box.innerHTML = ""; box.hidden = true; return; }
    box.hidden = false;
    var counts = {};
    scenes.forEach(function (s) { (s.p || []).forEach(function (id) { counts[id] = (counts[id] || 0) + 1; }); });
    var html = '<div class="plots">' +
      (plots.length ? plots.map(function (p) {
        return '<span class="chip big' + (filter === p.id ? " sel" : "") + (filter && filter !== p.id ? " dim" : "") +
          '" data-filter="' + esc(p.id) + '" style="background:' + p.c + '" title="הצג רק את הסצנות של העלילה">' +
          esc(p.n) + ' <small>' + (counts[p.id] || 0) + '</small></span>';
      }).join("") : '<span class="hint">עלילות: פתח סצנה (✎) והוסף עלילה</span>') +
      (plots.length ? '<button class="icon" id="manage" title="ניהול עלילות">⚙</button>' : "") +
      '</div>';
    if (filter) html += '<div class="fnote">מוצגות רק הסצנות של "' + esc((plotById(filter) || {}).n) + '" · <a href="#" id="clearf">הצג הכל</a></div>';
    if (manage && plots.length) {
      html += '<div class="manage">' + plots.map(function (p) {
        return '<div class="mrow" data-id="' + esc(p.id) + '">' +
          '<button class="swatch" style="background:' + p.c + '" title="החלף צבע"></button>' +
          '<input class="mname" value="' + esc(p.n) + '">' +
          '<button class="icon mdel" title="מחק עלילה">✕</button></div>';
      }).join("") + '</div>';
    }
    box.innerHTML = html;
  }

  function sequences() {
    // [{start, title, items:[sceneIndex]}]; scenes before the first sequence go in a group with start -1
    var seqs = [], cur = null;
    scenes.forEach(function (s, i) {
      if (s.q || !cur) { cur = { start: s.q ? i : -1, title: s.q, items: [] }; seqs.push(cur); }
      cur.items.push(i);
    });
    return seqs;
  }
  function allCollapsed() {
    var seqs = sequences().filter(function (q) { return q.start >= 0; });
    return seqs.length > 0 && seqs.every(function (q) { return collapsed[q.start]; });
  }

  function editorHtml(i) {
    var s = scenes[i];
    return '<div class="editor" data-i="' + i + '">' +
      '<textarea class="ed" data-i="' + i + '" rows="2" placeholder="תקציר של שורה אחת: מה קורה בסצנה">' + esc(s.s) + '</textarea>' +
      '<div class="askrow"><button class="lb askclaude" data-i="' + i + '">שאל את Claude על הסצנה</button></div>' +
      '<div class="elabel">עלילות</div>' +
      '<div class="eplots">' + plots.map(function (p) {
        return chip(p, (s.p.indexOf(p.id) >= 0 ? " on" : " off") + " tog-plot");
      }).join("") +
        '<input class="newplot" placeholder="+ עלילה חדשה" size="10">' +
      '</div>' +
      '<label class="eseq"><input type="checkbox" class="isseq"' + (s.q ? " checked" : "") + '> תחילת סיקוונס</label>' +
      (s.q ? '<input class="seqname" value="' + esc(s.q) + '" placeholder="שם הסיקוונס">' : "") +
      '<div class="eact">' +
        '<button class="mv" data-d="-1" title="הזז סצנה למעלה"' + (i === 0 ? " disabled" : "") + '>▲</button>' +
        '<button class="mv" data-d="1" title="הזז סצנה למטה"' + (i === scenes.length - 1 ? " disabled" : "") + '>▼</button>' +
        '<span class="sp"></span><button class="done">סגור</button>' +
      '</div></div>';
  }

  function sceneHtml(i) {
    var s = scenes[i];
    var chips = (s.p || []).map(function (id) { var p = plotById(id); return p ? chip(p, " sm") : ""; }).join("");
    var handle = (filter || mfilter) ? "" : '<span class="hd" data-i="' + i + '" title="גרור כדי להזיז">⋮⋮</span>';
    var main = '<button class="go" data-i="' + i + '"><span class="num">' + (i + 1) + '.</span> <b>' + esc(s.h || "(כותרת ריקה)") + '</b></button>';
    var syn = "";
    if ((view === "struct" || showSyn) && editing !== i) {
      syn = s.s ? '<div class="syn">' + esc(s.s) + '</div>' : (s.preview ? '<div class="syn pv">' + esc(s.preview) + '</div>' : "");
    }
    var mk = s.m ? markById(s.m) : null;
    var dot = '<button class="dot' + (mk ? "" : " empty") + '" data-i="' + i + '" title="' + (mk ? esc(mk.n) : "סימון בצבע") + '"' +
      (mk ? ' style="background:' + mk.c + '"' : "") + '></button>';
    var picker = picking === i ? '<div class="markpick">' + marks.map(function (m) {
      return '<button class="pick' + (s.m === m.id ? " on" : "") + '" data-m="' + esc(m.id) + '" style="background:' + m.c + '">' + esc(m.n) + '</button>';
    }).join("") + '<button class="pick none" data-m="">ללא</button></div>' : "";
    return '<div class="scene' + (i === curScene ? " cur" : "") + (editing === i ? " open" : "") + (mk ? " marked" : "") + '" data-i="' + i + '"' +
      (mk ? ' style="--mk:' + mk.c + '"' : "") + '>' +
      '<span class="scask" data-sn="' + (i + 1) + '" title="שאל את Claude רק על הסצנה הזו">✳</span>' +
      '<div class="row">' + handle + main + dot +
        '<button class="tog" data-i="' + i + '" title="תקציר, עלילות וסיקוונס">' + (editing === i ? "▴" : "✎") + '</button>' +
      '</div>' + picker + syn +
      (chips && editing !== i ? '<div class="chips">' + chips + '</div>' : "") +
      (editing === i ? editorHtml(i) : "") +
    '</div>';
  }

  // ---------- changes view (talks to the macro through a custom XML part)
  var chg = null;          // {vs, last, n, items:[{i,pos,text}]}
  var chgPending = "";
  var chgSel = 0;
  var marks2 = null;       // [{name,i,text}] read straight from the document
  var markIdx = 0;
  // ---------- tools: the actions that used to be ribbon buttons, sent to the macro through the bridge
  var TOOLS = [
    { h: "השוואה חכמה עם Claude", items: [
      { cmd: "smart_s2t", t: "סינופסיס ← תסריט", d: "מה שכתוב בסינופסיס וחסר או שונה בתסריט. ההערות נכנסות לתסריט." },
      { cmd: "smart_t2s", t: "תסריט ← סינופסיס", d: "מה שקורה בתסריט וחסר או שונה בסינופסיס. נפתח הסינופסיס וההערות נכנסות אליו." },
      { cmd: "smartclear", t: "סיום השוואה", d: "מוחק את הערות העזר. הערות ההשוואה נשארות." }
    ], note: "1. לוחצים על כיוון. 2. מעתיקים את הבקשה שמופיעה כאן. 3. מדביקים ל-Claude ב-Word (בחלון של המסמך שמקבל את ההערות). 4. ההבדלים מופיעים בלשונית הערות." },
    { h: "פעולות", items: [
      { cmd: "acts", t: "סימון פעולות", d: "Claude מזהה כל פעולה פיזית של הדמויות בסצנות שבחרת, וכל דמות מסומנת במרקר בצבע משלה." }
    ] },
    { h: "דראפטים", items: [
      { cmd: "force", t: "דראפט חדש עכשיו", d: "שומר דראפט חדש בלי לחכות לשינוי מהותי." },
      { cmd: "prevdraft", t: "דראפט קודם", d: "פותח את הדראפט הקודם לקריאה, לצד הקובץ." }
    ] },
    { h: "הגשה", items: [
      { cmd: "check", t: "לפני הגשה", d: "בודק את הפורמט לפני שליחה לקרן." }
    ] },
    { h: "תסריט", items: [
      { cmd: "new", t: "תסריט חדש", d: "פותח תסריט חדש בפורמט הקרן." }
    ] }
  ];
  var toolPending = "";
  var smartPrompt = "";   // "s2t" | "t2s" | ""
  var smartBundle = { ready: false, msg: "", text: "", scenes: 0, missing: 0 };
  // ---------- beats: pick scenes, Claude splits each scene into beats (stretches where the dynamic stays the same),
  // the answer is pasted back, every beat is coloured from its first line to the next beat, and listed here
  var beatsOpen = false;
  var beatsPickOpen = false;
  var beatSel = {};        // scene index -> true
  var beatsList = null;    // [{sn, name, note, quote, color, bm}] kept in the document settings
  var beatsReplyText = "";
  var beatsStat = "";
  var beatsSetupOpen = null;   // null = decide from the list: collapsed when beats are already marked
  // light highlight colours only, so the text stays readable; yellow and green are left for the actions
  var BEAT_PALETTE = [
    { c: "#00FFFF", css: "#00FFFF" },
    { c: "#FF00FF", css: "#FF00FF" },
    { c: "#C0C0C0", css: "#C0C0C0" }
  ];
  function beatCss(c) { var m = BEAT_PALETTE.filter(function (x) { return x.c === c; })[0]; return m ? m.css : "#ddd"; }
  var BEATS_PROMPT = "ניתוח ביטים בסצנות. פתח את המסמך הפתוח ב-Word ומצא את הסצנות שברשימה למטה לפי הכותרת שלהן. עבור על כל סצנה בריכוז, שורה אחרי שורה, וחלק אותה לביטים. ביט הוא קטע רצוף שבו הדינמיקה בין הדמויות נשארת אותו דבר (למשל: הם רבים; הוא מצחיק אותה והיא מתקרבת; משהו קורה והם כועסים). ביט חדש מתחיל בדיוק בשורה שבה השיחה מקבלת תפנית: שינוי ביחסי הכוח, ברגש, במה שאחת הדמויות רוצה, או בקרבה ביניהן. סמן רק תפניות אמיתיות, לא כל שינוי קטן. הביט הראשון בכל סצנה מתחיל בשורה הראשונה אחרי הכותרת. אל תשנה את המסמך ואל תכתוב הערות. לכל ביט כתוב גם את הסבטקסט: לכל דמות שמדברת או פועלת בביט, מה היא באמת רוצה להגיד או להשיג מתחת למילים שלה, במשפט קצר בגוף ראשון, בקול שלה (למשל: יעל: תפסיק לברוח ממני / אור: אני מפחד שלא אהיה אבא טוב). החזר רק רשימה, שורה לכל ביט, לפי הסדר, בפורמט:\nסצנה N | שם הביט (עד 6 מילים) | מה משתנה בתפנית (משפט אחד) | סבטקסט (שם: משפט / שם: משפט) | ציטוט פתיחה\nאל תשתמש בסימן | בתוך השדות.\nציטוט הפתיחה: 5 עד 12 המילים הראשונות של הפסקה שבה הביט מתחיל, מילה במילה מהמסמך. אם הביט מתחיל בדיאלוג, צטט את שורת הדיאלוג ולא את שם הדמות.\n\nהסצנות:\n";
  function buildBeatsPrompt() {
    var names = scenes.map(function (s, i) { return beatSel[i] ? "- סצנה " + (i + 1) + ": " + (s.h || "") : ""; }).filter(Boolean).join("\n");
    return BEATS_PROMPT + (names || "(עוד לא נבחרו סצנות)");
  }
  function beatsCount() { return Object.keys(beatSel).filter(function (k) { return beatSel[k]; }).length; }
  // one scene picker shared by the beats and the actions (only one of the two boxes is open at a time)
  function pickerHtml() {
    var rows = scenes.map(function (s, i) {
      return '<label class="beatrow"><input type="checkbox" class="beatcb" data-i="' + i + '"' + (beatSel[i] ? " checked" : "") + '><span><b>' + (i + 1) + '.</b> ' + esc(s.h || ("סצנה " + (i + 1))) + '</span></label>';
    }).join("");
    return '<button class="beatfold" id="beatsfold">' + (beatsPickOpen ? "▴" : "▾") + ' בחירת סצנות · נבחרו <span id="beatscount">' + beatsCount() + '</span> מתוך ' + scenes.length + '</button>' +
      (beatsPickOpen ? (scenes.length ? '<div class="beatlist">' + rows + '</div><div class="beatbar"><button class="linkbtn" id="beatsall">בחר הכל</button><button class="linkbtn" id="beatsnone">נקה בחירה</button></div>'
        : '<div class="toolnote">אין סצנות בתסריט. פתח את המסמך ורענן.</div>') : '');
  }
  function refreshPrompts() {
    var bt = $("beatstext"); if (bt) bt.value = buildBeatsPrompt();
    var at = $("actstext"); if (at) at.value = buildActsPrompt();
    var bc = $("beatscount"); if (bc) bc.textContent = beatsCount();
    var ct = $("cuttext"); if (ct) ct.value = buildCutPrompt();
    var tt = $("talktext"); if (tt) tt.value = buildTalkPrompt();
  }
  function beatsBox() {
    if (beatsList === null) beatsList = (W.loadBeats && W.loadBeats()) || [];
    var pick = pickerHtml();
    var res = "";
    if (beatsList.length) {
      var lastSn = -1;
      res = '<div class="beatres">' + beatsList.map(function (b, j) {
        var head = b.sn !== lastSn ? '<div class="beatsc"><span class="scask" data-sn="' + b.sn + '" title="שאל את Claude רק על הסצנה הזו">✳</span>סצנה ' + b.sn + (scenes[b.sn - 1] ? ' · ' + esc(scenes[b.sn - 1].h) : '') + '</div>' : '';
        lastSn = b.sn;
        return head + '<button class="beatitem' + (b.bm ? "" : " miss") + '" data-k="' + j + '"><span class="beatsw" style="background:' + beatCss(b.color) + '"></span>' +
          '<span class="beatbody"><b>' + esc(b.name) + '</b>' + (b.note ? '<span>' + esc(b.note) + '</span>' : '') +
          (b.sub ? '<span class="beatsub">' + b.sub.split(/\s*[\/;]\s*/).filter(Boolean).map(function (x) { return '<i>' + esc(x) + '</i>'; }).join("") + '</span>' : '') +
          (b.bm ? '' : '<em>לא נמצא במסמך, הביט התמזג בקודם</em>') + '</span></button>';
      }).join("") + '</div>';
    }
    if (beatsSetupOpen === null) beatsSetupOpen = !beatsList.length;
    if (!beatsSetupOpen && beatsList.length) {
      // after colouring only the beats stay in view; the picker and the text boxes fold away
      return '<div class="promptbox"><div class="beattop"><button class="lb" id="beatsnew">▾ ניתוח חדש</button><button class="lb" id="beatsclear">נקה ביטים</button></div>' + res + '</div>';
    }
    return '<div class="promptbox">' + pick +
      '<div class="toolh">הבקשה ל-Claude (בחלון התסריט)</div>' +
      '<textarea id="beatstext" readonly rows="5">' + esc(buildBeatsPrompt()) + '</textarea>' +
      '<button class="lb on" id="beatscopy">העתק</button> <span class="chgstat" id="beatscopied"></span>' +
      '<div class="toolh">תשובת Claude</div>' +
      '<textarea id="beatsreply" rows="4" placeholder="הדבק כאן את הרשימה ש-Claude החזיר">' + esc(beatsReplyText) + '</textarea>' +
      '<button class="lb on" id="beatsapply">צבע ביטים</button> <button class="lb" id="beatsclear">נקה ביטים</button>' +
      '<div class="toolnote" id="beatsstat">' + esc(beatsStat) + '</div>' +
      (res ? '<div class="toolh">הביטים</div>' + res : '') +
      '<div class="toolnote">כל ביט נצבע מהשורה שבה הוא מתחיל ועד הביט הבא, וכל ביט בצבע שונה מהקודם. מתחת לכל ביט מופיע הסבטקסט: מה כל דמות באמת רוצה להגיד. לחיצה על ביט ברשימה קופצת אליו. עדיף עד שלוש סצנות בכל פעם, כדי ש-Claude לא ייעצר באמצע. אם מוצגים שינויים מול דראפט (מרקר צהוב), הסתר אותם קודם בלשונית דראפטים.</div></div>';
  }
  function applyBeats() {
    var reply = $("beatsreply").value || "";
    beatsReplyText = reply;
    var beats = [], bad = 0, perScene = {};
    reply.split(/\n/).forEach(function (line) {
      if (line.indexOf("|") < 0) return;
      var parts = line.split("|").map(function (x) { return x.trim(); });
      var m = /(\d+)/.exec(parts[0] || "");
      if (parts.length < 4 || !m) { bad++; return; }
      var hasSub = parts.length >= 5;
      var quote = parts.slice(hasSub ? 4 : 3).join("|").replace(/^["“”׳']+|["“”׳']+$/g, "").trim();
      if (!quote) { bad++; return; }
      var sn = +m[1];
      var n = perScene[sn] = (perScene[sn] || 0) + 1;
      beats.push({ sn: sn, name: parts[1], note: parts[2], sub: hasSub ? parts[3] : "", quote: quote, color: BEAT_PALETTE[(n - 1) % BEAT_PALETTE.length].c, bm: null });
    });
    if (!beats.length) { beatsStat = "לא נמצאו שורות בפורמט: סצנה N | שם | מה משתנה | ציטוט."; renderList(); return; }
    beatsStat = "צובע…"; $("beatsstat").textContent = beatsStat;
    W.beatMark(beats).then(function (res) {
      var miss = 0;
      beats.forEach(function (b, j) { b.bm = res[j] || null; if (!b.bm) miss++; });
      beatsList = beats;
      if (W.saveBeats) W.saveBeats(beatsList);
      if (beats.length - miss > 0) beatsSetupOpen = false;
      beatsStat = "נצבעו " + (beats.length - miss) + " ביטים" + (miss ? ", " + miss + " לא נמצאו" : "") + (bad ? ", " + bad + " שורות לא מובנות" : "") + ".";
      renderList();
    }).catch(function (er) {
      beatsStat = "הצביעה נעצרה: " + (er && er.message ? er.message : er) + ". נסה שוב, ואם זה חוזר שלח לי צילום.";
      renderList();
    });
  }
  document.addEventListener("input", function (e) {
    if (!e.target) return;
    if (e.target.id === "beatsreply") beatsReplyText = e.target.value;
    if (e.target.id === "actsreply") actsReplyText = e.target.value;
  });
  // ---------- characters: what each character wants and what blocks it, over the whole film and scene by scene
  var charsData = null;        // [{name, f:{רצון, מכשול, צורך, פחד, קשת, שיפור}, sc:[{sn, want, block}]}] kept in the document settings
  var charsReplyText = "";
  var charsStat = "";
  var charsSetupOpen = null;
  var charOpen = {};
  var CHAR_FIELDS = [["רצון", "רצון"], ["מכשול", "מכשול (מבחוץ)"], ["צורך", "צורך פנימי"], ["פחד", "פחד (מבפנים)"], ["קשת", "קשת השינוי"], ["שיפור", "לשיפור"]];
  var CHARS_PROMPT = "ניתוח דמויות לכל הסרט. קרא את כל התסריט שבמסמך הפתוח ב-Word, מההתחלה עד הסוף, לפני שאתה כותב. לכל דמות מרכזית (דמות שמופיעה ביותר מסצנה אחת) כתוב: רצון: מה היא רוצה להשיג לאורך הסרט. מכשול: מה חוסם אותה מבחוץ (אנשים, נסיבות). צורך: מה היא באמת צריכה מתחת לרצון. פחד: מה חוסם אותה מבפנים (פחד, פגם, אמונה שגויה). קשת: מי היא בהתחלה, מי היא בסוף, ובאיזו סצנה היא משתנה. שיפור: איפה הרצון או המכשול לא ברורים בתסריט, ומה כדאי לחזק, עד שני משפטים. אחר כך, לכל סצנה שהדמות מופיעה בה: מה היא רוצה בסצנה הזו ומה חוסם אותה שם. מספרי הסצנות לפי הרשימה שבסוף ההודעה. אל תשנה את המסמך ואל תכתוב הערות. החזר רק את הרשימה, בפורמט הזה בדיוק, שורה לכל שדה:\nדמות | שם הדמות\nרצון | ...\nמכשול | ...\nצורך | ...\nפחד | ...\nקשת | ...\nשיפור | ...\nסצנה N | רוצה: ... | חוסם: ...\nשורת סצנה לכל סצנה שהדמות מופיעה בה, לפי הסדר, ואז הדמות הבאה. אל תשתמש בסימן | בתוך הטקסט.\n\nרשימת הסצנות:\n";
  function buildCharsPrompt() {
    return CHARS_PROMPT + scenes.map(function (s, i) { return (i + 1) + ". " + (s.h || ""); }).join("\n");
  }
  function charsBox() {
    if (charsData === null) charsData = (W.loadChars && W.loadChars()) || [];
    var cards = charsData.map(function (c) {
      var open = !!charOpen[c.name];
      var body = "";
      if (open) {
        body = '<div class="charbody">' + CHAR_FIELDS.map(function (f) {
          return c.f[f[0]] ? '<div class="charf"><b>' + f[1] + '</b><span>' + esc(c.f[f[0]]) + '</span></div>' : '';
        }).join("") +
          (c.sc && c.sc.length ? '<div class="toolh">סצנה אחרי סצנה</div>' + c.sc.map(function (x) {
            var sh = scenes[x.sn - 1] ? scenes[x.sn - 1].h : "";
            return '<button class="charsc" data-sn="' + x.sn + '"><span class="scask" data-sn="' + x.sn + '" title="שאל את Claude רק על הסצנה הזו">✳</span><b>סצנה ' + x.sn + (sh ? ' · ' + esc(sh) : '') + '</b>' +
              (x.want ? '<span><i>רוצה:</i> ' + esc(x.want) + '</span>' : '') + (x.block ? '<span><i>חוסם:</i> ' + esc(x.block) + '</span>' : '') + '</button>';
          }).join("") : '') + '</div>';
      }
      return '<div class="charcard"><button class="charhead" data-n="' + esc(c.name) + '">' + (open ? "▾ " : "◂ ") + esc(c.name) +
        (c.f["רצון"] ? '<span>' + esc(c.f["רצון"]) + '</span>' : '') + '</button>' + body + '</div>';
    }).join("");
    if (charsSetupOpen === null) charsSetupOpen = !charsData.length;
    if (!charsSetupOpen && charsData.length) {
      return '<div class="promptbox"><div class="beattop"><button class="lb" id="charsnew">▾ ניתוח חדש</button><button class="lb" id="charsclear">נקה</button></div>' + cards + '</div>';
    }
    return '<div class="promptbox">' +
      '<div class="toolh">הבקשה ל-Claude (בחלון התסריט)</div>' +
      '<textarea id="charstext" readonly rows="5">' + esc(buildCharsPrompt()) + '</textarea>' +
      '<button class="lb on" id="charscopy">העתק</button> <span class="chgstat" id="charscopied"></span>' +
      '<div class="toolh">תשובת Claude</div>' +
      '<textarea id="charsreply" rows="4" placeholder="הדבק כאן את הניתוח ש-Claude החזיר">' + esc(charsReplyText) + '</textarea>' +
      '<button class="lb on" id="charsapply">הצג ניתוח</button> <button class="lb" id="charsclear">נקה</button>' +
      '<div class="toolnote" id="charsstat">' + esc(charsStat) + '</div>' +
      (cards ? '<div class="toolh">הדמויות</div>' + cards : '') +
      '<div class="toolnote">הבקשה עוברת על כל הסרט. אם Claude נעצר באמצע, כתוב לו "תמשיך" והדבק כאן את כל התשובה יחד. לחיצה על דמות פותחת את הכרטיס שלה; לחיצה על סצנה קופצת אליה.</div></div>';
  }
  function applyChars() {
    var reply = $("charsreply").value || "";
    charsReplyText = reply;
    var out = [], cur = null, bad = 0;
    var strip = function (t, w) { return String(t || "").replace(new RegExp("^\\s*" + w + "\\s*:\\s*"), "").trim(); };
    reply.split(/\n/).forEach(function (line) {
      if (line.indexOf("|") < 0) return;
      var parts = line.split("|").map(function (x) { return x.trim().replace(/^\*+|\*+$/g, "").trim(); });
      var key = parts[0].replace(/^[-*#\s]+/, "").replace(/:$/, "").trim();
      if (key === "דמות") { cur = { name: parts[1] || "דמות", f: {}, sc: [] }; out.push(cur); return; }
      if (!cur) { bad++; return; }
      var sm = /^סצנה\s*(\d+)/.exec(key);
      if (sm) { cur.sc.push({ sn: +sm[1], want: strip(parts[1], "רוצה"), block: strip(parts.slice(2).join(" "), "חוסם") }); return; }
      var known = CHAR_FIELDS.some(function (f) { return f[0] === key; });
      if (known) { cur.f[key] = parts.slice(1).join(" | ").trim(); return; }
      bad++;
    });
    if (!out.length) { charsStat = "לא נמצאה שורה \"דמות | שם\" בתשובה."; renderList(); return; }
    // the same character pasted twice (after "continue") is merged
    var merged = [];
    out.forEach(function (c) {
      var prev = merged.filter(function (m) { return m.name === c.name; })[0];
      if (!prev) { merged.push(c); return; }
      Object.keys(c.f).forEach(function (k) { prev.f[k] = c.f[k]; });
      prev.sc = prev.sc.concat(c.sc);
    });
    charsData = merged;
    if (W.saveChars) W.saveChars(charsData);
    charOpen = {}; if (merged[0]) charOpen[merged[0].name] = true;
    charsSetupOpen = false;
    charsStat = merged.length + " דמויות" + (bad ? ", " + bad + " שורות לא מובנות" : "") + ".";
    renderList();
  }
  document.addEventListener("input", function (e) { if (e.target && e.target.id === "charsreply") charsReplyText = e.target.value; });

  // ---- suggestions: Claude ends a chat answer with a "הצעות לתסריט" block; the panel walks them one card at a time,
  //      like the comparison card: the passage is marked yellow, "הכנס" puts the change in green, then "טופל" / "צריך תיקון"
  var sugList = null, sugReply = "", sugStat = "", sugSetupOpen = null, sugIdx = 0, sugListMode = false;
  var sugLoc = null;        // {k, found, text, style}: where the current card is in the script
  var sugDone = null;       // {k, undo}: just inserted, waiting for "טופל" or "צריך תיקון"
  var sugFix = null;        // {k, text, reply}: instruction to Claude for this card
  var sugRound = false, sugMsg = "", sugLocK = -1;
  var SUG_FMT = "כשאתה מציע שינויים בתסריט, אל תשנה את המסמך. בסוף התשובה הוסף בלוק קוד (```) שמתחיל בשורה \"הצעות לתסריט:\". לכל הצעה: שורה \"הצעה N | סצנה M | למה: הסבר קצר\" (M = מספר הסצנה לפי סדר הכותרות), ואחריה הפעולות: \"במקום: \" עם קטע מדויק מהתסריט ושורה \"יבוא: \" עם הטקסט החדש; \"מחק: \" עם קטע מדויק; \"מחק פסקה: \" עם קטע מדויק מהפסקה; \"מחק שורה: \" עם קטע מדויק משורת דיאלוג, כדי למחוק את כל השורה יחד עם שם הדובר והערת הבימוי שלה; \"אחרי: \" עם קטע מדויק מהפסקה שאחריה נכנסות פסקאות חדשות, ושורה לכל פסקה שמתחילה ב-[תיאור], [דמות], [דיאלוג] או [הערת בימוי]; או \"החלף סצנה:\" ואחריו כל הסצנה החדשה בלי הכותרת. קטע מדויק = מילה במילה מהתסריט, בלי מירכאות מסביב, עד 100 תווים, וארוך מספיק כדי שיופיע רק פעם אחת. כל הצעה עומדת בפני עצמה: שתי הצעות לא נוגעות באותו טקסט.";
  function unq(t) { return String(t || "").trim().replace(/^["“”«'`]+/, "").replace(/["“”»'`]+$/, "").trim(); }
  // the block may come with markdown around it: code fences, bold, bullets, numbering
  function parseSugBlock(text) {
    // copying from the chat brings invisible direction marks and no-break spaces: they would make the quote unfindable
    var t = String(text || "").replace(/[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g, "").replace(/\u00a0/g, " ")
      .replace(/\r/g, "\n").replace(/```[a-zA-Z]*/g, "\n").replace(/\*\*/g, "");
    var at = t.search(/הצעות\s+לתסריט/);
    if (at < 0) return null;
    var lines = t.slice(at).split("\n").slice(1).map(function (l) { return l.replace(/^\s*(?:[-*•>]\s+|\d+[.)]\s+)/, "").trim(); }).filter(Boolean);
    var out = [], cur = null;
    lines.forEach(function (l) {
      var hl = l.replace(/^#+\s*/, "");
      if (/^הצעה\s*\d+/.test(hl) || (/^הצעה/.test(hl) && hl.indexOf("|") >= 0)) {
        var parts = l.split("|").map(function (x) { return x.trim(); });
        var snm = /סצנה\s*(\d+)/.exec(l), why = "";
        parts.forEach(function (x) { if (/^למה\s*:/.test(x)) why = x.replace(/^למה\s*:\s*/, ""); });
        cur = { n: out.length + 1, sn: snm ? +snm[1] : 0, why: why, body: [] };
        out.push(cur); return;
      }
      if (cur) cur.body.push(l);
    });
    return out.map(function (c) {
      var sg = parseSug("הצעה:\n" + c.body.join("\n")) || { ops: [], ok: false };
      sg.ops.forEach(function (o) {
        if (o.old !== undefined) o.old = unq(o.old);
        if (o.neu !== undefined) o.neu = unq(o.neu);
        if (o.after !== undefined) o.after = unq(o.after);
      });
      var err = "";
      if (!sg.ok) err = "אין בהצעה פעולה שאפשר להכניס";
      else if (sg.ops.some(function (o) { return o.op === "add" && !o.after; })) err = "חסרה שורת \"אחרי:\" שאומרת איפה להוסיף";
      else if (sg.scene && !c.sn) err = "חסר מספר סצנה לשכתוב";
      return { n: c.n, sn: c.sn, why: c.why, ops: sg.ops, state: err ? "bad" : "new", err: err, bms: [] };
    });
  }
  // "what can go": Claude reads the chosen scenes and suggests cuts, in the same block, walked through in the cards
  var CUT_PROMPT = "מה אפשר להוריד. קרא במסמך רק את הסצנות שברשימה למטה, כל אחת מהכותרת שלה ועד הכותרת של הסצנה הבאה. אל תשנה את המסמך. " +
    "קיצור אגרסיבי: הצע להוריד כל מה שהסצנה יכולה לעמוד בלעדיו, כדי להגיע לתסריט הכי הדוק שאפשר. אני אדלג על מה שלא מתאים לי. מה לחפש: " +
    "שורות דיאלוג שחוזרות על עצמן, שמסבירות מה שכבר רואים, או שאומרות את הסבטקסט במילים; מילים ומשפטים מיותרים בתיאור (קצר אותם בלי לשנות מה קורה); " +
    "חילופי דברים או ביט שלם שלא מקדם את הסצנה. לפני שאתה מציע להוריד משהו, חפש במסמך (חיפוש, לא קריאה מלאה) את מילות המפתח שלו, " +
    "ואם סצנה אחרת תלויה בו, כתוב את זה ב\"למה\". אם לדעתך סצנה שלמה לא נחוצה, כתוב את זה רק בצ'אט: איזו סצנה, ומה הסרט מפסיד בלעדיה. סצנה שלמה לא נכנסת לבלוק. " +
    "בצ'אט: שורה קצרה לכל הצעה, מה יורד ולמה. בסוף: " + SUG_FMT.replace(/^כשאתה מציע שינויים בתסריט, אל תשנה את המסמך\. בסוף התשובה /, "") +
    " בקיצורים השתמש ב\"מחק:\" (מילים או משפט), ב\"מחק שורה:\" (שורת דיאלוג שלמה עם שם הדובר), ב\"מחק פסקה:\" (פסקת תיאור שלמה), או ב\"במקום:\" ו\"יבוא:\" כשמקצרים משפט. כל קיצור הוא הצעה נפרדת.\n\nהסצנות:\n";
  function buildCutPrompt() {
    var names = scenes.map(function (sc, i) { return beatSel[i] ? "- סצנה " + (i + 1) + ": " + (sc.h || "") : ""; }).filter(Boolean).join("\n");
    return CUT_PROMPT + (names || "(עוד לא נבחרו סצנות)");
  }
  // ---------- consultation: a high-level talk about the film, no line edits
  var talkQ = "", talkScenes = false;
  function buildTalkPrompt() {
    var beats = (W.loadBeats && W.loadBeats()) || [];
    var map = scenes.map(function (sc, i) {
      var bs = beats.filter(function (b) { return b.sn === i + 1; }).map(function (b) { return b.name; });
      return (i + 1) + ". " + (sc.h || "") + (sc.s ? " — " + sc.s : "") + (bs.length ? " [ביטים: " + bs.join(" / ") + "]" : "");
    }).join("\n");
    var sel = talkScenes ? scenes.map(function (sc, i) { return beatSel[i] ? "- סצנה " + (i + 1) + ": " + (sc.h || "") : ""; }).filter(Boolean).join("\n") : "";
    return "התייעצות: " + (talkQ.trim() || "(כתוב כאן מה מעסיק אותך בסרט)") +
      "\n\nמפת הסרט מהחלונית (סצנה, תקציר, ביטים):\n" + (map || "(אין סצנות)") +
      (sel ? "\n\nהסצנות שאני רוצה לדבר עליהן (קרא רק אותן במסמך):\n" + sel : "");
  }
  function talkBox() {
    return '<div class="toolgrp"><div class="toolh">התייעצות על הסרט</div>' +
      '<div class="toolnote">שיחה בגובה הסרט: נושא, דמויות, מבנה, מה הסרט רוצה להיות. Claude לא מציע שינויים בשורות ולא נוגע במסמך. הוא מקבל את מפת הסצנות, התקצירים והביטים מהחלונית.</div>' +
      '<div class="toolh">מה מעסיק אותך?</div>' +
      '<textarea id="talkq" rows="3" placeholder="למשל: אני מרגיש שהמערכה השנייה מאבדת את יעל. מה היא רוצה בכלל?">' + esc(talkQ) + '</textarea>' +
      '<label class="beatrow"><input type="checkbox" id="talkscn"' + (talkScenes ? " checked" : "") + '><span>לדבר גם על סצנות מסוימות</span></label>' +
      (talkScenes ? pickerHtml() : '') +
      '<textarea id="talktext" readonly rows="3">' + esc(buildTalkPrompt()) + '</textarea>' +
      '<button class="lb on" id="talkcopy">העתק פתיחה</button> <span class="chgstat" id="talkcopied"></span>' +
      '<div class="toolnote">אפשר גם בלי הכפתור: מתחילים הודעה ל-Claude במילה "התייעצות:".</div></div>';
  }
  function talkClick(e) {
    if (e.target.id === "talkscn") { talkScenes = e.target.checked; renderList(); return; }
    if (e.target.closest("#talkcopy")) { talkQ = $("talkq").value; refreshPrompts(); copyFrom("talktext", "talkcopied"); return; }
    if (e.target.closest("#beatsfold")) { beatsPickOpen = !beatsPickOpen; renderList(); return; }
    if (e.target.closest("#beatsall") || e.target.closest("#beatsnone")) {
      var on = !!e.target.closest("#beatsall");
      scenes.forEach(function (sc, i) { beatSel[i] = on; });
      renderList(); return;
    }
    if (e.target.classList && e.target.classList.contains("beatcb")) { beatSel[+e.target.dataset.i] = e.target.checked; refreshPrompts(); return; }
  }
  document.addEventListener("input", function (e) {
    if (e.target && e.target.id === "talkq") { talkQ = e.target.value; var tt = $("talktext"); if (tt) tt.value = buildTalkPrompt(); }
  });
  function sugSave() {
    if (W.saveSugs) W.saveSugs((sugList || []).map(function (it) { return { n: it.n, sn: it.sn, why: it.why, ops: it.ops, edOps: it.edOps || null, state: it.state, err: it.err }; }));
  }
  function sugOpen() { return (sugList || []).map(function (it, k) { return k; }).filter(function (k) { return sugList[k].state === "new" || sugList[k].state === "bad"; }); }
  function sugOpsHtml(it) {
    return it.ops.map(function (o) {
      var fd = function (q) { return ' sugfind" data-find="' + esc(q) + '" title="קפוץ למקום בתסריט'; };
      if (o.op === "replace") return '<div class="sugl' + fd(o.old) + '"><span class="sugt">במקום</span><s>' + esc(o.old) + '</s></div><div class="sugl"><span class="sugt">יבוא</span>' + esc(o.neu) + '</div>';
      if (o.op === "delete") return '<div class="sugl' + fd(o.old) + '"><span class="sugt">מחק</span><s>' + esc(o.old) + '</s></div>';
      if (o.op === "delpara") return '<div class="sugl' + fd(o.old) + '"><span class="sugt">מחק פסקה</span><s>' + esc(o.old) + '</s></div>';
      if (o.op === "delline") return '<div class="sugl' + fd(o.old) + '"><span class="sugt">מחק שורה</span><s>' + esc(o.old) + '</s> <small>(עם שם הדובר)</small></div>';
      var ls = o.lines.map(function (ln) { return '<div class="sugl"><span class="sugt">' + esc(ln.style) + '</span>' + esc(ln.text) + '</div>'; }).join("");
      return (o.op === "scene" ? '<div class="sugi"><b>שכתוב של כל הסצנה</b> (הכותרת נשארת). "צריך תיקון" מחזיר אותה.</div>' : '<div class="sugi' + fd(o.after) + '">אחרי: ' + esc(o.after) + '</div>') + ls;
    }).join('<div class="sugsep"></div>');
  }
  function sugWhere(it) {
    var sh = it.sn && scenes[it.sn - 1] ? scenes[it.sn - 1].h : "";
    var h = '<div class="cardwhere">' + (it.sn ? 'סצנה ' + it.sn + (sh ? ' · ' + esc(sh) : '') : 'סצנה לא ידועה') + '</div>';
    if (sugLoc && sugLoc.k === sugIdx) {
      if (sugLoc.found) h += '<div class="sugline"><span class="sugt">' + esc(sugLoc.style || "") + '</span>' + esc(String(sugLoc.text || "").trim().slice(0, 220)) + '</div>';
      else if (sugLoc.already) h += '<div class="sugline"><span class="sugt">' + esc(sugLoc.style || "") + '</span>' + esc(String(sugLoc.text || "").trim().slice(0, 220)) + '</div>' +
        '<div class="sugok">נראה שההצעה כבר נמצאת בתסריט (השורה מסומנת במסמך). אם זה נכון, לחץ "✓ טופל".</div>';
      else h += '<div class="sugerr">הקטע שההצעה מצטטת לא נמצא בתסריט' + (sugLoc.key ? ': "' + esc(String(sugLoc.key).slice(0, 80)) + '"' : '') + '. אפשר לבקש מ-Claude לתקן (הוראה ל-Claude).</div>' + (sugLoc.dbg ? '<div class="sugdbg">' + esc(sugLoc.dbg) + '</div>' : '');
    }
    return h;
  }
  // the user's own version of a suggestion: Claude's ops stay as they are, it.edOps holds the edit
  var sugEd = null;   // {k, ops} while the edit box is open
  function sugOpsOf(it) { return it.edOps || it.ops; }
  function sugCanEdit(it) { return it.ops.some(function (o) { return o.op === "replace" || o.op === "add" || o.op === "scene"; }); }
  function sugRows(t) { return Math.max(2, Math.ceil(String(t || "").length / 34)); }
  function sugEditHtml(ops) {
    return ops.map(function (o, j) {
      if (o.op === "replace") return '<div class="sugl"><span class="sugt">במקום</span><s>' + esc(o.old) + '</s></div>' +
        '<div class="sugl"><span class="sugt">יבוא</span></div><textarea class="sugedta" data-o="' + j + '" rows="' + sugRows(o.neu) + '">' + esc(o.neu) + '</textarea>';
      if (o.op === "add" || o.op === "scene") {
        return (o.op === "scene" ? '<div class="sugi"><b>שכתוב של כל הסצנה</b></div>' : '<div class="sugi">אחרי: ' + esc(o.after) + '</div>') +
          o.lines.map(function (ln, l) {
            return '<div class="sugl"><span class="sugt">' + esc(ln.style) + '</span></div><textarea class="sugedta" data-o="' + j + '" data-l="' + l + '" rows="' + sugRows(ln.text) + '">' + esc(ln.text) + '</textarea>';
          }).join("");
      }
      return sugOpsHtml({ ops: [o] });
    }).join('<div class="sugsep"></div>');
  }
  var SUG_STATE = { "new": "פתוחה", bad: "לא אפשר להכניס", done: "הוכנסה", kept: "טופל בלי שינוי" };
  function sugsBox() {
    if (sugList === null) sugList = (W.loadSugs && W.loadSugs()) || [];
    if (sugSetupOpen === null) sugSetupOpen = !sugList.length;
    if (sugSetupOpen || !sugList.length) {
      return '<div class="promptbox">' +
        (sugList.length ? '<div class="beattop"><button class="lb" id="sugback">◂ חזרה להצעות</button></div>' : '') +
        '<div class="toolh">מה אפשר להוריד?</div>' +
        '<div class="toolnote">בחר סצנות, העתק את הבקשה ל-Claude, והדבק את התשובה שלו בתיבה שלמטה. כל קיצור מופיע בכרטיס משלו.</div>' +
        pickerHtml() +
        '<textarea id="cuttext" readonly rows="3">' + esc(buildCutPrompt()) + '</textarea>' +
        '<button class="lb on" id="cutcopy">העתק בקשה</button> <span class="chgstat" id="cutcopied"></span>' +
        '<div class="toolh">תשובת Claude</div>' +
        '<textarea id="sugreply" rows="6" placeholder="העתק מ-Claude את כל התשובה, עם הבלוק &quot;הצעות לתסריט&quot; שבסוף, והדבק כאן">' + esc(sugReply) + '</textarea>' +
        '<button class="lb on" id="sugapply">הצג הצעות</button>' +
        '<div class="toolnote" id="sugstat">' + esc(sugStat) + '</div>' +
        '<div class="toolnote">אם בתשובה אין בלוק הצעות: <button class="lb" id="sugfmt">העתק בקשה לפורמט</button> <span class="chgstat" id="sugfmtmsg"></span></div></div>';
    }
    var open = sugOpen();
    var top = function (label) {
      return '<div class="cardtop"><button class="lb" id="suglist">' + (sugListMode ? '▣ כרטיס' : '☰ רשימה') + '</button>' +
        '<span class="cardpos">' + label + '</span>' +
        '<span class="cardnav"><button class="lb" id="sugprev" title="הקודמת">→</button><button class="lb" id="sugnext" title="הבאה">←</button></span></div>';
    };
    var foot = '<div class="cardfoot"><button class="linkbtn" id="sugnew">הצעות חדשות / מה להוריד</button> · <button class="linkbtn" id="sugclear">נקה הכל</button></div>';
    if (sugListMode) {
      return '<div class="card">' + top(open.length + " פתוחות מתוך " + sugList.length) + sugList.map(function (it, k) {
        return '<button class="sugrow s-' + it.state + (k === sugIdx ? ' sel' : '') + '" data-k="' + k + '"><b>הצעה ' + it.n + (it.sn ? ' · סצנה ' + it.sn : '') + '</b>' +
          '<span class="sugst">' + (SUG_STATE[it.state] || "") + '</span>' + (it.why ? '<span class="sugwhy">' + esc(it.why) + '</span>' : '') + '</button>';
      }).join("") + foot + '</div>';
    }
    if (sugDone) {
      var di = sugList[sugDone.k];
      return '<div class="card">' + top("✓ הוכנס") + sugWhere(di) +
        '<div class="sugbox donebox">השינוי מסומן בירוק במסמך. בדוק אותו: אם הוא טוב, "טופל". אם לא, "צריך תיקון" מחזיר את הטקסט למה שהיה ופותח הוראה ל-Claude.</div>' +
        (sugMsg ? '<div class="toolnote cardmsg">' + esc(sugMsg) + '</div>' : '') +
        '<div class="cardact" style="grid-template-columns:1fr 1fr"><button class="bigbtn on" id="sugdoneok">✓ טופל</button><button class="bigbtn" id="sugdonefix">צריך תיקון</button></div></div>';
    }
    if (sugRound || !open.length) {
      return '<div class="card">' + top("סיימת סיבוב") + '<div class="cardbar"><span style="width:100%"></span></div>' +
        '<div class="sugbox empty2">' + (open.length ? 'נשארו ' + open.length + ' הצעות פתוחות (דילגת עליהן).' : 'עברת על כל ההצעות.') + '</div>' +
        (open.length ? '<button class="bigbtn on" id="sugrestart">התחל שוב מהראשונה שפתוחה</button>' : '<button class="bigbtn on" id="sugnew">✂ מה אפשר להוריד? / הצעות חדשות</button>') + foot + '</div>';
    }
    if (open.indexOf(sugIdx) < 0) sugIdx = open[0];
    var it = sugList[sugIdx], pos = open.indexOf(sugIdx);
    var html = '<div class="card">' + top("הצעה " + (pos + 1) + " מתוך " + open.length) +
      '<div class="cardbar"><span style="width:' + Math.round(100 * pos / open.length) + '%"></span></div>' +
      sugWhere(it) +
      (it.why ? '<div class="cardwhat">' + esc(it.why) + '</div>' : '') +
      (sugEd && sugEd.k === sugIdx
        ? '<div class="sugbox sugedbox"><div class="sughead">עריכה · מה שתכתוב כאן ייכנס לתסריט</div>' + sugEditHtml(sugEd.ops) +
          '<div class="chgrow"><button class="lb on" id="sugedsave">שמור עריכה</button><button class="linkbtn" id="sugedcancel">בטל</button></div></div>'
        : it.edOps
          ? '<div class="sugbox"><div class="sughead">הגרסה שלך (ערכת את ההצעה של Claude) · <button class="linkbtn" id="sugedreset">חזרה להצעה של Claude</button></div>' + sugOpsHtml({ ops: it.edOps }) + '</div>'
          : '<div class="sugbox"><div class="sughead">ההצעה של Claude</div>' + sugOpsHtml(it) + '</div>') +
      (it.err ? '<div class="sugerr">' + esc(it.err) + '</div>' : '');
    if (sugFix && sugFix.k === sugIdx) {
      html += '<div class="instrbox"><div class="sughead">הוראה ל-Claude</div>' +
        '<textarea id="sugfixtext" rows="3" placeholder="למשל: שהיא לא תגיד את זה במילים, רק תניח את הסל.">' + esc(sugFix.text) + '</textarea>' +
        '<div class="chgrow"><button class="lb on" id="sugfixcopy">העתק בקשה ל-Claude</button><span class="chgstat" id="sugfixmsg"></span></div>' +
        '<div class="sughead">התשובה של Claude</div>' +
        '<textarea id="sugfixreply" rows="3" placeholder="הדבק כאן את התשובה (עם הבלוק הצעות לתסריט)">' + esc(sugFix.reply) + '</textarea>' +
        '<div class="chgrow"><button class="lb on" id="sugfixapply">החלף את ההצעה</button><button class="linkbtn" id="sugfixcancel">בטל</button></div></div>';
    }
    if (sugMsg) html += '<div class="toolnote cardmsg">' + esc(sugMsg) + '</div>';
    var editing = sugEd && sugEd.k === sugIdx;
    var canIns = it.state === "new" && !editing && !(sugLoc && sugLoc.k === sugIdx && !sugLoc.found);
    var edBtn = !editing && sugCanEdit(it) ? '<button class="bigbtn instrbtn" id="sugedit">✏️ ערוך</button>' : '';
    var fxBtn = sugFix && sugFix.k === sugIdx ? '' : '<button class="bigbtn instrbtn" id="sugfixopen">✎ הוראה ל-Claude</button>';
    html += '<div class="cardact"><button class="bigbtn on" id="sugins"' + (canIns ? '' : ' disabled') + '>הכנס</button>' +
      '<button class="bigbtn" id="sugskip">דלג</button><button class="bigbtn" id="sugkeep">✓ טופל</button></div>' +
      (edBtn && fxBtn ? '<div class="sugbtn2">' + edBtn + fxBtn + '</div>' : edBtn + fxBtn) +
      foot + '</div>';
    return html;
  }
  // show card k: mark its passage in the script and read which line it is
  function sugShow(k) {
    sugIdx = k; sugMsg = ""; sugDone = null; sugRound = false;
    if (sugFix && sugFix.k !== k) sugFix = null;
    if (sugEd && sugEd.k !== k) sugEd = null;
    sugLoc = null; sugLocK = k; renderList();
    var it = sugList[k];
    if (!it || !W.sugLocate) return;
    W.sugLocate({ sn: it.sn, ops: it.ops }).then(function (r) {
      if (sugIdx !== k) return;
      sugLoc = { k: k, found: !!(r && r.found), text: r && r.text, style: r && r.style, key: r && r.key, dbg: r && r.dbg, already: !!(r && r.already) };
      if (view === "sugs") renderList();
    }).catch(function (er) { sugMsg = (er && er.message) || String(er); renderList(); });
  }
  function sugAuto() {
    if (!sugSetupOpen && !sugListMode && !sugDone && !sugRound && sugList && sugList.length && sugLocK !== sugIdx) {
      var open = sugOpen();
      if (!open.length) return;
      sugLocK = sugIdx;
      setTimeout(function () { sugShow(open.indexOf(sugIdx) >= 0 ? sugIdx : open[0]); }, 0);
    }
  }
  function sugStep(dir) {
    var open = sugOpen();
    if (!open.length) { sugRound = true; W.clearCardMarks().catch(function () {}); renderList(); return; }
    var ix = open.indexOf(sugIdx);
    if (dir > 0) {
      var nx = open.filter(function (k) { return k > sugIdx; })[0];
      if (nx === undefined) { sugRound = true; sugLoc = null; W.clearCardMarks().catch(function () {}); renderList(); return; }
      sugShow(nx);
    } else sugShow(ix <= 0 ? open[open.length - 1] : open[ix - 1]);
  }
  function sugApply() {
    var reply = $("sugreply") ? $("sugreply").value : sugReply;
    sugReply = reply;
    var parsed = parseSugBlock(reply);
    if (!parsed) { sugStat = "לא מצאתי בתשובה את הבלוק \"הצעות לתסריט\". בקש מ-Claude לכתוב את ההצעות בפורמט (הכפתור למטה מעתיק את הבקשה)."; renderList(); return; }
    if (!parsed.length) { sugStat = "הבלוק \"הצעות לתסריט\" ריק."; renderList(); return; }
    sugList = parsed; sugSave();
    sugReply = ""; sugStat = ""; sugSetupOpen = false; sugListMode = false;
    sugShow(sugOpen()[0] || 0);
  }
  function sugFixPrompt(it, text) {
    var sh = it.sn && scenes[it.sn - 1] ? scenes[it.sn - 1].h : "";
    var cur = sugOpsOf(it).map(function (o) {
      if (o.op === "replace") return "במקום: " + o.old + "\nיבוא: " + o.neu;
      if (o.op === "delete") return "מחק: " + o.old;
      if (o.op === "delpara") return "מחק פסקה: " + o.old;
      if (o.op === "delline") return "מחק שורה: " + o.old;
      return (o.op === "scene" ? "החלף סצנה:" : "אחרי: " + o.after) + "\n" + o.lines.map(function (l) { return "[" + l.style + "] " + l.text; }).join("\n");
    }).join("\n");
    return "תקן את ההצעה הזו לתסריט, בסצנה " + it.sn + (sh ? " (" + sh + ")" : "") + ". קרא במסמך רק את הסצנה הזו ואל תשנה את המסמך.\nההצעה הנוכחית:\n" + cur +
      "\nההוראה שלי: " + text + "\nענה בקצרה, ובסוף כתוב בלוק קוד עם \"הצעות לתסריט:\" ובו הצעה אחת בלבד (הצעה 1), באותו פורמט.";
  }
  var SKILL_LINE = "הפעל את הסקיל fund-screenplay ועבוד לפי הכללים שלו. ענה לי בעברית בלבד.";
  function withSkill(t) { t = String(t || ""); return t.indexOf("fund-screenplay") === 0 || t.indexOf(SKILL_LINE) === 0 ? t : SKILL_LINE + "\n\n" + t; }
  function sugCopy(text, msgId) {
    text = withSkill(text);
    var b = $(msgId), done = function () { if (b) b.textContent = "הועתק. הדבק ב-Claude (Cmd+V)"; };
    try { if (navigator.clipboard && navigator.clipboard.writeText) { navigator.clipboard.writeText(text).then(done, function () { fallbackCopy(text); done(); }); return; } } catch (er) {}
    fallbackCopy(text); done();
  }
  function sugClick(e) {
    if (e.target.closest("#cutcopy")) { copyFrom("cuttext", "cutcopied"); return; }
    if (e.target.closest("#beatsfold")) { beatsPickOpen = !beatsPickOpen; renderList(); return; }
    if (e.target.closest("#beatsall") || e.target.closest("#beatsnone")) {
      var allOn = !!e.target.closest("#beatsall");
      scenes.forEach(function (sc, i) { beatSel[i] = allOn; });
      document.querySelectorAll(".beatcb").forEach(function (cb) { cb.checked = allOn; });
      refreshPrompts(); return;
    }
    if (e.target.classList && e.target.classList.contains("beatcb")) { beatSel[+e.target.dataset.i] = e.target.checked; refreshPrompts(); return; }
    if (e.target.closest("#sugapply")) { sugApply(); return; }
    if (e.target.closest("#sugnew")) { sugSetupOpen = true; renderList(); return; }
    if (e.target.closest("#sugback")) { sugSetupOpen = false; renderList(); return; }
    if (e.target.closest("#sugfmt")) { sugCopy(SUG_FMT, "sugfmtmsg"); return; }
    if (e.target.closest("#sugclear")) {
      W.clearCardMarks().catch(function () {});
      sugList = []; sugSave(); sugDone = null; sugFix = null; sugLoc = null; sugSetupOpen = true; renderList(); return;
    }
    if (e.target.closest("#suglist")) { sugListMode = !sugListMode; renderList(); return; }
    var row = e.target.closest(".sugrow");
    if (row) { sugListMode = false; var rk = +row.dataset.k, rit = sugList[rk]; if (rit && (rit.state === "done" || rit.state === "kept")) rit.state = "new"; sugShow(rk); return; }
    if (e.target.closest("#sugprev")) { sugStep(-1); return; }
    if (e.target.closest("#sugnext") || e.target.closest("#sugskip")) { sugStep(1); return; }
    if (e.target.closest("#sugrestart")) { sugRound = false; sugShow(sugOpen()[0]); return; }
    var it = sugList[sugIdx];
    if (e.target.closest("#sugkeep")) { it.state = "kept"; sugSave(); W.clearCardMarks().catch(function () {}); sugStep(1); return; }
    if (e.target.closest("#sugins")) {
      var chk = W.listChangeMarks ? W.listChangeMarks() : Promise.resolve(null);
      chk.then(function (m) {
        if (m && m.length) { sugMsg = "מוצגים סימוני שינויים מול דראפט. קודם לחץ \"הסתר\" ב-השוואות ← דראפטים."; renderList(); return; }
        sugMsg = "מכניס…"; renderList();
        return W.clearCardMarks().then(function () { return W.sugInsert({ sn: it.sn, ops: sugOpsOf(it) }); }).then(function (undo) {
          sugDone = { k: sugIdx, undo: undo }; sugMsg = ""; renderList();
        });
      }).catch(function (er) { sugMsg = "לא הוכנס: " + (er && er.message ? er.message : er); renderList(); });
      return;
    }
    if (e.target.closest("#sugdoneok")) {
      var dk = sugDone.k; sugList[dk].state = "done"; sugSave(); sugDone = null;
      W.clearCardMarks().catch(function () {}).then(function () { sugStep(1); });
      return;
    }
    if (e.target.closest("#sugdonefix")) {
      var d = sugDone;
      W.undoSuggestion(d.undo).then(function () {
        sugDone = null; sugFix = { k: d.k, text: "", reply: "" }; sugShow(d.k);
      }).catch(function (er) { sugMsg = (er && er.message) || String(er); renderList(); });
      return;
    }
    if (e.target.closest("#sugfixopen")) { sugFix = { k: sugIdx, text: "", reply: "" }; renderList(); return; }
    if (e.target.closest("#sugedit")) { sugEd = { k: sugIdx, ops: JSON.parse(JSON.stringify(sugOpsOf(it))) }; renderList(); return; }
    if (e.target.closest("#sugedcancel")) { sugEd = null; renderList(); return; }
    if (e.target.closest("#sugedreset")) { it.edOps = null; sugSave(); renderList(); return; }
    if (e.target.closest("#sugedsave")) {
      var eo = sugEd.ops.map(function (o) {
        if (o.lines) o.lines = o.lines.filter(function (ln) { return String(ln.text).trim(); });
        if (o.op === "replace" && !String(o.neu).trim()) return { op: "delete", old: o.old };
        return o;
      }).filter(function (o) { return !o.lines || o.lines.length; });
      if (!eo.length) { sugMsg = "העריכה ריקה. אם לא צריך את ההצעה, לחץ \"דלג\" או \"✓ טופל\"."; renderList(); return; }
      it.edOps = JSON.stringify(eo) === JSON.stringify(it.ops) ? null : eo;
      sugEd = null; sugMsg = ""; sugSave(); sugShow(sugIdx); return;
    }
    if (e.target.closest("#sugfixcancel")) { sugFix = null; renderList(); return; }
    if (e.target.closest("#sugfixcopy")) {
      var tx = ($("sugfixtext") && $("sugfixtext").value || "").trim();
      if (!tx) { $("sugfixmsg").textContent = "כתוב קודם מה לשנות"; return; }
      sugFix.text = tx; sugCopy(sugFixPrompt(it, tx), "sugfixmsg"); return;
    }
    if (e.target.closest("#sugfixapply")) {
      var np = parseSugBlock($("sugfixreply") ? $("sugfixreply").value : "");
      if (!np || !np[0]) { sugMsg = "לא מצאתי בתשובה בלוק \"הצעות לתסריט\" עם הצעה."; renderList(); return; }
      var nw = np[0];
      it.ops = nw.ops; it.edOps = null; sugEd = null; it.why = nw.why || it.why; if (nw.sn) it.sn = nw.sn; it.state = nw.state; it.err = nw.err;
      sugSave(); sugFix = null; sugShow(sugIdx);
      return;
    }
    var sf = e.target.closest(".sugfind");
    if (sf && it) { W.sugLocate({ sn: it.sn, ops: [{ op: "delete", old: sf.dataset.find }] }).then(function (r) { if (!r || !r.found) { sugMsg = "לא נמצא בתסריט: \"" + sf.dataset.find.slice(0, 60) + "\"" + (r && r.dbg ? " · " + r.dbg : ""); renderList(); } }).catch(showErr); return; }
    if (!sugListMode && e.target.closest(".cardwhere, .sugline")) sugShow(sugIdx);
  }
  document.addEventListener("input", function (e) {
    if (!e.target) return;
    if (e.target.id === "sugreply") sugReply = e.target.value;
    if (e.target.id === "sugfixtext" && sugFix) sugFix.text = e.target.value;
    if (e.target.id === "sugfixreply" && sugFix) sugFix.reply = e.target.value;
    if (e.target.classList && e.target.classList.contains("sugedta") && sugEd) {
      var eop = sugEd.ops[+e.target.dataset.o];
      if (!eop) return;
      if (e.target.dataset.l !== undefined) eop.lines[+e.target.dataset.l].text = e.target.value; else eop.neu = e.target.value;
    }
  });
  // the Claude icon on a scene: copies a request that keeps Claude inside that one scene
  document.addEventListener("click", function (e) {
    var ic = e.target.closest && e.target.closest(".scask");
    if (!ic) return;
    e.preventDefault(); e.stopPropagation();
    var n = +ic.dataset.sn, sc = scenes[n - 1];
    var txt = "שאלה על סצנה " + n + " בלבד" + (sc && sc.h ? ": \"" + sc.h + "\"" : "") + ". " +
      "קרא במסמך רק את הסצנה הזו, מהכותרת שלה ועד הכותרת של הסצנה הבאה. אל תקרא את שאר המסמך ואל תשנה אותו. ענה בצ'אט בלבד, קצר וממוקד.\n" +
      "השאלה שלי: ";
    txt = withSkill(txt);
    var old = ic.textContent;
    var done = function () { ic.textContent = "✓"; ic.classList.add("ok"); setTimeout(function () { ic.textContent = old; ic.classList.remove("ok"); }, 1500); };
    try { if (navigator.clipboard && navigator.clipboard.writeText) { navigator.clipboard.writeText(txt).then(done, function () { fallbackCopy(txt); done(); }); return; } } catch (er) {}
    fallbackCopy(txt); done();
  }, true);
  // ---------- actions: Claude lists every physical action per character; each character gets its own highlight colour
  var actsOpen = false;
  var actsData = null;         // {map:{name:colourIndex}, chars:[{name, c, n}], miss} kept in the document settings
  var actsReplyText = "";
  var actsStat = "";
  var actsSetupOpen = null;
  var ACT_PALETTE = ["#FFFF00", "#00FF00", "#FF0000", "#808000", "#800080", "#008080"];
  var ACTS_PROMPT = "סימון פעולות בסצנות. פתח את המסמך הפתוח ב-Word ומצא את הסצנות שברשימה למטה לפי הכותרת שלהן. עבור על כל סצנה שורה אחרי שורה, ומצא כל פעולה פיזית של דמות: כל מה שדמות עושה בגוף (מוציאה, לובש, מתקרבת, זורקת, מחבקת, יוצאת), בשורות התיאור ובהערות הבימוי. אל תסמן דיאלוג, ואל תסמן תיאור של מקום או חפץ בלי פעולה. אל תשנה את המסמך ואל תכתוב הערות. החזר רק רשימה, שורה לכל פעולה, לפי הסדר, בפורמט:\nסצנה N | שם הדמות | הפעולה כפי שהיא כתובה\nהפעולה: המילים של הפעולה בלבד, מילה במילה מהמסמך, 2 עד 10 מילים (למשל: מוציאה גופייה מאחד מארגזי הבגדים). שם הדמות בדיוק כמו בתסריט. אל תשתמש בסימן | בתוך השדות.\n\nהסצנות:\n";
  function buildActsPrompt() {
    var names = scenes.map(function (s, i) { return beatSel[i] ? "- סצנה " + (i + 1) + ": " + (s.h || "") : ""; }).filter(Boolean).join("\n");
    return ACTS_PROMPT + (names || "(עוד לא נבחרו סצנות)");
  }
  function actsBox() {
    if (actsData === null) actsData = (W.loadActs && W.loadActs()) || { map: {}, chars: [], miss: 0 };
    var chars = actsData.chars || [];
    var legend = chars.length ? '<div class="beatres">' + chars.map(function (c) {
      return '<div class="actrow"><span class="beatsw" style="background:' + c.c + '"></span><b>' + esc(c.name) + '</b><span>' + c.n + ' פעולות</span></div>';
    }).join("") + (actsData.miss ? '<div class="toolnote">' + actsData.miss + ' פעולות לא נמצאו בטקסט.</div>' : '') + '</div>' : '';
    if (actsSetupOpen === null) actsSetupOpen = !chars.length;
    if (!actsSetupOpen && chars.length) {
      return '<div class="promptbox"><div class="beattop"><button class="lb" id="actsnew">▾ סימון חדש</button><button class="lb" id="actsclear">נקה פעולות</button></div>' + legend + '</div>';
    }
    return '<div class="promptbox">' + pickerHtml() +
      '<div class="toolh">הבקשה ל-Claude (בחלון התסריט)</div>' +
      '<textarea id="actstext" readonly rows="5">' + esc(buildActsPrompt()) + '</textarea>' +
      '<button class="lb on" id="actscopy">העתק</button> <span class="chgstat" id="actscopied"></span>' +
      '<div class="toolh">תשובת Claude</div>' +
      '<textarea id="actsreply" rows="4" placeholder="הדבק כאן את הרשימה ש-Claude החזיר">' + esc(actsReplyText) + '</textarea>' +
      '<button class="lb on" id="actsapply">סמן פעולות</button> <button class="lb" id="actsclear">נקה פעולות</button>' +
      '<div class="toolnote" id="actsstat">' + esc(actsStat) + '</div>' +
      (legend ? '<div class="toolh">הדמויות</div>' + legend : '') +
      '<div class="toolnote">כל דמות מסומנת בצבע משלה: הראשונה בצהוב, השנייה בירוק, ואחריהן צבעים נוספים. סימון פעולה על טקסט של ביט מחליף שם את צבע הביט, ו"נקה פעולות" מחזיר אותו.</div></div>';
  }
  function applyActs() {
    var reply = $("actsreply").value || "";
    actsReplyText = reply;
    var map = (actsData && actsData.map) || {}, next = 0, items = [], bad = 0;
    Object.keys(map).forEach(function (k) { next = Math.max(next, map[k] + 1); });
    reply.split(/\n/).forEach(function (line) {
      if (line.indexOf("|") < 0) return;
      var parts = line.split("|").map(function (x) { return x.trim(); });
      var m = /(\d+)/.exec(parts[0] || "");
      var ch = (parts[1] || "").replace(/[:.]$/, "").trim();
      var quote = parts.slice(2).join("|").replace(/^["“”׳']+|["“”׳']+$/g, "").trim();
      if (parts.length < 3 || !m || !ch || !quote) { bad++; return; }
      if (map[ch] === undefined) map[ch] = next++;
      items.push({ sn: +m[1], ch: ch, quote: quote, color: ACT_PALETTE[map[ch] % ACT_PALETTE.length] });
    });
    if (!items.length) { actsStat = "לא נמצאו שורות בפורמט: סצנה N | דמות | פעולה."; renderList(); return; }
    actsStat = "מסמן…"; $("actsstat").textContent = actsStat;
    W.actMark(items).then(function (res) {
      var counts = {}, miss = 0;
      items.forEach(function (it, k) { if (res[k]) counts[it.ch] = (counts[it.ch] || 0) + 1; else miss++; });
      var chars = Object.keys(map).filter(function (n) { return counts[n]; }).sort(function (a, b) { return map[a] - map[b]; })
        .map(function (n) { return { name: n, c: ACT_PALETTE[map[n] % ACT_PALETTE.length], n: counts[n] }; });
      actsData = { map: map, chars: chars, miss: miss };
      if (W.saveActs) W.saveActs(actsData);
      if (chars.length) actsSetupOpen = false;
      actsStat = "סומנו " + (items.length - miss) + " פעולות" + (miss ? ", " + miss + " לא נמצאו" : "") + (bad ? ", " + bad + " שורות לא מובנות" : "") + ".";
      renderList();
    }).catch(function (er) {
      actsStat = "הסימון נעצר: " + (er && er.message ? er.message : er) + ". נסה שוב, ואם זה חוזר שלח לי צילום.";
      renderList();
    });
  }
  // the whole material (synopsis helper note + script text, scene by scene) is copied with the request, so Claude reads it at once
  function loadBundle(tries) {
    smartBundle = { ready: false, msg: "אוסף את הסצנות…", text: "", scenes: 0, missing: 0 };
    if (view === "tools" || view === "compare") renderList();
    if (!W.compareBundle) { smartBundle.msg = "החלונית לא יכולה לקרוא את המסמך כאן."; return; }
    W.compareBundle("s2t").then(function (b) {
      if (!b.helpers && tries > 0) {
        smartBundle.msg = "מחכה להערות העזר מהסינופסיס…";
        if (view === "tools" || view === "compare") renderList();
        setTimeout(function () { if (smartPrompt === "s2t") loadBundle(tries - 1); }, 2000);
        return;
      }
      if (!b.helpers) { smartBundle.msg = "לא נמצאו הערות עזר מהסינופסיס. לחץ שוב על " + "\"סינופסיס ← תסריט\"" + "."; }
      else smartBundle = { ready: true, msg: "", text: b.text, scenes: b.scenes, missing: b.missing };
      if (view === "tools" || view === "compare") renderList();
    }).catch(function (er) { smartBundle.msg = "לא הצלחתי לאסוף: " + (er && er.message ? er.message : er); if (view === "tools" || view === "compare") renderList(); });
  }
  var SUGFMT = "פורמט ההצעה: תשובה (Reply) להערה עצמה, בלי שום טקסט נוסף. שורה ראשונה \"הצעה:\". אחריה אחד משני סוגים. (א) תיקון נקודתי, פעולה אחת או יותר לפי הסדר: להחלפה בתוך משפט, שורה \"במקום: \" עם קטע מדויק מהתסריט ושורה \"יבוא: \" עם הטקסט החדש. למחיקת מילים או משפט, שורה \"מחק: \" עם קטע מדויק. למחיקת פסקה שלמה, שורה \"מחק פסקה: \" עם קטע מדויק מהפסקה. להוספת פסקאות, שורה \"אחרי: \" עם קטע מדויק מהפסקה שאחריה הן נכנסות, ואחריה שורה לכל פסקה חדשה שמתחילה בשם הסגנון בסוגריים מרובעים, [תיאור] או [דמות] או [דיאלוג] או [הערת בימוי]; בלי \"אחרי:\" הן נכנסות אחרי הפסקה שההערה מעוגנת אליה. כל קטע מדויק: מילה במילה מהטקסט המקורי של התסריט, עד 100 תווים. (ב) שכתוב של כל הסצנה, כשהפער גדול או כשתיקון נקודתי ייצא טלאי: שורה \"החלף סצנה:\" ואחריה כל הסצנה החדשה, שורה לכל פסקה שמתחילה ב-[תיאור], [דמות], [דיאלוג] או [הערת בימוי], בלי הכותרת (היא נשארת). השכתוב שומר על מה שעובד בתסריט, על הקול של הדמויות ועל פרטים שסצנות אחרות תלויות בהם, ומשנה רק מה שצריך כדי שהסצנה תעשה את מה שהסינופסיס רוצה ממנה. הערה עם \"החלף סצנה\" חייבת להיות מעוגנת על כותרת הסצנה, ובגוף הסצנה אסור שיהיו הערות פתוחות אחרות. אם יש לך רעיון לתיקון, תמיד כתוב אותו כפעולות או כשכתוב, גם אם זו החלטה של הכותב: הוא יכול לדחות אותו. \"הצעה: אין\" רק כשאין לך שום הצעה, ובשורה הבאה הסבר קצר. אם התיקון סותר משהו בסצנה אחרת, הוסף שורה \"רצף: סצנה N – מה צריך לתקן שם | מקום: \" ואחריו קטע מדויק מהתסריט באותו מקום, עד 60 תווים. תיאור בזמן הווה, קצר וויזואלי; דיאלוג קצר, בקול של הדמויות. ";
  var PROMPTS = {
    s2t: "השוואה סינופסיס ← תסריט. בסוף ההודעה הזו מופיע כל החומר: לכל סצנה, הטקסט שלה בסינופסיס ואחריו הטקסט שלה בתסריט, פסקה בשורה עם הסגנון בסוגריים. עבוד מהחומר הזה. אל תקרא את המסמך כדי להשוות; את המסמך פותחים רק בשלב 2, כדי לכתוב הערות. שלב 1, בצ'אט בלבד, בלי לכתוב במסמך: א. רשימת אירועים לכל סצנה, מהראשונה עד האחרונה, בלי לדלג. כאן הצד הראשון הוא הסינופסיס והצד השני הוא התסריט: פרק את הטקסט של הצד הראשון לרשימה של כל האירועים, אחד אחרי השני: מי נכנס ואיך (בדלת, אחרי דפיקה, כבר בפנים), מה כל אחד מחזיק ומביא, מי עושה מה ולמי, איפה זה קורה (ספה, שטיח, מטבח, פתח), באיזה סדר, ומה כל דמות יודעת או מבינה באותו רגע. בדוק כל אירוע מול הצד השני וסמן: ✓ קיים, ≠ שונה, ✗ חסר. אחר כך הוסף שורות + לכל אירוע שקיים רק בצד השני. אין פרט קטן מדי: שינוי במי מגיע, איך, עם מה, איפה או באיזה סדר הוא תמיד שינוי, ומדווחים עליו גם אם המשמעות שלו לא ברורה מיד. הצג טבלה לכל סצנה: # | בסינופסיס | בתסריט | מה זה משנה. בשורות ✓ השאר את העמודה האחרונה ריקה. בכל שורה ≠, ✗ או + כתוב מה השינוי עושה לסיפור, לקומדיה, לבימוי, לקצב או לדמות (למשל: \"יעל מגיעה עם מנורה במקום קניות: הכפילות עם השקיות של חנה נעלמת, והכעס של יעל על אמה מאבד את הסיבה שלו\"). ב. התמונה הגדולה, אחרי כל הטבלאות, עד עשר שורות: הקשת של כל דמות ראשית בכל צד, ואיפה היא השתנתה או נשברה; מעקב אחרי חפצים וסימנים לאורך כל הסיפור (מי מחזיק אותם, איפה הם, מה קורה להם, למשל פתקים, משקפיים, עוגיות); מה הקהל יודע ומתי בכל צד; וסתירות בתוך התסריט עצמו (חפץ שנמצא בשני מקומות, דמות שיודעת משהו לפני שגילתה אותו). ג. עצור ושאל אותי מה לתקן ברשימה, ועל אילו שינויים לכתוב הערות. אל תמשיך לפני שעניתי. כל שאלה אליי היא שאלה אמריקאית: אם יש לך כלי שאלות עם אפשרויות לבחירה, השתמש בו; אחרת כתוב לכל שאלה אפשרויות ממוספרות (1, 2, 3...) שאפשר לענות עליהן במספר, ההמלצה ראשונה ומסומנת (מומלץ). למשל: על אילו שינויים לכתוב הערות? 1. על כל השינויים (מומלץ) 2. רק על ≠ ו-✗ 3. אכתוב לך מספרי שורות. שלב 2, רק אחרי שעניתי: לכל שינוי שאישרתי, הוסף במסמך הערת Word (Comment) חדשה שמתחילה ב\"השוואה:\", ומיד אחריה הצעה. עגן את ההערה על המשפט בתסריט שהשינוי נוגע בו; שינוי שחסר לגמרי, או סצנה שצריכה שכתוב, על כותרת הסצנה. בהערה: שורה ראשונה \"השוואה: \" ומה השתנה, ושורה שנייה \"מה זה משנה: \" כמו בטבלה. כמה שינויים באותה סצנה שתיקון נפרד שלהם ייצא טלאי: הערה אחת על הכותרת עם שכתוב של כל הסצנה. " + SUGFMT + "אל תשנה טקסט בתסריט, אל תמחק הערות ואל תענה בתוך הערות העזר. אם אתה עוצר באמצע שלב 2, כתוב באיזו סצנה עצרת, כדי שאגיד לך להמשיך. בסוף שלב 2 כתוב רק כמה הערות והצעות הוספת, ושאפשר לעבור עליהן בכרטיס בחלונית.",
    t2s: "השוואה תסריט ← סינופסיס. על כל כותרת סצנה בסינופסיס יש הערת עזר שמתחילה ב\"תסריט:\" ובה הטקסט של הסצנה מהתסריט. קרא את כל הסינופסיס ואת כל הערות העזר פעם אחת, מההתחלה עד הסוף, לפני שאתה כותב משהו. שלב 1, בצ'אט בלבד, בלי לכתוב במסמך: א. רשימת אירועים לכל סצנה, מהראשונה עד האחרונה, בלי לדלג. כאן הצד הראשון הוא התסריט (הערת העזר) והצד השני הוא הסינופסיס: פרק את הטקסט של הצד הראשון לרשימה של כל האירועים, אחד אחרי השני: מי נכנס ואיך (בדלת, אחרי דפיקה, כבר בפנים), מה כל אחד מחזיק ומביא, מי עושה מה ולמי, איפה זה קורה (ספה, שטיח, מטבח, פתח), באיזה סדר, ומה כל דמות יודעת או מבינה באותו רגע. בדוק כל אירוע מול הצד השני וסמן: ✓ קיים, ≠ שונה, ✗ חסר. אחר כך הוסף שורות + לכל אירוע שקיים רק בצד השני. אין פרט קטן מדי: שינוי במי מגיע, איך, עם מה, איפה או באיזה סדר הוא תמיד שינוי, ומדווחים עליו גם אם המשמעות שלו לא ברורה מיד. הצג טבלה לכל סצנה: # | בסינופסיס | בתסריט | מה זה משנה. בשורות ✓ השאר את העמודה האחרונה ריקה. בכל שורה ≠, ✗ או + כתוב מה השינוי עושה לסיפור, לקומדיה, לבימוי, לקצב או לדמות (למשל: \"יעל מגיעה עם מנורה במקום קניות: הכפילות עם השקיות של חנה נעלמת, והכעס של יעל על אמה מאבד את הסיבה שלו\"). ב. התמונה הגדולה, אחרי כל הטבלאות, עד עשר שורות: הקשת של כל דמות ראשית בכל צד, ואיפה היא השתנתה או נשברה; מעקב אחרי חפצים וסימנים לאורך כל הסיפור (מי מחזיק אותם, איפה הם, מה קורה להם, למשל פתקים, משקפיים, עוגיות); מה הקהל יודע ומתי בכל צד; וסתירות בתוך התסריט עצמו (חפץ שנמצא בשני מקומות, דמות שיודעת משהו לפני שגילתה אותו). ג. עצור ושאל אותי מה לתקן ברשימה, ועל אילו שינויים לכתוב הערות. אל תמשיך לפני שעניתי. כל שאלה אליי היא שאלה אמריקאית: אם יש לך כלי שאלות עם אפשרויות לבחירה, השתמש בו; אחרת כתוב לכל שאלה אפשרויות ממוספרות (1, 2, 3...) שאפשר לענות עליהן במספר, ההמלצה ראשונה ומסומנת (מומלץ). למשל: על אילו שינויים לכתוב הערות? 1. על כל השינויים (מומלץ) 2. רק על ≠ ו-✗ 3. אכתוב לך מספרי שורות. שלב 2, רק אחרי שעניתי: לכל שינוי שאישרתי, הוסף הערת Word (Comment) חדשה על המשפט בסינופסיס שהשינוי נוגע בו, או על כותרת הסצנה אם הוא חסר לגמרי. שורה ראשונה \"השוואה: \" ומה השתנה, שורה שנייה \"מה זה משנה: \", ושורה שלישית \"לסינופסיס: \" עם ניסוח מוצע למשפט או לפסקה המעודכנים. אל תשנה טקסט ואל תמחק הערות. בסוף כתוב רק כמה הערות הוספת.",
    instr: "ביצוע ההוראות שלי. בהערות ה-Word שמתחילות ב\"השוואה:\" ולא סומנו כטופלו, מצא את ההערות שהתשובה האחרונה שלהן מתחילה ב\"הוראה:\". זו הוראה שלי לתיקון. לכל הוראה: קרא את הסצנה של ההערה, וחפש במסמך את מילות המפתח של התיקון כדי לשמור על רצף בין הסצנות, והוסף להערה הצעה חדשה. אם ההוראה דורשת שינוי גם בסצנה אחרת, הוסף שם הערת Word חדשה שמתחילה ב\"השוואה: המשך – \" ותיאור קצר, ולה הצעה משלה. " + SUGFMT + "אם אתה מוסיף הערה בסצנה אחרת, עגן אותה על אותו קטע. אל תשנה טקסט בתסריט, אל תסמן הערות כטופלו ואל תמחק הערות. בסוף כתוב בצ'אט רק כמה הצעות הוספת.",
    prep: "הכנת הצעות לכרטיס התיקונים. עבור פעם אחת על כל הערות ה-Word שמתחילות ב\"השוואה:\" ולא סומנו כטופלו, ואין להן עדיין תשובה שמתחילה ב\"הצעה:\". בתחילת העבודה קרא פעם אחת את כל התסריט, כדי לשמור על רצף בין הסצנות. לכל הערה הוסף הצעה. " + SUGFMT + "אם אתה מוסיף הערה בסצנה אחרת, עגן אותה על אותו קטע. אל תשנה טקסט בתסריט, אל תסמן הערות כטופלו ואל תמחק הערות. בסוף כתוב בצ'אט רק כמה הצעות הוספת.",
    walk: "מעבר על ההשוואות. עבור איתי על הערות ה-Word שמתחילות ב\"השוואה:\" ועוד לא סומנו כטופלו, אחת אחת, לפי הסדר שלהן בתסריט מההתחלה לסוף (לא לפי הסדר שבו נכתבו). הערה אחת בכל פעם. לכל הערה: 1. בחר במסמך את הטקסט שההערה מעוגנת אליו, כדי שאקפוץ אליו, וסמן אותו במרקר צהוב. 2. קרא רק את הסצנה של ההערה, לא את כל המסמך, וכתוב \"הערה N מתוך M\", את כותרת הסצנה ואת תוכן ההערה. 3. הצע ניסוח קצר לתוספת או לשינוי בתסריט, בפורמט הקרן ובסגנונות של התבנית, ואמור איפה בדיוק הוא נכנס. לפני ההצעה חפש במסמך (חיפוש, לא קריאה מלאה) את מילות המפתח שלה: חפצים, דמויות, מקומות. אם יש סתירה עם סצנה אחרת, כתוב אותה והצע גם שם תיקון. 4. שאל אותי: להכניס כמו שהצעת, לשנות (ואני אגיד מה), לדלג, או לסמן טופל בלי שינוי. אל תשנה טקסט לפני שעניתי. 5. אחרי שהכנסת שינוי, בחר את הטקסט החדש כדי שאקפוץ אליו וסמן אותו במרקר ירוק. לפני שעוברים להערה הבאה, תמיד הורד את המרקר הצהוב ואת הירוק. 6. אחרי שינוי, או כשאמרתי טופל, סמן את ההערה כטופלה (Resolved). אם אי אפשר, הוסף להערה תשובה (Reply) שמתחילה במילה \"טופל\". בדילוג אל תסמן. אל תמחק הערות ואל תשנה טקסט אחר. אם מוצגים סימוני שינויים מול דראפט (מרקר צהוב או טקסט אפור מחוק), בקש ממני קודם ללחוץ \"הסתר\" בלשונית שינויים."
  };
  var delCmpPending = false, delCmpT = 0;
  function isCmp(n) { return /^השוואה:/.test(n.text || ""); }
  function copyFrom(taId, msgId) {
    var ta = $(taId);
    var done = function () { $(msgId).textContent = "הועתק. עכשיו הדבק ב-Claude (Cmd+V)"; };
    var full = withSkill(ta.value);
    ta.focus(); ta.select();
    try { if (navigator.clipboard && navigator.clipboard.writeText) { navigator.clipboard.writeText(full).then(done, function () { fallbackCopy(full); done(); }); return; } } catch (er) {}
    try { fallbackCopy(full); done(); } catch (er2) { $(msgId).textContent = "סמן את הטקסט והעתק ידנית (Cmd+C)"; }
  }

  var STYLES_OK = ["תיאור", "דמות", "דיאלוג", "הערת בימוי", "כותרת סצנה"];
  function sugRaw(n) {
    if (waiting(n)) return "";
    var r = (n.replies || []).filter(function (x) { return /^הצעה:/.test(x); });
    return r.length ? r[r.length - 1] : "";
  }
  // the last of הצעה/הוראה replies decides: an instruction newer than any suggestion waits for Claude
  function lastInstr(n) {
    var rs = (n.replies || []).filter(function (x) { return /^(הצעה|הוראה):/.test(x); });
    var l = rs[rs.length - 1] || "";
    return /^הוראה:/.test(l) ? l.replace(/^הוראה:\s*/, "") : "";
  }
  function waiting(n) { return !!lastInstr(n); }
  // suggestion = ordered operations:
  //   במקום: X / יבוא: Y  -> replace text      מחק: X -> delete text      מחק פסקה: X -> delete the paragraph
  //   אחרי: X + [סגנון] lines -> new paragraphs after that paragraph (no אחרי: = after the noted paragraph)
  function parseSug(raw) {
    if (!raw) return null;
    var ls = raw.replace(/[\r\u000b\u2028]/g, "\n")
      .replace(/\s*(\[(?:תיאור|דמות|דיאלוג|הערת בימוי|כותרת סצנה)\]|החלף סצנה:|במקום:|יבוא:|רצף:|אחרי:|מחק שורה:|מחק פסקה:|מחק:)/g, "\n$1")
      .split("\n").map(function (l) { return l.trim(); }).filter(Boolean);
    var head = (ls.shift() || "").replace(/^הצעה:\s*/, "");
    var sg = { ops: [], warn: [], info: [] }, add = null, rp = null;
    ls.forEach(function (l) {
      var m = l.match(/^\[([^\]]+)\]\s*(.*)$/);
      if (/^החלף סצנה:/.test(l)) { add = { op: "scene", lines: [] }; sg.ops.push(add); rp = null; var rest = l.replace(/^החלף סצנה:\s*/, ""); if (rest) sg.info.push(rest); }
      else if (m && STYLES_OK.indexOf(m[1].trim()) >= 0) {
        if (!add) { add = { op: "add", after: "", lines: [] }; sg.ops.push(add); }
        add.lines.push({ style: m[1].trim(), text: m[2] });
      } else if (/^אחרי:/.test(l)) { add = { op: "add", after: l.replace(/^אחרי:\s*/, ""), lines: [] }; sg.ops.push(add); }
      else if (/^במקום:/.test(l)) { rp = { op: "replace", old: l.replace(/^במקום:\s*/, ""), neu: "" }; sg.ops.push(rp); add = null; }
      else if (/^יבוא:/.test(l)) { if (rp) rp.neu = l.replace(/^יבוא:\s*/, ""); add = null; }
      else if (/^מחק שורה:/.test(l)) { sg.ops.push({ op: "delline", old: l.replace(/^מחק שורה:\s*/, "") }); add = null; }
      else if (/^מחק פסקה:/.test(l)) { sg.ops.push({ op: "delpara", old: l.replace(/^מחק פסקה:\s*/, "") }); add = null; }
      else if (/^מחק:/.test(l)) { sg.ops.push({ op: "delete", old: l.replace(/^מחק:\s*/, "") }); add = null; }
      else if (/^רצף:/.test(l)) {
        var wt = l.replace(/^רצף:\s*/, ""), wq = "", mm = wt.match(/\|\s*מקום:\s*(.+)$/);
        if (mm) { wq = mm[1].trim(); wt = wt.slice(0, mm.index).trim(); }
        var sn = (wt.match(/סצנה\s*(\d+)/) || [])[1];
        sg.warn.push({ text: wt, quote: wq, scene: sn ? +sn : 0 });
      }
      else sg.info.push(l);
    });
    sg.ops = sg.ops.filter(function (o) { return o.op === "add" || o.op === "scene" ? o.lines.length : o.op === "replace" ? o.old && o.neu : !!o.old; });
    // a scene rewrite replaces the whole scene, so it is the only operation
    var sc = sg.ops.filter(function (o) { return o.op === "scene"; })[0];
    if (sc) sg.ops = [sc];
    sg.scene = !!sc;
    sg.ok = sg.ops.length > 0;
    sg.kind = sg.ok ? "ops" : (/אין/.test(head) || !sg.ok ? "none" : "ops");
    return sg;
  }
  var cardEdit = false, cardMsg = "", hlId = "", cardMode = false, instrOpen = false;
  var sceneBefore = null;   // {id, paras} or {id, err}: the current text of the scene, shown above a scene rewrite
  var doneNote = null;   // {id, text, where, snap, undo}: the note just inserted, waiting for "טופל" or "צריך תיקון"
  function markOff() {
    var g = W.clearCardMarks ? W.clearCardMarks().catch(function () {}) : Promise.resolve();
    if (!hlId || !W.markNote) return g;
    var id = hlId; hlId = "";
    return g.then(function () { return W.markNote(id, false).catch(function () {}); });
  }
  function selectNote(id, isCompare) {
    cardEdit = false; cardMsg = ""; instrOpen = false; roundDone = false; doneNote = null;
    return markOff().then(function () {
      noteSel = id;
      renderList();
      var se = document.querySelector('.noteitem.sel');
      if (se && se.scrollIntoView) se.scrollIntoView({ block: "nearest" });
      if (isCompare && W.markNote) { hlId = id; return W.markNote(id, true); }
      return W.gotoNote(id);
    }).catch(showErr);
  }
  function openCmp() { return (notes || []).filter(function (n) { return isCmp(n) && !n.resolved; }); }
  var roundDone = false;
  function endRound() { roundDone = true; cardEdit = false; instrOpen = false; markOff(); noteSel = ""; renderList(); }
  function stepCmp(dir) {
    var co = openCmp();
    if (!co.length) { markOff(); noteSel = ""; renderList(); return; }
    var ix = co.map(function (n) { return n.id; }).indexOf(noteSel);
    if (dir > 0) { if (ix === co.length - 1) { endRound(); return; } ix = ix < 0 ? 0 : ix + 1; }
    else ix = ix < 0 ? co.length - 1 : (ix - 1 + co.length) % co.length;
    selectNote(co[ix].id, true);
  }
  // after a note was handled: go to the next open note that came after it in the order before the change
  function snapOrder() { return { ids: openCmp().map(function (n) { return n.id; }), cur: noteSel }; }
  // a note that is no longer in the document (deleted by hand, by "מחק את כל הערות ההשוואה", or rewritten by Claude):
  // the list is refreshed and the card moves on, instead of a stuck "not saved" message
  function noteFail(er, snap) {
    var m = er && er.message ? er.message : String(er);
    if (/לא נמצאה במסמך/.test(m)) {
      cardMsg = "ההערה הזו כבר לא במסמך (כנראה נמחקה), אז עברתי לבאה.";
      return refreshNotes().then(function () { advanceAfter(snap); renderList(); });
    }
    cardMsg = "לא נשמר: " + m; renderList();
  }
  function advanceAfter(snap) {
    var open = openCmp().map(function (n) { return n.id; });
    var k = snap.ids.indexOf(snap.cur);
    for (var i = k + 1; i < snap.ids.length; i++) if (open.indexOf(snap.ids[i]) >= 0) { selectNote(snap.ids[i], true); return; }
    if (!open.length) { markOff(); noteSel = ""; renderList(); return; }
    endRound();
  }
  function sugHtml(sg) {
    if (!sg) return "";
    var h = sg.ops.map(function (o) {
      if (o.op === "scene") {
        var before = sceneBefore && sceneBefore.id === noteSel ? sceneBefore : null;
        return '<div class="sugi"><b>שכתוב של כל הסצנה</b> (הכותרת נשארת). "הכנס" מחליף את הסצנה, ו"צריך תיקון" מחזיר אותה.</div>' +
          '<div class="chgrow"><button class="linkbtn" id="scenebefore">' + (before ? "הסתר את הסצנה הנוכחית" : "הצג את הסצנה הנוכחית (לפני)") + '</button></div>' +
          (before ? '<div class="scnbefore"><div class="sughead">לפני</div>' + (before.err ? '<div class="sugi">' + esc(before.err) + '</div>' :
            before.paras.map(function (l) { return '<div class="sugl"><span class="sugt">' + esc(l.style) + '</span><s>' + esc(l.text) + '</s></div>'; }).join("")) + '</div><div class="sughead">אחרי</div>' : '') +
          o.lines.map(function (l) { return '<div class="sugl"><span class="sugt">' + esc(l.style) + '</span>' + esc(l.text) + '</div>'; }).join("");
      }
      if (o.op === "replace") return '<div class="sugl findable" data-find="' + esc(o.old) + '"><span class="sugt">במקום</span><s>' + esc(o.old) + '</s></div><div class="sugl"><span class="sugt">יבוא</span>' + esc(o.neu) + '</div>';
      if (o.op === "delete") return '<div class="sugl findable" data-find="' + esc(o.old) + '"><span class="sugt">מחק</span><s>' + esc(o.old) + '</s></div>';
      if (o.op === "delpara") return '<div class="sugl findable" data-find="' + esc(o.old) + '"><span class="sugt">מחק פסקה</span><s>' + esc(o.old) + '</s></div>';
      if (o.op === "delline") return '<div class="sugl findable" data-find="' + esc(o.old) + '"><span class="sugt">מחק שורה</span><s>' + esc(o.old) + '</s></div>';
      return (o.after ? '<div class="sugi findable" data-find="' + esc(o.after) + '">אחרי: ' + esc(o.after) + '</div>' : '<div class="sugi">אחרי הפסקה המסומנת</div>') +
        o.lines.map(function (l) { return '<div class="sugl"><span class="sugt">' + esc(l.style) + '</span>' + esc(l.text) + '</div>'; }).join("");
    }).join('<div class="sugsep"></div>');
    h += sg.info.map(function (l) { return '<div class="sugi">' + esc(l) + '</div>'; }).join("");
    h += sg.warn.map(function (w) {
      var can = w.quote || w.scene;
      return '<div class="sugw' + (can ? ' warnjump' : '') + '" data-quote="' + esc(w.quote) + '" data-scene="' + (w.scene || "") + '">⚠ רצף: ' + esc(w.text) + (can ? ' <span class="linkbtn">← קפוץ</span>' : '') + '</div>';
    }).join("");
    return h;
  }

  // ---------- notes: Word comments, with the sync notes first-class
  var notes = null;        // [{id, text, resolved, where, style}]
  var noteSel = "";
  var showDone = false;
  var walkOpen = false;
  var cmtShow = false;
  var notesFolded = lsGet("notesFold", "") === "1";   // the macro hides comments every time the script opens
  var synNoteCount = 0;
  function isSynNote(t) { t = (t || "").trim(); return /^סינופסיס \d+:/.test(t) || /^תסריט:/.test(t); }
  function openNotes() { return notes ? notes.filter(function (n) { return !n.resolved; }).length : 0; }
  function noteKind(t) {
    if (/^השוואה:/.test(t)) return { k: "cmp", l: "השוואה" };
    if (/^לפי סינופסיס|^לפי התסריט/.test(t)) return { k: "loc", l: "לוקיישן השתנה" };
    if (/^סצנה חדשה מ|חסרה בסינופסיס/.test(t)) return { k: "new", l: "סצנה חדשה" };
    if (/^הסצנה הזו לא קיימת/.test(t)) return { k: "gone", l: "לא בסינופסיס" };
    return { k: "other", l: "הערה" };
  }
  function refreshNotes() {
    if (!W.listNotes) return Promise.resolve();
    return W.listNotes().then(function (n) {
      if (n === null) { notes = []; return; }
      synNoteCount = n.filter(function (x) { return isSynNote(x.text); }).length;
      n = n.filter(function (x) { return !isSynNote(x.text); });
      // Claude marks a note handled by replying "טופל" when it can't resolve it itself
      n.forEach(function (x) {
        if (!x.resolved && (x.replies || []).some(function (r) { return /^✓?\s*טופל/.test(r); })) {
          x.resolved = true; W.resolveNote(x.id, true).catch(function () {});
        }
      });
      var changed = JSON.stringify(n) !== JSON.stringify(notes);
      notes = n;
      if (changed) { renderBar(); if ((view === "notes" || view === "compare") && !cardEdit && !instrOpen) renderList(); }
    }).catch(function () {});
  }
  function promptBox() {
    if (!walkOpen) return "";
    return '<div class="promptbox"><textarea id="walktext" readonly rows="5">' + esc(PROMPTS[walkOpen]) + '</textarea>' +
      '<button class="lb on" id="walkcopy">העתק</button> <span class="chgstat" id="walkcopied"></span>' +
      '<div class="toolnote">' + (walkOpen === "instr" ? 'מדביקים ל-Claude ב-Word. הוא הופך כל הוראה להצעה חדשה, ואז עוברים שוב בכרטיס ולוחצים "הכנס".' : walkOpen === "prep" ? 'מדביקים ל-Claude ב-Word. הוא מוסיף לכל הערה תשובה עם הצעה, ואז עוברים כאן בכרטיס.' : 'מדביקים ל-Claude ב-Word. הוא מציג הערה אחת, מציע ושואל לפני כל שינוי.') + '</div>' +
      '<div class="toolnote">לחיסכון: לפני שמדביקים, בחר Sonnet בתפריט המודל של Claude.</div></div>';
  }
  function renderCard(list, cmpOpen) {
    var pos = cmpOpen.map(function (n) { return n.id; }).indexOf(noteSel);
    if (pos < 0) pos = 0;
    var cur = cmpOpen[pos];
    var raw = sugRaw(cur), sg = parseSug(raw);
    var pct = Math.round(100 * pos / cmpOpen.length);
    var html = '<div class="card">' +
      '<div class="cardtop"><button class="lb" id="cardlist">☰ רשימה</button>' +
      '<span class="cardpos">השוואה ' + (pos + 1) + ' מתוך ' + cmpOpen.length + '</span>' +
      '<span class="cardnav"><button class="lb" id="cmpprev" title="הקודמת">→</button><button class="lb" id="cmpnext" title="הבאה">←</button></span></div>' +
      '<div class="cardbar"><span style="width:' + pct + '%"></span></div>' +
      '<div class="cardwhere">' + esc(cur.where || "") + '</div>' +
      '<div class="cardwhat">' + esc(cur.text.replace(/^השוואה:\s*/, "")) + '</div>';
    if (waiting(cur)) {
      html += '<div class="sugbox waitbox"><div class="sughead">מחכה ל-Claude</div><div class="sugl">' + esc(lastInstr(cur)) + '</div>' +
        '<div class="sugi">שולחים מלשונית ההערות: "שלח הוראות ל-Claude"</div></div>';
    } else if (raw) {
      html += '<div class="sugbox"><div class="sughead">' + (sg.kind === "none" ? "Claude: צריך החלטה שלך" : "ההצעה של Claude") +
        (cardEdit ? '' : ' <button class="linkbtn" id="cardedit">ערוך</button>') + '</div>' +
        (cardEdit ? '<textarea id="cardtext" rows="6">' + esc(raw) + '</textarea><div class="toolnote">שורה לכל פעולה: במקום: + יבוא: · מחק: · מחק פסקה: · אחרי: ואחריו שורות [תיאור] / [דמות] / [דיאלוג] · או החלף סצנה: ואחריו כל הסצנה</div>' +
          '<div class="editbtns"><button class="lb on" id="cardsave">שמור עריכה</button> <button class="lb" id="cardcancel">בטל עריכה</button></div>' : sugHtml(sg)) + '</div>';
    } else {
      html += '<div class="sugbox empty2">אין עדיין הצעה להערה הזו.<br><button class="linkbtn" id="prepshow">הכן הצעות עם Claude</button></div>';
    }
    if (instrOpen) {
      html += '<div class="instrbox"><div class="sughead">הוראה ל-Claude</div>' +
        '<textarea id="instrtext" rows="4" placeholder="למשל: אור כן רואה את החיבוק, אבל רק בסוף הסצנה. תעדכן בהתאם גם את סצנה 10."></textarea>' +
        '<div class="chgrow"><button class="lb on" id="instrsave">שמור והמשך</button><button class="linkbtn" id="instrcancel">בטל</button></div></div>';
    }
    if (cardMsg) html += '<div class="toolnote cardmsg">' + esc(cardMsg) + '</div>';
    var canIns = raw && (sg.ok || cardEdit);
    if (raw && !sg.ok && !cardEdit && !instrOpen) {
      html += '<div class="decide"><button class="lb on" id="dosug">כמו בסינופסיס</button><button class="lb" id="keepscr">כמו בתסריט</button></div>';
    }
    html += '<div class="cardact">' +
      '<button class="bigbtn on" id="cardins"' + (canIns ? '' : ' disabled') + '>' + (cardEdit ? "הכנס ערוך" : "הכנס") + '</button>' +
      '<button class="bigbtn" id="cardskip">דלג</button>' +
      '<button class="bigbtn" id="cardok">✓ טופל</button></div>' +
      (instrOpen ? '' : '<button class="bigbtn instrbtn" id="instropen">✎ הוראה ל-Claude</button>') +
      (function () { var miss = cmpOpen.filter(function (n) { return !sugRaw(n); }).length;
        return '<div class="cardfoot">' + (miss ? '<button class="linkbtn" id="prepshow">הכן הצעות ל-' + miss + ' הערות שחסרות</button> · ' : '') + '<button class="linkbtn" id="walkshow">מעבר בצ\'אט</button></div>'; })() +
      promptBox() + '</div>';
    var sy = list.scrollTop;
    list.innerHTML = html;
    list.scrollTop = sy;
  }
  function renderNotes(list) {
    if (!notes) { list.innerHTML = '<div class="empty">טוען הערות…</div>'; return; }
    var cmpOpen = notes.filter(function (n) { return isCmp(n) && !n.resolved; });
    var nCmpAll = notes.filter(isCmp).length;
    if (cardMode && doneNote) {
      list.innerHTML = '<div class="card"><div class="cardtop"><button class="lb" id="cardlist">☰ רשימה</button><span class="cardpos">✓ הוכנס</span></div>' +
        '<div class="cardwhere">' + esc(doneNote.where || "") + '</div>' +
        '<div class="cardwhat">' + esc(doneNote.text.replace(/^השוואה:\s*/, "")) + '</div>' +
        '<div class="sugbox donebox">השינוי מסומן בירוק במסמך. בדוק אותו: אם הוא טוב, "טופל". אם לא, "צריך תיקון" מחזיר את הטקסט למה שהיה ופותח הוראה ל-Claude.</div>' +
        (cardMsg ? '<div class="toolnote cardmsg">' + esc(cardMsg) + '</div>' : '') +
        '<div class="cardact" style="grid-template-columns:1fr 1fr"><button class="bigbtn on" id="doneok">✓ טופל</button><button class="bigbtn" id="donefix">צריך תיקון</button></div></div>';
      return;
    }
    if (cardMode && cmpOpen.length && roundDone) {
      list.innerHTML = '<div class="card"><div class="cardtop"><button class="lb" id="cardlist">☰ רשימה</button><span class="cardpos">סיימת סיבוב</span></div>' +
        '<div class="cardbar"><span style="width:100%"></span></div>' +
        '<div class="sugbox empty2">נשארו ' + cmpOpen.length + ' השוואות פתוחות (דילגת עליהן או שהן מחכות ל-Claude).</div>' +
        '<button class="bigbtn on" id="cardrestart">התחל שוב מהראשונה שפתוחה</button></div>';
      return;
    }
    if (cardMode && cmpOpen.length) { renderCard(list, cmpOpen); return; }
    if (!cmpOpen.length) cardMode = false;
    var shown = notes.filter(function (n) { return showDone || !n.resolved; });
    var html = '<div class="chgctl"><div class="chgrow"><span class="chgstat">' +
      (openNotes() ? openNotes() + " הערות פתוחות" : "אין הערות פתוחות") + '</span><span class="sp"></span>' +
      '<label><input type="checkbox" id="notedone"' + (showDone ? " checked" : "") + '> הצג גם שטופלו</label></div>' +
      '<div class="chgrow"><button class="lb" id="cmtview">' + (cmtShow ? "הסתר הערות במסמך" : "הצג הערות גם במסמך") + '</button></div>' +
      (nCmpAll && W.deleteCompareNotes ? '<div class="chgrow"><button class="lb del' + (delCmpPending ? ' on' : '') + '" id="delcmp">' +
        (delCmpPending ? 'למחוק ' + nCmpAll + ' הערות השוואה? לחץ שוב לאישור' : '🗑 מחק את כל הערות ההשוואה (' + nCmpAll + ')') + '</button>' +
        (delCmpPending ? ' <button class="linkbtn" id="delcmpno">ביטול</button>' : '') + '</div>' : '') +
      (synNoteCount ? '<div class="chgrow"><span class="chgstat">' + synNoteCount + ' הערות עזר מוסתרות (להסרה: השוואות ← סינופסיס ← סיום השוואה)</span></div>' : '') + '</div>';
    if (cmpOpen.length) {
      var withSug = cmpOpen.filter(function (n) { return !!sugRaw(n); }).length;
      var nWait = cmpOpen.filter(waiting).length;
      var nSyn = notes.filter(function (n) { return (n.replies || []).some(function (r) { return /לעדכן את הסינופסיס:/.test(r); }); }).length;
      if (nSyn) html += '<div class="chgrow"><span class="chgstat">' + nSyn + ' נקודות סומנו "כמו בתסריט" ומחכות לעדכון בסינופסיס</span></div>';
      if (nWait) html += '<div class="startbox waitbox"><span class="chgstat">' + nWait + (nWait === 1 ? ' הוראה מחכה' : ' הוראות מחכות') + ' ל-Claude</span>' +
        '<button class="bigbtn on" id="instrsend">שלח הוראות ל-Claude</button>' + (walkOpen === "instr" ? promptBox() : '') + '</div>';
      html += '<div class="startbox"><button class="bigbtn on" id="cardstart">▶ עבור על ההשוואות</button>' +
        '<span class="chgstat">' + cmpOpen.length + ' פתוחות' + (withSug ? ', ' + withSug + ' עם הצעה מוכנה' : ', עוד בלי הצעות') + '</span>' +
        '<div class="cardfoot">' + (withSug < cmpOpen.length ? '<button class="linkbtn" id="prepshow">הכן הצעות ל-' + (cmpOpen.length - withSug) + ' הערות שחסרות</button> · ' : '') + '<button class="linkbtn" id="walkshow">מעבר בצ\'אט</button></div>' +
        (walkOpen !== "instr" ? promptBox() : '') + '</div>';
    }
    if (!shown.length) {
      html += '<div class="empty">' + (notes.length ? "כל ההערות טופלו." : "אין הערות במסמך.") +
        '<br>הערות נוספות כשמעדכנים את התסריט מהסינופסיס (כלים).</div>';
    } else {
      html += '<div class="chglist">' + shown.map(function (n, k) {
        var kd = noteKind(n.text);
        var body = n.text.split("\n")[0].replace(/\r/g, " ");
        return '<div class="noteitem' + (noteSel === n.id ? " sel" : "") + (n.resolved ? " done" : "") + '" data-id="' + esc(n.id) + '">' +
          '<button class="notego" data-id="' + esc(n.id) + '"><span class="nk nk-' + kd.k + '">' + kd.l + '</span>' +
          '<span class="nw">' + esc(n.where || "(שורה ריקה)") + '</span>' +
          '<span class="nt">' + esc(body.slice(0, 140)) + '</span></button>' +
          '<button class="lb noteok" data-id="' + esc(n.id) + '" title="' + (n.resolved ? "פתח מחדש" : "סמן כטופל") + '">' + (n.resolved ? "↺" : "✓ טופל") + '</button></div>';
      }).join("") + '</div>';
    }
    var foldHead = '<div class="chgrow"><button class="linkbtn" id="notesfold">' + (notesFolded ? "▸ הצג את כל ההערות" : "▾ מזער את כל ההערות") + '</button></div>';
    html = notesFolded ? foldHead : foldHead + html;
    var y = window.scrollY, sy = list.scrollTop;
    list.innerHTML = html;
    window.scrollTo(0, y); list.scrollTop = sy;
  }
  // ---------- filters for the personal and feedback lists (colour, character, part of the structure)
  var flt = { c: "", ch: "", st: "", cat: "" }, charNames = null, colOpen = false;
  function fltColorOf(t, isFb) {
    return stageColorOf(t);
  }
  function fltStageOf(t) {
    var sc = t.sn ? scenes[t.sn - 1] : (t.scene ? scenes.filter(function (x) { return x.h === t.scene; })[0] : null);
    return sc ? stNorm(sc.st) : "";
  }
  function fltOk(t, isFb) {
    if (flt.c) { var cc = fltColorOf(t, isFb) || "none"; if (cc !== flt.c) return false; }
    if (flt.cat && isFb && fbCatName(t) !== flt.cat) return false;
    if (isFb && flt.src && t.src !== flt.src) return false;
    if (flt.ch) { var chOk = t.ch ? t.ch.split(",").map(function (x) { return x.trim(); }).indexOf(flt.ch) >= 0 : (t.text || "").indexOf(flt.ch) >= 0; if (!chOk) return false; }
    if (flt.st) { var ss = t.pt ? stNorm(t.pt) : (fltStageOf(t) || "לא שויך"); if (ss !== flt.st) return false; }
    return true;
  }
  function loadCharNames() {
    if (charNames !== null || !W.paragraphs) return;
    charNames = [];
    W.paragraphs().then(function (ps) {
      var seen = {};
      ps.forEach(function (p) {
        if (p.style !== "דמות") return;
        var n = (p.text || "").replace(/\(.*\)/g, "").trim();
        if (n && !seen[n]) { seen[n] = true; charNames.push(n); }
      });
      renderList();
    }).catch(function () {});
  }
  function fbCharOpts(cur) {
    var names = (charNames || []).slice();
    if (cur && names.indexOf(cur) < 0) names.push(cur);
    return names.map(function (n) { return '<option value="' + esc(n) + '"' + (cur === n ? " selected" : "") + '>' + esc(n) + '</option>'; }).join("");
  }
  var partsOpen = false;
  function legendHtml() {
    return '<div class="fblegend"><span class="lbl">מקרא:</span> ' +
      STAGES.map(function (x) {
        var c = STAGE_COLORS[x];
        return '<button class="fbleg' + (flt.c === c ? " on" : "") + '" data-c="' + c + '"><i style="background:' + c + '"></i>' + x + '</button>';
      }).join("") + '</div>';
  }
  function fltBar(isFb) {
    loadCharNames();
    var cOpts = [["", "כל הצבעים"], ["#ef4444", "לשנות"], ["#22c55e", "להוסיף"], ["#f59e0b", "להסיר"], ["#3b82f6", "לבדוק"], ["#a855f7", "כללי"]];
    var stOpts = [""].concat(STAGES, ["לא שויך"]);
    return '<div class="fltbar">' +
      '<select id="fltch"><option value="">כל הדמויות</option>' + (charNames || []).map(function (n) { return '<option value="' + esc(n) + '"' + (flt.ch === n ? " selected" : "") + '>' + esc(n) + '</option>'; }).join("") + '</select>' +
      (isFb ? fbSrcSelect() : '') +
      '</div>' + miniLegend();
  }
  function miniLegend() {
    return '<div class="minileg">' + STAGES.concat(["לא שויך"]).map(function (x) {
      var c = STAGE_COLORS[x] || "transparent";
      return '<button class="mlg' + (flt.st === x ? " on" : "") + (flt.st && flt.st !== x ? " dim" : "") + '" data-s="' + esc(x) + '" title="הצג רק ' + esc(x === "לא שויך" ? "כללי" : x) + '"><i style="background:' + c + (x === "לא שויך" ? ";border:1px solid #94a3b8" : "") + '"></i>' + esc(x === "לא שויך" ? "כללי" : x) + '</button>';
    }).join("") + '</div>';
  }
  document.addEventListener("click", function (e) {
    var b = e.target.closest && e.target.closest(".mlg");
    if (!b) return;
    e.stopPropagation();
    flt.st = flt.st === b.dataset.s ? "" : b.dataset.s;
    renderList();
  }, true);

  // ---------- תשובות: answers from Claude kept in the document, to come back to later
  var ansItems = null, ansOpen = -1, ansTitle = "", ansBody = "";
  function saveAnswers() { W.saveAnswers(ansItems); }
  function renderAnswers(list) {
    if (!ansItems) ansItems = W.loadAnswers() || [];
    var html = '<div class="ansadd"><input id="ansTitle" type="text" placeholder="כותרת קצרה" value="' + esc(ansTitle) + '">' +
      '<textarea id="ansBody" rows="4" placeholder="הדבק כאן את התשובה של Claude">' + esc(ansBody) + '</textarea>' +
      '<button class="lb on" id="ansAdd">שמור תשובה</button></div>';
    html += '<div class="chglist">' + ansItems.map(function (a, k) {
      return '<div class="todoitem ansrow" data-i="' + k + '">' +
        '<div class="todobody"><div class="todotext ansopen" data-i="' + k + '">' + esc(a.title || "(בלי כותרת)") + '</div>' +
        (ansOpen === k ? '<div class="ansbody">' + esc(a.body || "") + '</div>' : '') + '</div>' +
        '<div class="todoacts"><button class="linkbtn ansdel" data-i="' + k + '">מחק</button></div></div>';
    }).join("") + '</div>';
    if (!ansItems.length) html += '<div class="empty">עוד אין תשובות שמורות.</div>';
    list.innerHTML = html;
  }
  // ---------- משוב: a list from a conversation with the lecturer (own tab, own storage)
  var fbItems = null, fbPaste = "", fbPick = -1, fbEdit = -1, todoPick = -1, fbMeta = -1, todoMeta = -1;
  // colour per category Claude writes in brackets: set from the start, the user can still change it per item
  var FB_CAT_COLORS = { "לשנות": "#ef4444", "להוסיף": "#22c55e", "להסיר": "#f59e0b", "לבדוק": "#3b82f6", "כללי": "#a855f7" };
  var STAGE_COLORS = { "מחולל": "#ef4444", "אקפוזיציה": "#f59e0b", "מפנה 1": "#22c55e", "מפנה 2": "#3b82f6", "שיא": "#a855f7", "התרה": "#64748b" };
  function stageColorOf(t) {
    var st = stNorm(t.pt) || fltStageOf(t);
    return STAGE_COLORS[st] || "";
  }
  function fbCatName(t) {
    if (t.cat) return t.cat;
    var m = (t.text || "").match(/\[([^\]]+)\]/);
    return m ? m[1].trim() : "";
  }
  function fbCatColor(t) {
    var n = fbCatName(t);
    return FB_CAT_COLORS[n] ? FB_CAT_COLORS[n] : "";
  }
  // one-time cleanup (8.12.2026): remove the items imported from "משובי לקטורים"; the removed items are kept in settings
  var FB_DEL_KEYS = ["סצנה –: להגדיר במשפט אחד מה אור רוצה, מה", "סצנה –: לבנות סיבה דרמטית ברורה שמניעה א", "סצנה –: להעמיק את יעל: מה היא רוצה, מה מ", "סצנה –: לשמור על המתח בין עולם הפנטזיה ש", "סצנה –: לעבור על כל חפץ ופעולה (קופסת הע", "סצנה –: לשמור על שפת האור והחושך ועל המע", "סצנה –: לוודא שהסינופסיס תואם למה שקורה ", "לחזק את הקשר בין הדמעה בניתוח לבין האבל ", "לענות על \"למה עכשיו\": לקשור את המעבר לדי", "לא נראה שזו הפגישה הראשונה של אור וחנה, ", "לחדד את החיבוק של חנה ויעל ואת הפתק בכתב", "אור מוציא חפצים מהארגזים, מעשן ונרדם. מה", "הריב על העישון: האם הוא מבסס את המתח בין", "להפוך את \"הנדסת החלומות\" לפעולה קונקרטית", "מה עומד מאחורי הבקשה של יעל \"כשאני אחזור", "לבסס על מה נוצר המתח בין יעל לאור ולכתוב", "בניית המקדש וסידור החפצים: מה הם משרתים ", "\"אני חייב לחזור אליה\" מפורש מדי. לתת לפע", "משפטים הצהרתיים נוספים בעימות (\"זה בית, ", "לחדד את הבחירה בין השיבה אל העבר לבין הח", "לתת ליעל לחוות את המרחק ביניהם כשותפה מל", "לוודא שהשיא נשען על פעולה ועל דימוי בלי ", "לוודא שההתרה סוגרת גם את הקשת של יעל ולא"];
  function fbCleanupOnce() {
    try {
      var st = Office.context.document.settings;
      if (st.get("scenePanel.fbCleanup1")) return;
      var keep = [], gone = [];
      fbItems.forEach(function (x) {
        var t = x.text || "";
        var hit = /משובי לקטורים/.test(x.src || "") || FB_DEL_KEYS.some(function (k) { return t.slice(0, k.length) === k; });
        (hit ? gone : keep).push(x);
      });
      st.set("scenePanel.fbCleanup1", 1);
      if (gone.length) { st.set("scenePanel.feedbackRemoved1", gone); fbItems = keep; saveFeedback(); }
      else st.saveAsync();
    } catch (e) {}
  }
  function renderFeedback(list) {
    if (!fbItems) { fbItems = W.loadFeedback() || []; fbCleanupOnce(); fbLegacySrc(); }
    var open = fbItems.filter(function (t) { return !t.done; }).length;
    var html = '<div class="chgrow"><button class="lb on" id="fbopen">העתק סיכום שיחה עם המרצה</button> <span class="chgstat" id="fbopened"></span></div>' +
      '<details class="sumimp"><summary>הוסף רשימה מ-Claude</summary><div class="sumbody">' +
      '<textarea id="fbpaste" rows="4" placeholder="הדבק כאן את הרשימה, שורה לכל פריט. למשל: [לשנות] …">' + esc(fbPaste) + '</textarea>' +
      '<button class="lb on" id="fbpasteok">הוסף לרשימה</button> <span class="chgstat" id="fbres"></span></div></details>' +
      '<div class="chgctl"><div class="chgrow"><span class="chgstat">' + open + ' פתוחים מתוך ' + fbItems.length + '</span></div></div>';
    html += fltBar(true);
    html += '<datalist id="charlist">' + (charNames || []).map(function (n) { return '<option value="' + esc(n) + '">'; }).join("") + '</datalist>';
    html += '<div class="chglist">' + fbItems.map(function (t, k) {
      if (!fltOk(t, true)) return "";
      var cols = STAGES.map(function (x) { return STAGE_COLORS[x]; });
      var curc = stageColorOf(t);
      var catNow = fbCatName(t);
      var dots = '';
      var curBtn = '<button class="fbcur" data-i="' + k + '" title="שנה צבע" style="background:' + (curc || "transparent") + '"></button>';
      var col = stageColorOf(t);
      return '<div class="todoitem' + (t.done ? " done" : "") + '" data-i="' + k + '"' + (col ? ' style="border-inline-start:6px solid ' + col + '"' : "") + '>' +
        '<button class="askicon askclaude-fb" data-i="' + k + '" title="שלח ל-Claude">✳</button>' +
        '<button class="todocheck fbcheck" data-i="' + k + '">' + (t.done ? "✓" : "") + '</button>' +
        '<div class="todobody"><textarea class="fbta" data-i="' + k + '" rows="2">' + esc(String(t.text || "").replace(/^\s*\[[^\]]+\]\s*/, "")) + '</textarea>' +
        lnkHtml(t, "fb", k) +
        (fbMeta === k ? '<div class="fbmeta"><input class="fbch" list="charlist" data-i="' + k + '" value="' + esc(t.ch || "") + '" placeholder="דמות, דמות">' +
        '</div>' : '') +
        '</div><div class="todoacts">' + '<button class="itmore" title="עוד פעולות">⋯</button>' + (t.sn ? '<button class="linkbtn fbscene" data-sn="' + t.sn + '" title="קפוץ לסצנה">📍</button>' : '') + snSelect("fb", k, t.sn || 0) + '<button class="linkbtn lnkadd" data-kind="fb" data-i="' + k + '" title="סמן בתסריט שורה או מילים, ואז לחץ"><span class="ic">🔗</span><span class="icl">קישור</span></button>' + '<div class="fbcap" data-i="' + k + '">' + "" + '</div>' + (t.src ? '<button class="linkbtn fbsrc fbsrcgo" data-i="' + k + '" title="פתח את המסמך המקורי וסמן את המקום">📄 ' + esc(fbSrcName(t.src)) + '</button>' : '') + curBtn + '<button class="linkbtn fbcap chbtn" data-i="' + k + '"><span class="ic">👤</span>' + (t.ch ? '<span class="icl chn">' + esc(t.ch) + '</span>' : '') + '</button><button class="linkbtn fbdel trash" data-i="' + k + '" title="מחק">🗑</button>' + stageRow("fbdot", k, t) + '</div></div>';
    }).join("") + '</div>';
    if (!fbItems.length) html += '<div class="empty">עוד אין פריטים מהשיחה עם המרצה.</div>';
    list.innerHTML = html;
  }
  function saveFeedback() { W.saveFeedback(fbItems); }
  // ---------- feedback grouped by source file: a tab per source, names can be changed
  var FB_OLD_SRC = "סינופסיס 32 - שיחה עם המרצה";
  var fbSrcRen = false; flt.src = localStorage.getItem("fbsrc") || "";
  function fbSrcNames() { try { return Office.context.document.settings.get("scenePanel.fbSrcNames") || {}; } catch (e) { return {}; } }
  function fbSrcName(src) { var m = fbSrcNames(); return m[src] || (src === FB_OLD_SRC ? "שיחה עם המרצה" : src); }
  function fbLegacySrc() {
    var n = 0;
    fbItems.forEach(function (t) { if (!t.src) { t.src = FB_OLD_SRC; n++; } });
    if (n) saveFeedback();
  }
  function fbSrcSelect() {
    var order = [];
    (fbItems || []).forEach(function (t) { if (t.src && order.indexOf(t.src) < 0) order.push(t.src); });
    if (flt.src && order.indexOf(flt.src) < 0) flt.src = "";
    var h = '<select id="fltsrc"><option value="">כל המסמכים</option>' + order.map(function (k) {
      return '<option value="' + esc(k) + '"' + (flt.src === k ? " selected" : "") + '>' + esc(fbSrcName(k)) + '</option>';
    }).join("") + '</select>';
    if (flt.src) h += ' <button class="linkbtn" id="fbsrcren" title="שנה את השם של המסמך ברשימה">✏️</button>';
    if (flt.src && fbSrcRen) h += '<div class="fbsrcren"><input id="fbsrcname" value="' + esc(fbSrcName(flt.src)) + '"><button class="lb on" id="fbsrcok">שמור</button><button class="linkbtn" id="fbsrccancel">ביטול</button></div>';
    return h;
  }
  document.addEventListener("click", function (e) {
    var go = e.target.closest && e.target.closest(".fbsrcgo");
    if (go) {
      var it = fbItems && fbItems[+go.dataset.i]; if (!it) return;
      var SEP = "\u00a7\u00a7";
      W.sendRequest("fbsrc", (it.src || "") + SEP + String(it.q || "").slice(0, 240) + SEP + String(it.text || "").slice(0, 400)).catch(showErr);
      return;
    }
    if (e.target.closest && e.target.closest("#fbsrcren")) { fbSrcRen = true; renderList(); var inp = document.getElementById("fbsrcname"); if (inp) { inp.focus(); inp.select(); } return; }
    if (e.target.closest && e.target.closest("#fbsrccancel")) { fbSrcRen = false; renderList(); return; }
    if (e.target.closest && e.target.closest("#fbsrcok")) {
      var v = (document.getElementById("fbsrcname").value || "").trim();
      try { var st = Office.context.document.settings, m = st.get("scenePanel.fbSrcNames") || {}; if (v) m[flt.src] = v; else delete m[flt.src]; st.set("scenePanel.fbSrcNames", m); st.saveAsync(); } catch (err) {}
      fbSrcRen = false; renderList(); return;
    }
  }, true);
  document.addEventListener("keydown", function (e) {
    if (e.target && e.target.id === "fbsrcname" && e.key === "Enter") { e.preventDefault(); document.getElementById("fbsrcok").click(); }
  }, true);

  // ---------- personal list (שלי): thoughts and things to work on, kept in the document
  var todos = null, todoDraft = "", todoLinking = "";
  function saveTodos() { W.saveTodo(todos); }
  // ---------- notes linked to lines in the script (my notes and feedback)
  function lnkHtml(t, kind, k) {
    if (!t.lines || !t.lines.length) return "";
    return '<div class="lnklist">' + t.lines.map(function (ln, j) {
      return '<span class="lnkchip"><button class="lnkgo" data-kind="' + kind + '" data-i="' + k + '" data-j="' + j + '" title="קפוץ לשורה">🔗 ' + esc(ln.q) + '</button>' +
        '<button class="lnkdel" data-kind="' + kind + '" data-i="' + k + '" data-j="' + j + '" title="הסר קישור">✕</button></span>';
    }).join("") + '</div>';
  }
  document.addEventListener("click", function (e) {
    var b = e.target.closest && e.target.closest(".lnkadd, .lnkgo, .lnkdel");
    if (!b) return;
    e.preventDefault(); e.stopPropagation();
    var fb = b.dataset.kind === "fb", rw = b.dataset.kind === "rw", arr = rw ? rwLoad() : fb ? fbItems : todos, it = arr && arr[+b.dataset.i];
    if (!it) return;
    var save = function () { if (rw) rwSave(); else if (fb) saveFeedback(); else saveTodos(); renderList(); };
    if (b.classList.contains("lnkadd")) {
      W.linkSelection().then(function (ln) { it.lines = (it.lines || []).concat([ln]); save(); }).catch(showErr);
    } else if (b.classList.contains("lnkgo")) {
      W.gotoLink(it.lines[+b.dataset.j]).then(function (ok) { if (!ok) showErr(new Error("השורה כבר לא נמצאת בתסריט.")); }).catch(showErr);
    } else {
      var ln = it.lines.splice(+b.dataset.j, 1)[0];
      if (ln) W.unlinkLine(ln.bm).catch(function () {});
      save();
    }
  }, true);
  function todoSceneLbl(t) {
    for (var i = 0; i < (scenes || []).length; i++) if (scenes[i] && scenes[i].h === t.scene) return "סצנה " + (i + 1);
    return "סצנה";
  }
  function todoSceneNum(t) {
    if (!t.scene) return 0;
    for (var i = 0; i < (scenes || []).length; i++) if (scenes[i] && scenes[i].h === t.scene) return i + 1;
    return 0;
  }
  // choose a scene from the list (1 … last); the first option clears it
  function snSelect(kind, k, cur) {
    return '<select class="snsel" data-kind="' + kind + '" data-i="' + k + '" title="קשר לסצנה">' +
      '<option value="0">' + (cur ? "בלי סצנה" : "סצנה") + '</option>' +
      (scenes || []).map(function (sc, i) {
        var h = String((sc && sc.h) || "").replace(/^\s*\d+[.\s]*/, "");
        return '<option value="' + (i + 1) + '"' + (cur === i + 1 ? " selected" : "") + '>סצנה ' + (i + 1) + (h ? " · " + esc(h.slice(0, 28)) : "") + '</option>';
      }).join("") + '</select>';
  }
  document.addEventListener("change", function (e) {
    if (!e.target.classList || !e.target.classList.contains("snsel")) return;
    e.stopPropagation();
    var kind = e.target.dataset.kind, n = +e.target.value, i = +e.target.dataset.i;
    if (kind === "todo") { var t = todos[i]; if (!t) return; t.scene = n ? scenes[n - 1].h : ""; saveTodos(); }
    else if (kind === "rw") { var r = rwLoad()[i]; if (!r) return; r.sn = n; rwSave(); }
    else { var f = fbItems[i]; if (!f) return; f.sn = n; saveFeedback(); }
    renderList();
  }, true);
  function renderTodo(list) {
    if (!todos) { todos = W.loadTodo() || []; }
    var open = todos.filter(function (t) { return !t.done; }).length;
    var html = '<div class="chgctl"><div class="chgrow"><span class="chgstat">' + open + ' פתוחים מתוך ' + todos.length + '</span></div>' +
      '<div class="todoadd"><input id="todoin" type="text" placeholder="מחשבה או משהו לעבוד עליו…" value="' + esc(todoDraft) + '">' +
      '<button class="lb on" id="todoadd">הוסף</button></div></div>';
    html = fltBar(false) + html;
    html += '<div class="chglist">' + todos.map(function (t, k) {
      if (!fltOk(t, false)) return "";
      return '<div class="todoitem' + (t.done ? " done" : "") + '" data-i="' + k + '"' + (stageColorOf(t) ? ' style="border-inline-start:6px solid ' + stageColorOf(t) + '"' : "") + '>' +
        '<button class="todocheck" data-i="' + k + '">' + (t.done ? "✓" : "") + '</button>' +
        '<div class="todobody"><textarea class="ptta" data-i="' + k + '" rows="2">' + esc(t.text) + '</textarea>' +
        (t.scene ? '<button class="linkbtn todoscene" data-i="' + k + '" title="קפוץ לסצנה">📍</button>' : '') + snSelect("todo", k, todoSceneNum(t)) + lnkHtml(t, "todo", k) +
        (todoLinking === String(k) ? '<div class="todolink">בחר כותרת סצנה בתסריט, ואז לחץ "קשר כאן"<br><button class="lb on" id="todolinkok" data-i="' + k + '">קשר לסצנה הנוכחית</button></div>' : '') +
        (todoMeta === k ? '<div class="fbmeta"><input class="todoch" data-i="' + k + '" value="' + esc(t.ch || "") + '" placeholder="דמות, דמות" list="charlist"></div>' : '') +
        '</div><div class="todoacts">' + '<button class="itmore" title="עוד פעולות">⋯</button>' + '<button class="fbcur todocur" data-i="' + k + '" title="שנה צבע (חלק במבנה)" style="background:' + (stageColorOf(t) || "transparent") + '"></button>' +
        '<span class="fbcap todocap" data-i="' + k + '">' + "" + '</span>' +
        (todoPick === k ? '<div class="stagepicks">' + STAGES.map(function (x) { var c = STAGE_COLORS[x]; return '<button class="stagepick todocol' + (stageColorOf(t) === c ? " on" : "") + '" data-i="' + k + '" data-s="' + x + '"><i style="background:' + c + '"></i>' + x + '</button>'; }).join("") + '</div>' : '') +
        '<button class="askicon askclaude-todo" data-i="' + k + '" title="שלח ל-Claude">✳</button><button class="linkbtn lnkadd" data-kind="todo" data-i="' + k + '" title="סמן בתסריט שורה או מילים, ואז לחץ"><span class="ic">🔗</span><span class="icl">קישור</span></button>' +
        '<button class="linkbtn todocap chbtn" data-i="' + k + '"><span class="ic">👤</span>' + (t.ch ? '<span class="icl chn">' + esc(t.ch) + '</span>' : '') + '</button><button class="linkbtn tododel trash" data-i="' + k + '" title="מחק">🗑</button>' + stageRow("todocol", k, t) + '</div></div>';
    }).join("") + '</div>';
    if (!todos.length) html += '<div class="empty">אין עדיין פריטים. כתוב כאן מחשבה, והיא תישאר במסמך.</div>';
    var sy = list.scrollTop;
    list.innerHTML = html;
    list.scrollTop = sy;
  }
  function copyAndFlash(btn, text) {
    text = withSkill(text);
    var done = function () { var old = btn.textContent; btn.textContent = "הועתק ✓"; setTimeout(function () { btn.textContent = old; }, 1800); };
    try { if (navigator.clipboard && navigator.clipboard.writeText) { navigator.clipboard.writeText(text).then(done, function () { fallbackCopy(text); done(); }); return; } } catch (e) {}
    fallbackCopy(text); done();
  }
  function fallbackCopy(text) {
    var ta = document.createElement("textarea"); ta.value = text; document.body.appendChild(ta); ta.select();
    try { document.execCommand("copy"); } catch (e) {}
    document.body.removeChild(ta);
  }
  // ---------- 📌 a note on the marked passage: my words, then Claude's one-line summary
  var sn = null;
  function snBox() {
    var b = document.getElementById("selnotebox");
    if (!sn) { if (b) b.remove(); return; }
    if (!b) { b = document.createElement("div"); b.id = "selnotebox"; document.body.appendChild(b); }
    var q = String(sn.full || sn.q || "");
    var h = '<div class="snq">📌 «' + esc(q.length > 220 ? q.slice(0, 220) + "…" : q) + '»</div>';
    if (sn.stage === 1) {
      h += '<textarea id="snmine" rows="3" placeholder="מה מפריע לך בקטע הזה?">' + esc(sn.mine || "") + '</textarea>' +
        '<div class="snbtns"><button class="lb on" id="snclaude">שמור והעתק ל-Claude</button><button class="lb" id="snsave">שמור בלי סיכום</button><button class="linkbtn" id="sncancel">ביטול</button></div>';
    } else {
      h += '<div class="snmsg">ההערה נשמרה ב"שכתוב". הבקשה הועתקה: הדבק אותה בצ\'אט של Claude, ואת השורה שהוא מחזיר הדבק כאן.</div>' +
        '<textarea id="snsum" rows="2" placeholder="הדבק כאן את הסיכום של Claude">' + esc(sn.sum || "") + '</textarea>' +
        '<div class="snbtns"><button class="lb on" id="snapply">עדכן את ההערה</button><button class="linkbtn" id="sncopy">העתק שוב</button><button class="linkbtn" id="sncancel">סגור</button></div>';
    }
    b.innerHTML = h;
    var ta = document.getElementById(sn.stage === 1 ? "snmine" : "snsum"); if (ta) ta.focus();
  }
  function snPrompt() {
    return "סכם בשורה אחת, כהערת עבודה קצרה לתסריט, מה הבעיה בקטע הבא לפי מה שכתבתי. בלי הצעות לתיקון ובלי בלוק שינויים. החזר רק שורה אחת בפורמט: סצנה N: הטקסט | דמות: שם | חלק: אחד מאלה: אירוע מחולל, אקספוזיציה, נקודת מפנה, נקודת מפנה שנייה, נקודת שיא, התרה. מצא את מספר הסצנה לפי התסריט הפתוח. אם אין דמות או חלק, השאר ריק.\n\nהקטע:\n«" + (sn.full || sn.q) + "»\n\nמה מפריע לי:\n" + (sn.mine || "");
  }
  function snSave() {
    var it = { text: sn.mine || ("לעבוד על: " + sn.q), mine: sn.mine || "", done: false, lines: [{ bm: sn.bm, q: sn.q }] };
    rwLoad().push(it); sn.item = it; rwSave();
  }
  document.addEventListener("click", function (e) {
    var t = e.target.closest ? e.target : null; if (!t) return;
    if (t.closest("#selnote")) {
      e.stopPropagation();
      W.linkSelection().then(function (r) { sn = { bm: r.bm, q: r.q, full: r.full, stage: 1 }; snBox(); }).catch(showErr);
      return;
    }
    if (!t.closest("#selnotebox")) return;
    if (t.closest("#sncancel")) { sn = null; snBox(); renderList(); return; }
    if (t.closest("#snsave") || t.closest("#snclaude")) {
      sn.mine = (document.getElementById("snmine").value || "").trim();
      snSave();
      if (t.closest("#snsave")) { sn = null; snBox(); renderList(); return; }
      copyAndFlash(t.closest("#snclaude"), snPrompt());
      sn.stage = 2; snBox(); renderList(); return;
    }
    if (t.closest("#sncopy")) { copyAndFlash(t.closest("#sncopy"), snPrompt()); return; }
    if (t.closest("#snapply")) {
      var v = (document.getElementById("snsum").value || "").trim();
      if (v && sn.item) { rwApply(sn.item, v); rwSave(); }
      sn = null; snBox(); renderList(); return;
    }
  }, true);

  // ---------- שכתוב: passages marked with 📌, kept in the document
  var rwItems = null, rwMeta = -1;
  function rwLoad() { if (!rwItems) { try { rwItems = Office.context.document.settings.get("scenePanel.rewrite") || []; } catch (e) { rwItems = []; } } return rwItems; }
  function rwSave() { try { var st = Office.context.document.settings; st.set("scenePanel.rewrite", rwItems); st.saveAsync(); } catch (e) {} }
  function rwApply(it, v) {
    var t = v.replace(/^[-•*]\s*/, "").replace(/\s*\n\s*/g, " ").trim();
    var sm = t.match(/סצנ(?:ה|ות)\s*(\d+)/);
    var chm = t.match(/דמות:\s*([^|]+)/), ptm = t.match(/חלק:\s*([^|]+)/);
    it.sn = sm ? +sm[1] : 0;
    it.ch = chm ? chm[1].trim() : "";
    var pt = ptm ? stNorm(ptm[1].trim()) : "";
    it.pt = STAGES.indexOf(pt) >= 0 ? pt : "";
    t = t.replace(/\|?\s*דמות:[^|]*/g, "").replace(/\|?\s*חלק:[^|]*/g, "").replace(/^סצנ(?:ה|ות)[^:]*:\s*/, "").replace(/\|\s*$/, "").trim();
    it.text = t || v;
  }
  function renderRewrite(list) {
    var arr = rwLoad(), open = arr.filter(function (t) { return !t.done; }).length;
    var html = '<div class="chgctl"><div class="chgrow"><span class="chgstat">' + open + ' פתוחים מתוך ' + arr.length + '</span></div>' +
      '<div class="snmsg">סמן קטע בתסריט ולחץ 📌 בשורה העליונה.</div></div>' + miniLegend() + (loadCharNames(), '<datalist id="charlist">' + (charNames || []).map(function (n) { return '<option value="' + esc(n) + '">'; }).join("") + '</datalist>');
    html += '<div class="chglist">' + arr.map(function (t, k) {
      if (flt.st && (stNorm(t.pt) || "לא שויך") !== flt.st) return "";
      var col = stageColorOf(t);
      return '<div class="todoitem' + (t.done ? " done" : "") + '"' + (col ? ' style="border-inline-start:6px solid ' + col + '"' : "") + '>' +
        '<button class="askicon askclaude-rw" data-i="' + k + '" title="העתק שאלה ל-Claude">✳</button>' +
        '<button class="todocheck rwcheck" data-i="' + k + '">' + (t.done ? "✓" : "") + '</button>' +
        '<div class="todobody"><textarea class="rwta" data-i="' + k + '" rows="' + Math.max(2, Math.ceil(String(t.text || "").length / 38)) + '">' + esc(t.text || "") + '</textarea>' +
        lnkHtml(t, "rw", k) +
        (rwMeta === k ? '<div class="fbmeta"><input class="rwch" list="charlist" data-i="' + k + '" value="' + esc(t.ch || "") + '" placeholder="דמות, דמות"></div>' : '') + '</div>' +
        '<div class="todoacts">' + '<button class="itmore" title="עוד פעולות">⋯</button>' + (t.sn ? '<button class="linkbtn fbscene" data-sn="' + t.sn + '" title="קפוץ לסצנה">📍</button>' : '') + snSelect("rw", k, t.sn || 0) +
        '<div class="fbcap">' + "" + '</div><button class="linkbtn rwchbtn chbtn" data-i="' + k + '"><span class="ic">👤</span>' + (t.ch ? '<span class="icl chn">' + esc(t.ch) + '</span>' : '') + '</button><button class="linkbtn rwdel trash" data-i="' + k + '" title="מחק">🗑</button>' + stageRow("rwcol", k, t) + '</div></div>';
    }).join("") + '</div>';
    if (!arr.length) html += '<div class="empty">עוד אין קטעים לשכתוב.</div>';
    list.innerHTML = html;
  }
  document.addEventListener("click", function (e) {
    if (view !== "rewrite" || !e.target.closest) return;
    var c = e.target.closest(".rwcheck"), d = e.target.closest(".rwdel"), sc = e.target.closest(".fbscene"), aq = e.target.closest(".askclaude-rw");
    if (aq) {
      var rt = rwLoad()[+aq.dataset.i];
      copyAndFlash(aq, "קטע בתסריט שאני רוצה לשכתב:\n«" + ((rt.lines && rt.lines[0] && rt.lines[0].q) || "") + "»" + (rt.sn ? "\nסצנה " + rt.sn : "") + (rt.ch ? "\nדמות: " + rt.ch : "") +
        "\nמה מפריע: " + (rt.text || "") + "\n\nעזור לי לחשוב על זה. אם צריך תיקון בתסריט, כתוב אותו בפורמט ההצעה הרגיל. אל תשנה את המסמך.");
      e.stopPropagation(); return;
    }
    if (sc) { W.goToScene(+sc.dataset.sn - 1).catch(showErr); e.stopPropagation(); return; }
    if (c) { var it = rwLoad()[+c.dataset.i]; it.done = !it.done; rwSave(); renderList(); e.stopPropagation(); return; }
    if (d) { rwLoad().splice(+d.dataset.i, 1); rwSave(); renderList(); e.stopPropagation(); return; }
    var rcb = e.target.closest(".rwchbtn");
    if (rcb) { rwMeta = rwMeta === +rcb.dataset.i ? -1 : +rcb.dataset.i; renderList(); e.stopPropagation(); var ri = document.querySelector("input.rwch"); if (ri) ri.focus(); return; }
    var rc = e.target.closest(".rwcol");
    if (rc) { rwLoad()[+rc.dataset.i].pt = rc.dataset.s || ""; rwSave(); renderList(); e.stopPropagation(); return; }
  }, true);
  document.addEventListener("change", function (e) {
    if (e.target.classList && e.target.classList.contains("rwch")) {
      var ri2 = rwLoad()[+e.target.dataset.i];
      if (ri2) { ri2.ch = e.target.value.split(",").map(function (x) { return x.trim(); }).filter(Boolean).join(", "); rwMeta = -1; rwSave(); renderList(); }
      return;
    }
    if (!e.target.classList || !e.target.classList.contains("rwta")) return;
    var it = rwLoad()[+e.target.dataset.i], v = e.target.value.trim();
    if (it && v) { it.text = v; rwSave(); }
  }, true);

  // each note shows its text and tags; the action buttons open from ⋯
  document.addEventListener("click", function (e) {
    var m = e.target.closest && e.target.closest(".itmore");
    if (!m) return;
    e.stopPropagation();
    var it = m.closest(".todoitem"); if (it) it.classList.toggle("open");
  }, true);

  // the stage (colour) choice, inside the ⋯ menu of each note
  function stageRow(cls, k, t) {
    var cur = stageColorOf(t);
    return '<span class="stagewrap"><button class="stagedot" title="שנה שלב" style="background:' + (cur || "transparent") + '"></button>' +
      '<span class="stagelist">' + STAGES.map(function (x) {
      var c = STAGE_COLORS[x];
      return '<button class="stagepick ' + cls + (cur === c ? " on" : "") + '" data-i="' + k + '" data-s="' + x + '" title="' + x + '"><i style="background:' + c + '"></i></button>';
    }).join("") + '<button class="stagepick ' + cls + (cur ? "" : " on") + '" data-i="' + k + '" data-s="" title="כללי"><i class="none"></i></button></span></span>';
  }
  document.addEventListener("click", function (e) {
    var d = e.target.closest && e.target.closest(".stagedot");
    if (!d) return;
    e.stopPropagation();
    var w = d.parentNode;
    w.classList.toggle("pick");
    w.classList.remove("down");
    if (w.classList.contains("pick")) {
      var l = w.querySelector(".stagelist");
      if (l && l.getBoundingClientRect().top < 4) w.classList.add("down");
    }
  }, true);

  // note text boxes grow to show the whole note, never a scrollbar
  function fitTa(ta) { ta.style.height = "auto"; ta.style.height = (ta.scrollHeight + 2) + "px"; }
  function fitAllTa() { var l = document.querySelectorAll("textarea.fbta, textarea.ptta, textarea.rwta"); for (var i = 0; i < l.length; i++) fitTa(l[i]); }
  document.addEventListener("input", function (e) { if (e.target.matches && e.target.matches("textarea.fbta, textarea.ptta, textarea.rwta")) fitTa(e.target); }, true);
  try { new MutationObserver(function () { fitAllTa(); }).observe(document.body, { childList: true, subtree: true }); } catch (e) {}
  window.addEventListener("resize", fitAllTa);

  // link a feedback / rewrite note to the scene where the cursor is in the script
  document.addEventListener("click", function (e) {
    var b = e.target.closest && e.target.closest(".snlink");
    if (!b) return;
    e.stopPropagation();
    var rw = b.dataset.kind === "rw", it = (rw ? rwLoad() : fbItems)[+b.dataset.i];
    if (!it) return;
    W.currentSceneTitle().then(function (h) {
      var n = 0;
      for (var i = 0; i < (scenes || []).length; i++) if (scenes[i] && scenes[i].h === h) { n = i + 1; break; }
      if (!n) { showErr(new Error("שים את הסמן בתוך סצנה בתסריט, ואז לחץ.")); return; }
      it.sn = n;
      if (rw) rwSave(); else saveFeedback();
      renderList();
    }).catch(showErr);
  }, true);

  // ---------- דימויים: ask Claude for a full analysis of one image / motif across the film, keep the answers
  var mtItems = null, mtName = "", mtBody = "", mtOpen = -1, mtAsked = "", mtEnt = -1;
  function mtLoad() { if (!mtItems) { try { mtItems = Office.context.document.settings.get("scenePanel.motifs") || []; } catch (e) { mtItems = []; } } return mtItems; }
  function mtSave() { try { var st = Office.context.document.settings; st.set("scenePanel.motifs", mtItems); st.saveAsync(); } catch (e) {} }
  function mtPrompt(name) {
    var m = null; mtLoad().forEach(function (x) { if (x.name === name) m = x; });
    var last = m && m.hist && m.hist.length ? m.hist[m.hist.length - 1] : null;
    if (last) {
      return "ניתוח דימוי, מעקב: «" + name + "»\n" +
        "זה הניתוח הקודם שלך מתאריך " + last.d + ":\n<<<\n" + String(last.body).slice(0, 3500) + "\n>>>\n\n" +
        "עבור שוב על כל התסריט הפתוח, כפי שהוא עכשיו, וכתוב:\n" +
        "1. מה השתנה בדימוי מאז הניתוח הקודם: הופעות שנוספו, ירדו או השתנו (לפי סצנות).\n" +
        "2. מה השתפר ומה נחלש.\n" +
        "3. לאן כדאי להתקדם: 2–4 כיוונים מעשיים, בלי לכתוב טקסט לתסריט.\n" +
        "4. תמונת מצב קצרה: איפה הדימוי עומד עכשיו לאורך המבנה.\n" +
        "בשורה הראשונה כתוב רק אימוג'י אחד שמייצג את הדימוי. אחר כך כתוב בעברית, בכותרות קצרות. אל תשנה את המסמך ובלי בלוק שינויים.";
    }
    return "ניתוח דימוי: «" + name + "»\n" +
      "עבור על כל התסריט הפתוח ותן לי ניתוח מלא של הדימוי הזה לאורך כל הסרט:\n" +
      "1. כל ההופעות שלו, לפי הסדר: סצנה N, מה קורה איתו ומי מעורב.\n" +
      "2. מה הוא מסמל, ואיך המשמעות שלו משתנה לאורך המבנה (אירוע מחולל, אקספוזיציה, נקודות מפנה, שיא, התרה).\n" +
      "3. הקשר שלו לדמויות ולתמה של הסרט.\n" +
      "4. איפה הוא עובד, ואיפה הוא חלש, חסר או מפורש מדי.\n" +
      "בשורה הראשונה כתוב רק אימוג'י אחד שמייצג את הדימוי. אחר כך כתוב בעברית, בכותרות קצרות. אל תשנה את המסמך ובלי בלוק שינויים.";
  }
  function mtEmoji(b) {
    var first = (String(b).trim().split("\n")[0] || "").trim();
    return first && first.length <= 8 && !/[\u0590-\u05FFa-zA-Z0-9]/.test(first) ? first : "";
  }
  var MT_GUESS = [[/עוגי/, "🍪"], [/פתק|מכתב|נייר/, "📝"], [/אור|מנור|נר/, "💡"], [/חושך|לילה/, "🌑"], [/חלום/, "💭"], [/דמע|בכי/, "💧"], [/עין|עיני|ניתוח/, "👁️"], [/מקדש/, "🕯️"], [/ארגז|קופס/, "📦"], [/סיגרי|עישון/, "🚬"], [/וילון|חלון/, "🪟"], [/מתכון|ספר/, "📖"], [/אמא|אם\b/, "🤍"], [/בית|דירה/, "🏠"]];
  function mtGuess(n) { for (var i = 0; i < MT_GUESS.length; i++) if (MT_GUESS[i][0].test(n)) return MT_GUESS[i][1]; return "✨"; }
  function renderMotifs(list) {
    var arr = mtLoad(), fix = false;
    arr.forEach(function (m) {
      if (!m.ic) { m.ic = mtGuess(m.name); fix = true; }
      if (!m.hist) { m.hist = m.body ? [{ d: m.d || "", body: m.body }] : []; delete m.body; fix = true; }
    });
    if (fix) mtSave();
    var html = '<div class="mtbox"><div class="mtrow"><input id="mtname" type="text" placeholder="דימוי: הפתק, האור, העוגיות…" value="' + esc(mtName) + '">' +
      '<button class="lb on" id="mtask">העתק שאלה ל-Claude</button></div>' +
      (mtAsked ? '<div class="snmsg">הבקשה על «' + esc(mtAsked) + '» הועתקה. הדבק אותה בצ\'אט של Claude, ואת הניתוח שהוא מחזיר הדבק כאן:</div>' +
        '<textarea id="mtbody" rows="5" placeholder="הדבק כאן את הניתוח">' + esc(mtBody) + '</textarea>' +
        '<div class="mtrow"><button class="lb on" id="mtsave">שמור ניתוח</button><button class="linkbtn" id="mtcancel">ביטול</button></div>' : '') +
      '</div>';
    html += '<div class="chglist">' + arr.map(function (m, k) {
      return '<div class="todoitem mtcard">' +
        '<button class="mtic" data-i="' + k + '" title="החלף אייקון">' + esc(m.ic || "✨") + '</button>' +
        '<div class="todobody"><button class="mttitle" data-i="' + k + '">' + (mtOpen === k ? "▾ " : "▸ ") + esc(m.name) + '</button>' +
        '<span class="mtcount">' + (m.hist.length > 1 ? m.hist.length + " ניתוחים" : "") + '</span>' +
        (mtOpen === k ? m.hist.slice().reverse().map(function (h, rj) {
          var j = m.hist.length - 1 - rj, open = mtEnt === -1 ? rj === 0 : mtEnt === j;
          return '<div class="mtent' + (open ? " on" : "") + '"><button class="mtenth" data-i="' + k + '" data-j="' + j + '">' + (open ? "▾ " : "▸ ") + esc(h.d || "") + (rj === 0 ? " · אחרון" : "") + (j === 0 ? " · ראשון" : "") + '</button>' +
            (open ? '<div class="mtanal">' + esc(h.body || "") + '</div>' : '') + '</div>';
        }).join("") : '') + '</div>' +
        '<div class="todoacts"><button class="askicon mtre" data-i="' + k + '" title="שאל שוב: מה השתנה מאז הניתוח הקודם ולאן להתקדם">✳</button>' +
        '<span class="mtdate">' + esc((m.hist[m.hist.length - 1] || {}).d || "") + '</span><button class="linkbtn mtdel trash" data-i="' + k + '" title="מחק">🗑</button></div></div>';
    }).join("") + '</div>';
    if (!arr.length) html += '<div class="empty">עוד אין ניתוחי דימויים. כתוב דימוי למעלה ולחץ "העתק שאלה".</div>';
    list.innerHTML = html;
  }
  document.addEventListener("input", function (e) {
    if (e.target.id === "mtname") mtName = e.target.value;
    if (e.target.id === "mtbody") mtBody = e.target.value;
  }, true);
  document.addEventListener("click", function (e) {
    if (view !== "motifs" || !e.target.closest) return;
    var t = e.target;
    if (t.closest("#mtask")) {
      var n = (mtName || "").trim(); if (!n) { var mi = document.getElementById("mtname"); if (mi) mi.focus(); return; }
      copyAndFlash(t.closest("#mtask"), mtPrompt(n)); mtAsked = n; mtBody = "";
      setTimeout(renderList, 400); return;
    }
    if (t.closest("#mtcancel")) { mtAsked = ""; mtBody = ""; renderList(); return; }
    if (t.closest("#mtsave")) {
      var b = (mtBody || "").trim(); if (!b) return;
      var arr = mtLoad(), d = new Date(), ds = d.getDate() + "." + (d.getMonth() + 1);
      var ex = -1; arr.forEach(function (m, i) { if (m.name === mtAsked) ex = i; });
      var em = mtEmoji(b);
      if (em) b = b.replace(/^\s*\S+\s*\n?/, "").trim();
      if (ex >= 0) { arr[ex].hist.push({ d: ds, body: b }); if (em) arr[ex].ic = em; mtOpen = ex; } else { arr.push({ name: mtAsked, hist: [{ d: ds, body: b }], ic: em || mtGuess(mtAsked) }); mtOpen = arr.length - 1; }
      mtEnt = -1;
      mtSave(); mtAsked = ""; mtBody = ""; mtName = ""; renderList(); return;
    }
    var ti = t.closest(".mttitle"); if (ti) { mtOpen = mtOpen === +ti.dataset.i ? -1 : +ti.dataset.i; mtEnt = -1; renderList(); return; }
    var eh = t.closest(".mtenth"); if (eh) { mtEnt = mtEnt === +eh.dataset.j ? -2 : +eh.dataset.j; renderList(); return; }
    var re = t.closest(".mtre"); if (re) { var mm = mtLoad()[+re.dataset.i]; copyAndFlash(re, mtPrompt(mm.name)); mtAsked = mm.name; mtName = mm.name; mtBody = ""; setTimeout(renderList, 400); return; }
    var ic = t.closest(".mtic");
    if (ic) {
      var mi2 = mtLoad()[+ic.dataset.i], nv = window.prompt ? null : null;
      var inp = document.createElement("input"); inp.className = "mticin"; inp.value = mi2.ic || ""; inp.maxLength = 8;
      ic.replaceWith(inp); inp.focus(); inp.select();
      var done = function () { var v = inp.value.trim(); if (v) { mi2.ic = v; mtSave(); } renderList(); };
      inp.addEventListener("keydown", function (ev) { if (ev.key === "Enter") { ev.preventDefault(); done(); } if (ev.key === "Escape") renderList(); });
      inp.addEventListener("blur", done);
      return;
    }
    var dl = t.closest(".mtdel"); if (dl) { mtLoad().splice(+dl.dataset.i, 1); mtOpen = -1; mtSave(); renderList(); return; }
  }, true);

  function todoAdd() {
    var t = (todoDraft || "").trim();
    if (!t) return;
    todos.push({ text: t, done: false, scene: "" });
    todoDraft = ""; saveTodos(); renderList();
  }

  function renderTools(list, only) {
    list.innerHTML = TOOLS.filter(function (g) { return only ? g.h.indexOf(only) === 0 : g.h.indexOf("השוואה חכמה") !== 0; }).map(function (g) {
      return '<div class="toolgrp"><div class="toolh">' + esc(g.h) + '</div>' + g.items.map(function (it) {
        return '<button class="toolbtn' + (toolPending === it.cmd ? " busy" : "") + '" data-cmd="' + it.cmd + '"><b>' + esc(it.t) + '</b><span>' +
          esc(toolPending === it.cmd ? "נשלח… (עד 2 שניות)" : it.d) + '</span></button>';
      }).join("") + (g.note ? '<div class="toolnote">' + esc(g.note) + '</div>' : "") +
        (g.h === "פעולות" && actsOpen ? actsBox() : "") +
        (g.h.indexOf("השוואה חכמה") === 0 && smartPrompt ? '<div class="promptbox"><div class="toolh">הבקשה ל-Claude (' + (smartPrompt === "s2t" ? "בחלון התסריט" : "בחלון הסינופסיס") + ')</div>' +
          (smartPrompt === "s2t" && !smartBundle.ready ? '<div class="toolnote">' + esc(smartBundle.msg || "אוסף את הסצנות…") + '</div>' :
          '<textarea id="smarttext" readonly rows="5">' + esc(smartPrompt === "s2t" ? PROMPTS.s2t + "\n\n===== החומר =====\n\n" + smartBundle.text : PROMPTS[smartPrompt]) + '</textarea>' +
          (smartPrompt === "s2t" ? '<div class="toolnote">בבקשה יש את כל הסצנות: ' + smartBundle.scenes + ' סצנות, סינופסיס מול תסריט' + (smartBundle.missing ? ' (' + smartBundle.missing + ' בלי הערת עזר)' : '') + '. <button class="linkbtn" id="smartrebuild">אסוף שוב</button></div>' : '') +
          '<button class="lb on" id="smartcopy">העתק</button> <span class="chgstat" id="smartcopied"></span>') +
          '<div class="toolnote">Claude עונה קודם בצ\'אט בטבלת אירועים לכל סצנה ובתמונה הגדולה, ושואל אותך. רק אחרי שתאשר הוא כותב הערות והצעות. מומלץ Opus.</div></div>' : "") + '</div>';
    }).join("");
  }

  function renderChanges(list) {
    var last = chg && chg.last ? chg.last : 0;
    var vs = chg && chg.vs ? chg.vs : 0;
    var opts = "";
    for (var k = last; k >= 1; k--) opts += '<option value="' + k + '"' + ((chgSel || vs || last) === k ? " selected" : "") + '>דראפט ' + k + '</option>';
    var html = '<div class="chgctl">' +
      '<div class="chgrow"><span>מול</span><select id="chgdraft">' + (opts || '<option>טוען…</option>') + '</select>' +
      '<button class="lb on" id="chgshow">הצג שינויים</button><button class="lb" id="chghide">הסתר</button></div>' +
      '<div class="chgrow"><button class="lb" id="chgprev" title="F6">▲ הקודם</button><button class="lb" id="chgnext" title="F7">▼ הבא</button>' +
      '<span class="chgstat">' + (chgPending ? "מעבד…" : (marks2 ? (marks2.length ? (markIdx ? "שינוי " + markIdx + " מתוך " : "") + marks2.length + " שינויים" : "אין שינויים מוצגים") : (chg && chg.n > 0 ? chg.n + " שינויים מול דראפט " + vs : (chg ? "אין שינויים מוצגים" : "")))) + '</span></div>' +
      (window.CHGDBG && (!chg || !chg.last) ? '<div class="chgstat" style="direction:ltr">' + esc(window.CHGDBG) + '</div>' : '') + '</div>';
    var items = marks2 || (chg ? chg.items : []);
    if (items && items.length) {
      html += '<div class="chglist">' + items.map(function (it, k) {
        return '<button class="chgitem' + (markIdx === k + 1 ? " sel" : "") + '" data-k="' + (k + 1) + '"' + (it.name ? ' data-name="' + esc(it.name) + '"' : ' data-pos="' + it.pos + '"') + '><span class="ci">' + (k + 1) + '</span><span class="ct">' + esc(it.text || "(שורה ריקה)") + '</span></button>';
      }).join("") + '</div>';
    } else if (chg || marks2) {
      html += '<div class="empty">בחר דראפט ולחץ "הצג שינויים".<br>מה שנוסף יסומן במרקר צהוב, מה שנמחק באפור מחוק.</div>';
    }
    list.innerHTML = html;
  }
  function refreshChanges() {
    if (W.listChangeMarks) {
      W.listChangeMarks().then(function (m) {
        if (m === null) return;
        var sig = JSON.stringify(m);
        if (sig !== JSON.stringify(marks2) || chgPending) {
          if (chgPending && sig !== JSON.stringify(marks2)) chgPending = "";
          marks2 = m;
          if (markIdx > m.length) markIdx = 0;
          if (view === "changes") renderList();
        }
      }).catch(function () {});
    }
    if (!W.readChanges) return Promise.resolve();
    return W.readChanges().then(function (c) {
      var sig = JSON.stringify(c);
      if (sig !== JSON.stringify(chg) || chgPending) {
        if (c && chgPending && c.stamp !== (chg && chg.stamp)) chgPending = "";
        chg = c || { vs: 0, last: 0, n: 0, items: [] };
        if (view === "changes") renderList();
      }
    }).catch(function () {});
  }
  function chgRequest(cmd, arg) {
    chgPending = cmd;
    if (view === "changes") renderList();
    return W.sendRequest(cmd, arg || "").then(function () {
      setTimeout(refreshChanges, 2500);
      setTimeout(function () { chgPending = ""; refreshChanges(); if (view === "changes") renderList(); }, 7000);
    }).catch(showErr);
  }

  function renderList() {
    var list = $("scenes");
    if (view === "changes") { list.className = "view-changes"; renderChanges(list); return; }
    if (view === "tools") { list.className = "view-tools"; renderTools(list); return; }
    if (view === "acts") { list.className = "view-tools"; list.innerHTML = '<div class="toolgrp"><div class="toolh">סימון פעולות</div><div class="toolnote">Claude מזהה כל פעולה פיזית של הדמויות בסצנות שבחרת, וכל דמות מסומנת במרקר בצבע משלה.</div>' + actsBox() + '</div>'; return; }
    if (view === "beats") { list.className = "view-tools"; list.innerHTML = '<div class="toolgrp"><div class="toolh">ניתוח ביטים</div><div class="toolnote">Claude מחלק כל סצנה לביטים לפי התפניות בדינמיקה, צובע כל ביט, וכותב מה כל דמות באמת רוצה להגיד.</div>' + beatsBox() + '</div>'; return; }
    if (view === "talk") { list.className = "view-tools"; list.innerHTML = talkBox(); return; }
    if (view === "motifs") { list.className = "view-notes"; renderMotifs(list); return; }
    if (view === "sugs") { list.className = "view-tools"; list.innerHTML = '<div class="toolgrp"><div class="toolh">הצעות מ-Claude</div><div class="toolnote">מה ש-Claude הציע בצ\'אט, הצעה אחרי הצעה: רואים איפה היא בתסריט, ומחליטים אם להכניס.</div>' + sugsBox() + '</div>'; sugAuto(); return; }
    if (view === "chars") { list.className = "view-tools"; list.innerHTML = '<div class="toolgrp"><div class="toolh">ניתוח דמויות</div><div class="toolnote">לכל דמות: מה היא רוצה ומה חוסם אותה, לאורך כל הסרט ובכל סצנה.</div>' + charsBox() + '</div>'; return; }
    if (view === "notes") { view = "compare"; lsSet("view", view); renderList(); return; }
    if (view === "todo") { list.className = "view-notes"; renderTodo(list); return; }
    if (view === "compare") {
      list.className = "view-notes";
      list.innerHTML = '<div id="cmpN"></div><div id="cmpT"></div>';
      renderNotes($("cmpN")); renderTools($("cmpT"), "השוואה חכמה"); return;
    }
    if (view === "feedback") { list.className = "view-notes"; renderFeedback(list); return; }
    if (view === "rewrite") { list.className = "view-notes"; renderRewrite(list); return; }
    if (view === "answers") { list.className = "view-notes"; renderAnswers(list); return; }
    list.className = view === "struct" ? "view-struct" : "";
    if (!scenes.length) {
      list.innerHTML = '<div class="empty">אין עדיין סצנות.<br>כותרת סצנה חדשה: Tab עד שמגיעים לסצנה</div>';
      return;
    }
    var visible = function (i) {
      if (editing === i) return true;
      return (!filter || scenes[i].p.indexOf(filter) >= 0) && (!mfilter || scenes[i].m === mfilter);
    };
    var html = "";
    if (view === "struct") {
      html += '<details class="sumimp"><summary>תקצירים מ-Claude</summary>' +
        '<div class="sumbody"><button class="lb on" id="sumcopy">העתק בקשה: תקציר לכל סצנה</button> <span class="chgstat" id="sumcopied"></span>' +
        '<textarea id="sumpaste" rows="4" placeholder="הדבק כאן את רשימת Claude, שורה לכל סצנה: סצנה 1: ..."></textarea>' +
        '<button class="lb" id="sumapply">הכנס תקצירים לסצנות ריקות</button> <span class="chgstat" id="sumres"></span></div></details>';
    }
    if (view === "struct") {
      var byStage = {}; STAGES.forEach(function (x) { byStage[x] = []; }); byStage[""] = [];
      scenes.forEach(function (sc, i) { var sn2 = stNorm(sc.st); (byStage[STAGES.indexOf(sn2) >= 0 ? sn2 : ""]).push(i); });
      var allOpen = STAGES.every(function (x) { return stageOpen[x]; });
      html += '<div class="partsbar"><span>חלקי המבנה</span><button class="linkbtn" id="partsall">' + (allOpen ? "כווץ הכול" : "פתח הכול") + '</button></div>';
      STAGES.concat([""]).forEach(function (stg) {
        var open = !!stageOpen[stg] && stg !== "";
        if (stg === "" && !byStage[""].length) return;
        html += '<div class="part' + (open ? " open" : "") + '" data-stage="' + esc(stg) + '">' +
          '<div class="parthead"><span class="arr">' + (open ? "▾" : "◂") + '</span> ' + (stg || "לא שויך") + '</div>';
        if (open || stg === "") {
          if (!byStage[stg].length) html += '<div class="stdrop">גרור לכאן סצנה מהרשימה</div>';
          html += byStage[stg].map(function (i) {
            var sc = scenes[i];
            var sumPart = sumEdit === i
              ? '<textarea class="srta" data-i="' + i + '" rows="2">' + esc(sc.s || "") + '</textarea>'
              : (sc.s ? '<div class="srsum" data-i="' + i + '">' + esc(sc.s) + '</div>' : '<div class="srsum srempty" data-i="' + i + '">לחץ כדי לכתוב תקציר</div>');
            var mkc = sc.m ? markById(sc.m) : null;
            return '<div class="strow' + (mkc ? " marked" : "") + '" draggable="true" data-i="' + i + '"' + (mkc ? ' style="border-inline-start:6px solid ' + mkc.c + '"' : "") + '>' +
              '<span class="scask" data-sn="' + (i + 1) + '" title="שאל את Claude רק על הסצנה הזו">✳</span>' +
              '<span class="srnum">' + (i + 1) + '</span><span class="srhead">' + esc(sc.h) + '</span>' +
              '<button class="dot srdot' + (mkc ? "" : " empty") + '" data-i="' + i + '" title="' + (mkc ? esc(mkc.n) : "צבע לסצנה") + '"' + (mkc ? ' style="background:' + mkc.c + '"' : "") + '></button>' +
              sumPart +
              (picking === i ? '<div class="markpick">' + marks.map(function (m) {
                return '<button class="pick' + (sc.m === m.id ? " on" : "") + '" data-m="' + esc(m.id) + '" style="background:' + m.c + '">' + esc(m.n) + '</button>';
              }).join("") + '<button class="pick none" data-m="">ללא</button></div>' : '') + '</div>';
          }).join("");
        }
        html += '</div>';
      });
    }
    if (view === "struct") {
      // the scenes already show inside the parts above, so the old sequence list is not repeated here
      var seqs = [], n = 0;
      seqs.forEach(function (q) {
        var items = q.items.filter(visible);
        if (q.start >= 0) {
          n++;
          var col = collapsed[q.start];
          html += '<div class="seq' + (col ? " col" : "") + (q.items.indexOf(curScene) >= 0 ? " cur" : "") + '" data-start="' + q.start + '">' +
            '<span class="arr">' + (col ? "◂" : "▾") + '</span> ' + n + '. ' + esc(q.title) +
            '<span class="scount">' + q.items.length + '</span></div>';
          if (col) return;
        } else if (hasSeq && items.length) {
          html += '<div class="seq none">לפני הסיקוונס הראשון</div>';
        }
        items.forEach(function (i) { html += sceneHtml(i); });
      });
    } else {
      scenes.forEach(function (s, i) { if (visible(i)) html += sceneHtml(i); });
    }
    list.innerHTML = html;
  }

  // the selected text, kept up to date by Word, so the ✳ button copies in the same click
  var selCache = "", selWatch = false;
  function askSelection(btn) {
    var t = (selCache || "").replace(/\r/g, "\n").trim();
    var flash = function (txt, ms) { var old = btn.textContent; btn.textContent = txt; btn.classList.add("wide"); setTimeout(function () { btn.textContent = old; btn.classList.remove("wide"); }, ms); };
    if (!t) { flash("סמן קודם טקסט", 1800); return; }
    var msg = SKILL_LINE + "\n\n" + "ענה רק על הקטע הבא מתוך התסריט. אל תקרא את שאר המסמך ואל תשנה אותו. ענה בצ'אט בלבד, קצר וממוקד.\nהקטע:\n«" + t + "»\nהשאלה שלי: ";
    var done = function () { flash("הועתק ✓", 1500); };
    try { if (navigator.clipboard && navigator.clipboard.writeText) { navigator.clipboard.writeText(msg).then(done, function () { fallbackCopy(msg); done(); }); return; } } catch (er) {}
    fallbackCopy(msg); done();
  }
  function render() {
    if (!selWatch && W.watchSelection) { selWatch = true; W.watchSelection(function (t) { selCache = t; }); }
    document.body.classList.toggle("noheader", view === "notes" || view === "compare" || view === "todo" || view === "feedback" || view === "rewrite" || view === "beats" || view === "chars" || view === "acts" || view === "sugs" || view === "talk" || view === "motifs");
    renderBar();
    renderPlotBar();
    var hideBars = view === "changes" || view === "tools" || view === "compare" || view === "notes" || view === "todo" || view === "feedback" || view === "rewrite" || view === "answers" || view === "beats" || view === "chars" || view === "acts" || view === "sugs" || view === "talk" || view === "motifs";
    $("markbar").hidden = hideBars;
    if (hideBars) $("plotbar").hidden = true;
    renderList();
  }

  function markCurrent(i) {
    if (i === curScene) return;
    curScene = i;
    Array.prototype.forEach.call(document.querySelectorAll(".scene"), function (el) {
      el.classList.toggle("cur", +el.dataset.i === i);
    });
    Array.prototype.forEach.call(document.querySelectorAll(".seq[data-start]"), function (el) {
      var q = sequences().filter(function (x) { return x.start === +el.dataset.start; })[0];
      el.classList.toggle("cur", !!q && q.items.indexOf(i) >= 0);
    });
    var el = document.querySelector('.scene[data-i="' + i + '"]');
    if (el && editing < 0) {
      if (el.scrollIntoViewIfNeeded) el.scrollIntoViewIfNeeded(false); else el.scrollIntoView({ block: "nearest" });
    }
  }

  // ---------- actions
  function addPlot(name) {
    name = name.trim();
    if (!name) return null;
    for (var i = 0; i < plots.length; i++) if (plots[i].n === name) return plots[i];
    var p = { id: "p" + Date.now().toString(36) + Math.floor(Math.random() * 99), n: name, c: COLORS[plots.length % COLORS.length] };
    plots.push(p);
    return p;
  }

  function moveScene(from, to) {
    // to = index the scene should sit before (scenes.length = end)
    if (to === from || to === from + 1 || busy) return;
    var rec = scenes[from];
    if (rec.q && scenes[from + 1] && !scenes[from + 1].q) { scenes[from + 1].q = rec.q; }
    rec.q = "";
    scenes.splice(from, 1);
    var at = to > from ? to - 1 : to;
    scenes.splice(at, 0, rec);
    editing = editing === from ? at : -1;
    persist();
    render();
    busy = true;
    W.moveScene(from, to).then(function () {
      busy = false; sig = "";
      return refreshScenes().then(refreshCursor);
    }).catch(function (e) { busy = false; showErr(e); sig = ""; refreshScenes(); });
  }

  // ---------- events
  function wire() {
    $("bar").addEventListener("click", function (e) {
      var sa = e.target.closest("#selask");
      if (sa) { askSelection(sa); return; }
      if (e.target.closest("#more")) { moreOpen = !moreOpen; dpOpen = false; renderBar(); return; }
      if (e.target.closest("#dpct")) { dpOpen = !dpOpen; moreOpen = false; renderBar(); if (dpOpen && Date.now() - dpAsked > 20000) dpCycle(); return; }
      if (e.target.closest("#dprefresh")) { dp = null; renderBar(); dpCycle(true); return; }
      if (e.target.closest("#dpsave")) {
        e.target.closest("#dpsave").textContent = "שומר…";
        W.sendRequest("force", "").catch(showErr);
        setTimeout(function () { dpOpen = false; dp = null; renderBar(); dpCycle(); }, 6000);
        return;
      }
      var mi = e.target.closest(".moreitem");
      if (mi) {
        var mc = mi.dataset.cmd;
        if (mc === "acts") { moreOpen = false; view = "acts"; lsSet("view", "struct"); editing = -1; render(); return; }
        mi.querySelector("span").textContent = "נשלח… (עד 2 שניות)";
        W.sendRequest(mc, "").catch(showErr);
        setTimeout(function () { moreOpen = false; renderBar(); }, 1200);
        return;
      }
      if (e.target.closest("#barfold")) {
        var cmp = !document.body.classList.contains("compact");
        document.body.classList.toggle("compact", cmp); lsSet("compact", cmp ? "1" : "");
        renderBar(); return;
      }
      var gg = e.target.closest("[data-group]");
      if (gg) {
        var grp = GROUPS.filter(function (x) { return x.g === gg.dataset.group; })[0];
        var last = lastSub[grp.g];
        var pick = grp.subs.filter(function (sv) { return sv[0] === last; }).length ? last : grp.subs[0][0];
        if ((view === "notes" || view === "compare") && pick !== "compare") { markOff(); cardEdit = false; cardMode = false; }
        view = pick; lsSet("view", view); editing = -1; render();
        if (view === "changes") { refreshChanges().then(function () { if (!chg || !chg.last) W.sendRequest && W.sendRequest("info", ""); }); }
        if (view === "notes" || view === "compare") { refreshNotes(); }
        return;
      }
      var v = e.target.closest("[data-view]");
      if (v) {
        if ((view === "notes" || view === "compare") && v.dataset.view !== "compare") { markOff(); cardEdit = false; cardMode = false; }
        view = v.dataset.view; lastSub[groupOf(view)] = view; lsSet("view", view); editing = -1; render();
        if (view === "changes") { refreshChanges().then(function () { if (!chg || !chg.last) W.sendRequest && W.sendRequest("info", ""); }); }
        if (view === "notes" || view === "compare") { refreshNotes(); }
        return;
      }
      if (e.target.closest("#refresh")) { sig = ""; refreshScenes(true).then(refreshCursor); return; }
      if (e.target.closest("#fold")) {
        var all = allCollapsed();
        collapsed = {};
        if (!all) sequences().forEach(function (q) { if (q.start >= 0) collapsed[q.start] = true; });
        render();
      }
    });
    $("bar").addEventListener("change", function (e) {
      if (e.target.id === "showsyn") { showSyn = e.target.checked; lsSet("showSyn", showSyn ? "1" : "0"); renderList(); }
    });

    var mb = $("markbar");
    mb.addEventListener("click", function (e) {
      var f = e.target.closest("[data-mfilter]");
      if (f) { mfilter = mfilter === f.dataset.mfilter ? null : f.dataset.mfilter; editing = -1; render(); return; }
      if (e.target.closest("#clearm")) { e.preventDefault(); mfilter = null; render(); return; }
      if (e.target.closest("#mmanage")) { mmanage = !mmanage; renderMarkBar(); return; }
      var sw = e.target.closest(".mswatch");
      if (sw) {
        var m = markById(sw.closest(".mrow").dataset.mid);
        m.c = COLORS[(COLORS.indexOf(m.c) + 1) % COLORS.length];
        persist(); render(); return;
      }
      var del = e.target.closest(".mmdel");
      if (del) {
        var id = del.closest(".mrow").dataset.mid, mm = markById(id);
        if (!confirm('למחוק את הצבע "' + mm.n + '"? הוא יוסר מכל הסצנות.')) return;
        marks = marks.filter(function (x) { return x.id !== id; });
        scenes.forEach(function (s) { if (s.m === id) s.m = ""; });
        if (mfilter === id) mfilter = null;
        persist(); render();
      }
    });
    mb.addEventListener("change", function (e) {
      if (e.target.classList.contains("mmname") && e.target.value.trim()) {
        markById(e.target.closest(".mrow").dataset.mid).n = e.target.value.trim(); persist(); render();
      }
    });
    mb.addEventListener("keydown", function (e) {
      if (e.target.classList.contains("mnew") && e.key === "Enter" && e.target.value.trim()) {
        marks.push({ id: "m" + Date.now().toString(36), n: e.target.value.trim(), c: COLORS[marks.length % COLORS.length] });
        persist(); render();
        var nn = document.querySelector(".mnew"); if (nn) nn.focus();
      }
    });

    var pb = $("plotbar");
    pb.addEventListener("click", function (e) {
      var f = e.target.closest("[data-filter]");
      if (f) { filter = filter === f.dataset.filter ? null : f.dataset.filter; editing = -1; render(); return; }
      if (e.target.closest("#clearf")) { e.preventDefault(); filter = null; render(); return; }
      if (e.target.closest("#manage")) { manage = !manage; renderPlotBar(); return; }
      var sw = e.target.closest(".swatch");
      if (sw) {
        var p = plotById(sw.closest(".mrow").dataset.id);
        p.c = COLORS[(COLORS.indexOf(p.c) + 1) % COLORS.length];
        persist(); render(); return;
      }
      var del = e.target.closest(".mdel");
      if (del) {
        var id = del.closest(".mrow").dataset.id, pl = plotById(id);
        if (!confirm('למחוק את העלילה "' + pl.n + '"? היא תוסר מכל הסצנות.')) return;
        plots = plots.filter(function (x) { return x.id !== id; });
        scenes.forEach(function (s) { s.p = s.p.filter(function (x) { return x !== id; }); });
        if (filter === id) filter = null;
        persist(); render();
      }
    });
    pb.addEventListener("change", function (e) {
      if (e.target.classList.contains("mname")) {
        var p = plotById(e.target.closest(".mrow").dataset.id);
        if (e.target.value.trim()) { p.n = e.target.value.trim(); persist(); renderList(); }
      }
    });

    var list = $("scenes");
    list.addEventListener("input", function (e) { if (e.target.id === "todoin") todoDraft = e.target.value; });
    list.addEventListener("keydown", function (e) { if (e.target.id === "todoin" && e.key === "Enter") { todoDraft = e.target.value; todoAdd(); } });
    list.addEventListener("dragstart", function (e) {
      var r = e.target.closest && e.target.closest(".strow");
      if (r) { dragI = +r.dataset.i; try { e.dataTransfer.setData("text/plain", String(dragI)); } catch (x) {} }
  });
  list.addEventListener("focusout", function (e) {
      if (!e.target.classList || !e.target.classList.contains("srta")) return;
      var i = +e.target.dataset.i;
      if (scenes[i] && scenes[i].s !== e.target.value) { scenes[i].s = e.target.value.replace(/\n/g, " ").trim(); persist(); }
      sumEdit = -1; renderList();
    });
  list.addEventListener("change", function (e) {
      if (e.target.id === "fltsrc") { flt.src = e.target.value; fbSrcRen = false; localStorage.setItem("fbsrc", flt.src); renderList(); return; }
      if (e.target.id === "fltch" || e.target.id === "fltst") {
        flt[e.target.id === "fltch" ? "ch" : "st"] = e.target.value;
        renderList(); return;
      }
      var tc = e.target.classList || { contains: function () { return false; } };
      if (tc.contains("ptta")) {
        var pi = +e.target.dataset.i, pv = e.target.value.trim();
        if (todos && todos[pi] && pv && pv !== todos[pi].text) { todos[pi].text = pv; saveTodos(); }
        return;
      }
      if (tc.contains("todoch")) { todos[+e.target.dataset.i].ch = e.target.value.split(",").map(function (x) { return x.trim(); }).filter(Boolean).join(", "); saveTodos(); return; }
      if (tc.contains("todopt")) { todos[+e.target.dataset.i].pt = e.target.value; saveTodos(); return; }
      if (tc.contains("fbch")) { fbItems[+e.target.dataset.i].ch = e.target.value.split(",").map(function (x) { return x.trim(); }).filter(Boolean).join(", "); saveFeedback(); return; }
      if (tc.contains("fbpt")) { fbItems[+e.target.dataset.i].pt = e.target.value; saveFeedback(); return; }
      if (!tc.contains("fbta")) return;
      var fi2 = +e.target.dataset.i, nv = e.target.value.trim();
      if (fbItems && fbItems[fi2] && nv && nv !== fbItems[fi2].text.replace(/^\s*\[[^\]]+\]\s*/, "")) { fbItems[fi2].cat = fbCatName(fbItems[fi2]); fbItems[fi2].text = nv; saveFeedback(); }
  });
  list.addEventListener("keydown", function (e) {
      if (e.target.classList && e.target.classList.contains("fbta") && e.key === "Enter" && !e.shiftKey) { e.preventDefault(); e.target.blur(); return; }
      if (e.target.classList && e.target.classList.contains("srta") && e.key === "Enter" && !e.shiftKey) { e.preventDefault(); e.target.blur(); }
  });
  list.addEventListener("dragover", function (e) { if (e.target.closest && e.target.closest(".part")) e.preventDefault(); });
  list.addEventListener("drop", function (e) {
      var st = e.target.closest && e.target.closest(".part");
      if (!st || dragI < 0) return;
      e.preventDefault();
      var stg = st.dataset.stage;
      if (scenes[dragI]) { scenes[dragI].st = stg; persist(); }
      dragI = -1; renderList();
  });
  list.addEventListener("click", function (e) {
      if (e.target.closest("#partsall")) {
        var allNow = STAGES.every(function (x) { return stageOpen[x]; });
        STAGES.forEach(function (x) { stageOpen[x] = !allNow; });
        renderList(); return;
      }
      var ph = e.target.closest(".parthead");
      if (ph) { var pg = ph.parentNode.dataset.stage; stageOpen[pg] = !stageOpen[pg]; renderList(); return; }
      var sed = e.target.closest(".srsum");
      if (sed) { sumEdit = +sed.dataset.i; renderList(); var ta = document.querySelector('.srta[data-i="' + sumEdit + '"]'); if (ta) ta.focus(); return; }
      var sr = e.target.closest(".strow");
      if (sr && !e.target.closest("button") && !e.target.closest("textarea")) { W.goToScene(+sr.dataset.i).catch(showErr); return; }
      if (e.target.closest("#sumcopy")) {
        var lines = scenes.map(function (sc, i) { return "סצנה " + (i + 1) + ": " + sc.h; }).join("\n");
        copyAndFlash(e.target.closest("#sumcopy"), "כתוב לכל סצנה בתסריט משפט אחד בזמן הווה, על מה קורה בה. אל תשנה את המסמך. החזר רק רשימה, שורה לכל סצנה, בפורמט: \"סצנה N: המשפט\"\n\nהסצנות:\n" + lines);
        return;
      }
      if (e.target.closest("#sumapply")) {
        var raw = ($("sumpaste").value || ""), done = 0, skipped = 0, miss = 0;
        raw.split("\n").forEach(function (ln) {
          var m = ln.match(/^\s*(?:סצנה\s*)?(\d+)\s*[:.)\-–]\s*(.+)$/);
          if (!m) return;
          var k = +m[1] - 1, txt = m[2].trim();
          if (!scenes[k]) { miss++; return; }
          if (scenes[k].s && scenes[k].s.trim()) { skipped++; return; }
          scenes[k].s = txt; done++;
        });
        if (done) persist();
        $("sumres").textContent = "הוכנסו " + done + (skipped ? ", דולגו " + skipped + " שכבר יש להן תקציר" : "") + (miss ? ", " + miss + " לא נמצאו" : "");
        renderList();
        return;
      }
      var ask = e.target.closest(".askclaude");
      if (ask) {
        var sc = scenes[+ask.dataset.i];
        if (sc) {
          var plotNames = plots.filter(function (p) { return sc.p.indexOf(p.id) >= 0; }).map(function (p) { return p.n; }).join(", ");
          copyAndFlash(ask, "שאלה על סצנה בתסריט (אל תשנה את המסמך):\nסצנה: " + sc.h + "\nמה קורה: " + (sc.s || "(עדיין אין תקציר)") + (plotNames ? "\nעלילות: " + plotNames : "") +
            "\n\nתן לי 3 אפשרויות לחזק או לשנות את הסצנה הזו, כל אחת במשפט אחד עם הסבר קצר ומה היא משנה. אל תכתוב הצעות בפורמט של תיקון בתסריט, רק את האפשרויות.");
        }
        return;
      }
      var askF = e.target.closest(".askclaude-fb");
      if (askF) {
        var ft = fbItems[+askF.dataset.i];
        copyAndFlash(askF, "פריט מסיכום השיחה עם המרצה (אל תשנה את המסמך):\n" + (ft.text || "") + (ft.sn ? "\nסצנה " + ft.sn : "") + (ft.ch ? "\nדמות: " + ft.ch : "") + (fltStageOf(ft) || ft.pt ? "\nחלק: " + (stNorm(ft.pt) || fltStageOf(ft)) : "") +
          "\n\nעזור לי לחשוב על זה. אם צריך תיקון בתסריט, כתוב אותו בפורמט ההצעה הרגיל. אל תשנה את המסמך.");
        return;
      }
      var askT = e.target.closest(".askclaude-todo");
      if (askT) {
        var tt2 = todos[+askT.dataset.i];
        copyAndFlash(askT, "מחשבה מהרשימה שלי על התסריט:\n" + tt2.text + (tt2.scene ? "\nסצנה: " + tt2.scene : "") +
          "\n\nעזור לי לחשוב על זה. אם צריך תיקון בתסריט, כתוב אותו בפורמט ההצעה הרגיל. אל תשנה את המסמך.");
        return;
      }
      if (e.target.closest("#fltcolbtn")) { colOpen = !colOpen; renderList(); return; }
      if (e.target.closest("#fltparts")) { partsOpen = !partsOpen; renderList(); return; }
      var flg = e.target.closest(".fbleg");
      if (flg) { var lc = flg.dataset.c; flt.c = flt.c === lc ? "" : lc; renderList(); return; }
      var fcolB = e.target.closest(".fltcol");
      if (fcolB) { flt.c = fcolB.dataset.c || ""; colOpen = false; renderList(); return; }
      if (view === "answers") {
        if (e.target.closest("#ansAdd")) {
          var at = ($("ansTitle").value || "").trim(), ab = ($("ansBody").value || "").trim();
          if (!ab) return;
          ansItems.push({ title: at || ab.slice(0, 40), body: ab, date: new Date().toISOString().slice(0, 10) });
          ansTitle = ""; ansBody = ""; ansOpen = -1; saveAnswers(); renderList(); return;
        }
        var ad = e.target.closest(".ansdel");
        if (ad) { ansItems.splice(+ad.dataset.i, 1); saveAnswers(); renderList(); return; }
        var ao = e.target.closest(".ansopen");
        if (ao) { var aoi = +ao.dataset.i; ansOpen = ansOpen === aoi ? -1 : aoi; renderList(); return; }
        return;
      }
      if (view === "feedback" || (view === "todo" && e.target.closest("#colR"))) {
        var fl = $("colR") || list;
        if (e.target.closest("#fbopen")) {
          W.sendRequest("copyfb", "").then(function () { $("fbopened").textContent = "הסיכום הועתק. הדבק אותו בצ'אט של Claude עם הבקשה"; }).catch(showErr);
          return;
        }
        if (e.target.closest("#fbpasteok")) {
          var fn = 0, fsrc = "";
          ($("fbpaste").value || "").split("\n").forEach(function (ln) {
            var t = ln.trim(); if (!t) return;
            t = t.replace(/^[-•*]\s*/, "");
            var srcm = t.match(/^\**\s*מקור:\s*(.+?)\s*\**$/);
            if (srcm) { fsrc = srcm[1].replace(/\.$/, "").trim(); return; }
            var sm = t.match(/סצנ(?:ה|ות)\s*(\d+)/);
            var sn = sm ? +sm[1] : 0;
            var chm = t.match(/דמות:\s*([^|]+)/), ptm = t.match(/חלק:\s*([^|]+)/), qm = t.match(/ציטוט:\s*([^|]+)/);
            var qq = qm ? qm[1].trim().replace(/^["”“']+|["”“']+$/g, "") : "";
            t = t.replace(/\|?\s*ציטוט:[^|]*/g, "").trim();
            var ch = chm ? chm[1].trim() : "", pt = ptm ? ptm[1].trim() : "";
            var clean = sm ? t.replace(/^סצנ(?:ה|ות)[^:\[]*:\s*/, "").trim() : t;
            clean = clean.replace(/\|?\s*דמות:[^|]*/g, "").replace(/\|?\s*חלק:[^|]*/g, "").trim();
            var catm = (clean || t).match(/\[([^\]]+)\]/);
            var cat = catm ? catm[1].trim() : "";
            var body = (clean || t).replace(/\[[^\]]+\]\s*/, "").trim();
            fbItems.push({ text: body || clean || t, done: false, sn: sn, cat: cat, ch: ch, pt: STAGES.indexOf(stNorm(pt)) >= 0 ? stNorm(pt) : "", src: fsrc, q: qq }); fn++;
          });
          fbPaste = "";
          if (fn) saveFeedback();
          $("fbres").textContent = fn ? "נוספו " + fn + " פריטים" : "אין מה להוסיף";
          if (fn) renderFeedback(fl);
          return;
        }
        var fc = e.target.closest(".fbcheck");
        if (fc) { var fi = +fc.dataset.i; fbItems[fi].done = !fbItems[fi].done; saveFeedback(); renderFeedback(fl); return; }
        var fcap = e.target.closest(".fbcap");
        if (fcap) { var fci = +fcap.dataset.i; fbMeta = fbMeta === fci ? -1 : fci; renderFeedback(fl); return; }
        var fcur = e.target.closest(".fbcur");
        if (fcur) { var ci2 = +fcur.dataset.i; fbPick = fbPick === ci2 ? -1 : ci2; renderFeedback(fl); return; }
        var fdot = e.target.closest(".fbdot");
        var fcat = e.target.closest(".fbcatbtn");
        if (fcat) { var dci = +fcat.dataset.i; fbItems[dci].cat = fcat.dataset.cat || ""; fbPick = -1; saveFeedback(); renderFeedback(fl); return; }
        if (fdot) { var di = +fdot.dataset.i; fbItems[di].pt = fdot.dataset.s || ""; fbPick = -1; saveFeedback(); renderFeedback(fl); return; }
        var fsc = e.target.closest(".fbscene");
        if (fsc) { W.goToScene(+fsc.dataset.sn - 1).catch(showErr); return; }
        var fdl = e.target.closest(".fbdel");
        if (fdl) { fbItems.splice(+fdl.dataset.i, 1); saveFeedback(); renderFeedback(fl); return; }
        return;
      }
      if (view === "todo" && !e.target.closest("#colR")) {
        if (e.target.closest("#todoadd")) { todoDraft = $("todoin").value; todoAdd(); return; }
        var tcur = e.target.closest(".todocur");
        // a click on the colored strip at the item's edge also opens the color choice
        var tstrip = e.target.classList && e.target.classList.contains("todoitem") ? e.target : null;
        if (tstrip) {
          var rr = tstrip.getBoundingClientRect(), rtl = getComputedStyle(tstrip).direction === "rtl";
          if (rtl ? e.clientX >= rr.right - 12 : e.clientX <= rr.left + 12) { var tsi = +tstrip.dataset.i; todoPick = todoPick === tsi ? -1 : tsi; renderTodo(list); return; }
        }
        if (tcur) { var tci = +tcur.dataset.i; todoPick = todoPick === tci ? -1 : tci; renderTodo(list); return; }
        var tcol = e.target.closest(".todocol");
        if (tcol) { var tcn = +tcol.dataset.i; todos[tcn].pt = tcol.dataset.s || ""; todoPick = -1; saveTodos(); renderTodo(list); return; }
        var tcap = e.target.closest(".todocap");
        if (tcap) { var tcp = +tcap.dataset.i; todoMeta = todoMeta === tcp ? -1 : tcp; renderTodo(list); return; }
        var tk = e.target.closest(".todocheck");
        if (tk) { var ti = +tk.dataset.i; todos[ti].done = !todos[ti].done; saveTodos(); renderList(); return; }
        var td = e.target.closest(".tododel");
        if (td) { todos.splice(+td.dataset.i, 1); saveTodos(); renderList(); return; }
        var tl = e.target.closest(".todolinkbtn");
        if (tl) { todoLinking = todoLinking === tl.dataset.i ? "" : tl.dataset.i; renderList(); return; }
        var tok = e.target.closest("#todolinkok");
        if (tok) {
          var ti2 = +tok.dataset.i;
          W.currentSceneTitle().then(function (sc) {
            if (sc) { todos[ti2].scene = sc; saveTodos(); }
            todoLinking = ""; renderList();
          }).catch(showErr);
          return;
        }
        var tsc = e.target.closest(".todoscene");
        if (tsc) { W.gotoHeading(todos[+tsc.dataset.i].scene).catch(showErr); return; }
        return;
      }
      if ((view === "notes" || view === "compare") && e.target.closest("#notesfold")) { notesFolded = !notesFolded; lsSet("notesFold", notesFolded ? "1" : ""); renderList(); return; }
      if ((view === "notes" || view === "compare") && !e.target.closest(".toolbtn, #smartcopy")) {
        if (e.target.id === "notedone") { showDone = e.target.checked; renderList(); return; }
        if (e.target.closest("#delcmpno")) { delCmpPending = false; clearTimeout(delCmpT); renderList(); return; }
        if (e.target.closest("#delcmp")) {
          // first click asks, second click deletes; the question goes away by itself after a few seconds
          clearTimeout(delCmpT);
          if (!delCmpPending) { delCmpPending = true; renderList(); delCmpT = setTimeout(function () { delCmpPending = false; renderList(); }, 6000); return; }
          delCmpPending = false;
          markOff().then(function () { cardMode = false; cardEdit = false; return W.deleteCompareNotes(); })
            .then(function (k) { cardMsg = ""; return refreshNotes().then(function () { renderList(); var st = document.querySelector(".chgctl .chgstat"); if (st) st.textContent = "נמחקו " + k.done + " הערות השוואה" + (k.failed ? ", " + k.failed + " לא נמחקו (אפשר למחוק אותן ב-Word: קליק ימני על ההערה ← מחק)" : "") + "."; }); })
            .catch(showErr);
          return;
        }
        if (e.target.closest("#instrsend")) { walkOpen = walkOpen === "instr" ? false : "instr"; renderList(); return; }
        if (e.target.closest("#instropen")) { instrOpen = true; cardMsg = ""; renderList(); var it = $("instrtext"); if (it) it.focus(); return; }
        if (e.target.closest("#instrcancel")) { instrOpen = false; renderList(); return; }
        if (e.target.closest("#keepscr")) {
          var kid = noteSel, snK = snapOrder();
          var kn = (notes || []).filter(function (x) { return x.id === kid; })[0];
          markOff().then(function () { return W.replyNote(kid, "טופל – התסריט נשאר. לעדכן את הסינופסיס: " + (kn ? kn.text.replace(/^השוואה:\s*/, "") : "")); }).then(function () { return W.resolveNote(kid, true); })
            .then(refreshNotes).then(function () { advanceAfter(snK); }).catch(showErr);
          return;
        }
        if (e.target.closest("#dosug")) {
          var did = noteSel, snD = snapOrder();
          cardMsg = "שומר…"; renderList();
          W.replyNote(did, "הוראה: תתאים את התסריט למה שכתוב בסינופסיס בנקודה הזו. כתוב את זה כפעולות שאפשר להכניס (במקום/יבוא, מחק, מחק פסקה, אחרי + שורות עם סגנון), או כ\"החלף סצנה:\" אם צריך שכתוב של כל הסצנה.")
            .then(function () { cardMsg = ""; return refreshNotes().then(function () { advanceAfter(snD); }); })
            .catch(function (er) { noteFail(er, snD); });
          return;
        }
        if (e.target.closest("#instrsave")) {
          var txt = ($("instrtext").value || "").trim(), iid = noteSel, snI = snapOrder();
          if (!txt) { cardMsg = "כתוב הוראה לפני השמירה."; instrOpen = false; renderList(); return; }
          instrOpen = false; cardMsg = "שומר…"; renderList();
          W.replyNote(iid, "הוראה: " + txt.replace(/\s*\n\s*/g, " ")).then(function () {
            cardMsg = "";
            return refreshNotes().then(function () { advanceAfter(snI); });
          }).catch(function (er) { noteFail(er, snI); });
          return;
        }
        if (e.target.closest("#doneok")) {
          var dn = doneNote; if (!dn) return;
          doneNote = null; cardMsg = "";
          markOff().then(function () { return W.resolveNote(dn.id, true); }).then(refreshNotes).then(function () { advanceAfter(dn.snap); }).catch(showErr);
          return;
        }
        if (e.target.closest("#donefix")) {
          var df = doneNote; if (!df) return;
          cardMsg = "מחזיר את הטקסט…"; renderList();
          W.undoSuggestion(df.undo || []).then(function () { cardMsg = ""; }, function (er) { cardMsg = (er && er.message ? er.message : String(er)); })
            .then(function () { return markOff(); }).then(function () {
              doneNote = null; noteSel = df.id; instrOpen = true; renderList();
              var it2 = $("instrtext"); if (it2) it2.focus();
            });
          return;
        }
        var wj = e.target.closest(".warnjump");
        if (wj) {
          var q = wj.dataset.quote || "", scn = +wj.dataset.scene || 0, co2 = openCmp();
          var hit = q ? co2.filter(function (n) { var w = (n.where || "").slice(0, 30); return w && (q.indexOf(w) >= 0 || (n.where || "").indexOf(q.slice(0, 30)) >= 0); })[0] : null;
          if (!hit && scn) hit = co2.filter(function (n) { return n.scene === scn && n.id !== noteSel; })[0];
          if (hit) { selectNote(hit.id, true); return; }
          if (q) { W.markFind(q).catch(showErr); return; }
          if (scn) { W.goToScene(scn - 1).catch(showErr); cardMsg = "אין הערה פתוחה בסצנה " + scn + ". קפצתי לכותרת הסצנה."; renderList(); }
          return;
        }
        var fd = e.target.closest(".findable");
        if (fd) {
          W.markFind(fd.dataset.find).then(function (found) { if (!found) { cardMsg = "הקטע לא נמצא בתסריט."; renderList(); } }).catch(showErr);
          return;
        }
        if (e.target.closest("#cardstart")) {
          cardMode = true; walkOpen = false;
          var co0 = openCmp(), withS = co0.filter(function (n) { return !!sugRaw(n); });
          var startId = co0.map(function (n) { return n.id; }).indexOf(noteSel) >= 0 ? noteSel : (withS[0] || co0[0]).id;
          selectNote(startId, true); return;
        }
        if (e.target.closest("#cardrestart")) { roundDone = false; var co1 = openCmp(); if (co1.length) selectNote(co1[0].id, true); return; }
        if (e.target.closest("#cardlist")) { doneNote = null; roundDone = false; cardMode = false; cardEdit = false; markOff(); renderList(); return; }
        if (e.target.closest("#cmtview")) { cmtShow = !cmtShow; renderList(); W.sendRequest("comments", cmtShow ? "show" : "hide").catch(showErr); return; }
        if (e.target.closest("#walkshow")) { walkOpen = walkOpen === "walk" ? false : "walk"; renderList(); return; }
        if (e.target.closest("#prepshow")) { walkOpen = walkOpen === "prep" ? false : "prep"; renderList(); return; }
        if (e.target.closest("#walkcopy")) { copyFrom("walktext", "walkcopied"); return; }
        if (e.target.closest("#cmpnext")) { stepCmp(1); return; }
        if (e.target.closest("#cmpprev")) { stepCmp(-1); return; }
        if (e.target.closest("#cardskip")) { stepCmp(1); return; }
        if (e.target.closest("#cardedit")) { cardEdit = true; cardMsg = ""; renderList(); var ct = $("cardtext"); if (ct) ct.focus(); return; }
        if (e.target.closest("#cardcancel")) { cardEdit = false; renderList(); return; }
        if (e.target.closest("#cardsave")) {
          // the edited text is saved as a new "הצעה:" reply, so the card (and Claude) use it from now on; nothing goes into the script yet
          var sid = noteSel, sv = ($("cardtext") ? $("cardtext").value : "").trim();
          if (!sid || !sv) return;
          if (!/^הצעה:/.test(sv)) sv = "הצעה:\n" + sv;
          var sgS = parseSug(sv);
          if (!sgS || !sgS.ok) { cardMsg = "העריכה לא בפורמט שאפשר להכניס. תקן אותה, או לחץ \"בטל עריכה\"."; renderList(); return; }
          W.replyNote(sid, sv).then(function () { cardEdit = false; cardMsg = "העריכה נשמרה. אפשר לראות לפני ואחרי, ואז להכניס."; return refreshNotes(); })
            .then(function () { renderList(); }).catch(showErr);
          return;
        }
        if (e.target.closest("#cardok")) {
          var idk = noteSel, snO = snapOrder();
          markOff().then(function () { return W.resolveNote(idk, true); }).then(refreshNotes).then(function () { advanceAfter(snO); }).catch(showErr);
          return;
        }
        if (e.target.closest("#scenebefore")) {
          if (sceneBefore && sceneBefore.id === noteSel) { sceneBefore = null; renderList(); return; }
          var sbId = noteSel;
          W.sceneOfNote(sbId).then(function (r) { sceneBefore = { id: sbId, paras: r.paras }; }, function (er) { sceneBefore = { id: sbId, err: er && er.message ? er.message : String(er) }; })
            .then(function () { renderList(); });
          return;
        }
        if (e.target.closest("#cardins")) {
          var nid = noteSel, snN = snapOrder(), cn = (notes || []).filter(function (x) { return x.id === nid; })[0];
          if (!cn) return;
          var sg2 = parseSug(cardEdit && $("cardtext") ? $("cardtext").value : sugRaw(cn));
          if (!sg2 || !sg2.ok) { cardMsg = "ההצעה לא בפורמט שאפשר להכניס. ערוך אותה או דלג."; renderList(); return; }
          var chk = W.listChangeMarks ? W.listChangeMarks() : Promise.resolve(null);
          chk.then(function (m) {
            if (m && m.length) { cardMsg = "מוצגים סימוני שינויים מול דראפט. קודם לחץ \"הסתר\" בלשונית שינויים."; renderList(); return; }
            cardMsg = "מכניס…"; renderList();
            return markOff().then(function () { return sg2.scene ? W.replaceScene(nid, sg2.ops[0]) : W.applySuggestion(nid, sg2); }).then(function (undo) {
              sceneBefore = null;
              cardEdit = false; cardMsg = "";
              doneNote = { id: nid, text: cn.text, where: cn.where, snap: snN, undo: undo };
              return refreshNotes().then(function () { renderList(); });
            }).catch(function (er) { cardMsg = "לא הוכנס: " + (er && er.message ? er.message : er); renderList(); });
          });
          return;
        }
        var ok = e.target.closest(".noteok");
        if (ok) {
          var nn = (notes || []).filter(function (x) { return x.id === ok.dataset.id; })[0];
          if (nn) { nn.resolved = !nn.resolved; renderBar(); renderList(); W.resolveNote(nn.id, nn.resolved).then(refreshNotes).catch(showErr); }
          return;
        }
        var ng = e.target.closest(".notego");
        if (ng) {
          var gn = (notes || []).filter(function (x) { return x.id === ng.dataset.id; })[0];
          var isC = !!(gn && isCmp(gn) && !gn.resolved);
          if (isC) cardMode = true;
          selectNote(ng.dataset.id, isC);
        }
        return;
      }
      if (view === "sugs") { sugClick(e); return; }
      if (view === "talk") { talkClick(e); return; }
      if (view === "tools" || view === "compare" || view === "beats" || view === "chars" || view === "acts") {
        if (e.target.closest("#charsnew")) { charsSetupOpen = true; renderList(); return; }
        if (e.target.closest("#charscopy")) { copyFrom("charstext", "charscopied"); return; }
        if (e.target.closest("#charsapply")) { applyChars(); return; }
        if (e.target.closest("#charsclear")) { charsData = []; if (W.saveChars) W.saveChars([]); charsStat = "הניתוח נמחק."; charsSetupOpen = true; renderList(); return; }
        var chh = e.target.closest(".charhead");
        if (chh) { charOpen[chh.dataset.n] = !charOpen[chh.dataset.n]; renderList(); return; }
        var chs = e.target.closest(".charsc");
        if (chs) { var scn = scenes[+chs.dataset.sn - 1]; if (scn && scn.h) W.gotoHeading(scn.h).catch(showErr); return; }
        if (e.target.closest("#smartcopy")) { copyFrom("smarttext", "smartcopied"); return; }
        if (e.target.closest("#smartrebuild")) { loadBundle(0); return; }
        if (e.target.closest("#beatscopy")) { copyFrom("beatstext", "beatscopied"); return; }
        if (e.target.closest("#beatsapply")) { applyBeats(); return; }
        if (e.target.closest("#beatsclear")) {
          W.beatClear().then(function () { beatsList = []; if (W.saveBeats) W.saveBeats([]); beatsStat = "הביטים נוקו."; beatsSetupOpen = true; renderList(); }).catch(showErr);
          return;
        }
        if (e.target.closest("#beatsall") || e.target.closest("#beatsnone")) {
          var allOn = !!e.target.closest("#beatsall");
          scenes.forEach(function (s, i) { beatSel[i] = allOn; });
          document.querySelectorAll(".beatcb").forEach(function (cb) { cb.checked = allOn; });
          refreshPrompts();
          return;
        }
        if (e.target.closest("#beatsnew")) { beatsSetupOpen = true; renderList(); return; }
        if (e.target.closest("#actsnew")) { actsSetupOpen = true; renderList(); return; }
        if (e.target.closest("#actscopy")) { copyFrom("actstext", "actscopied"); return; }
        if (e.target.closest("#actsapply")) { applyActs(); return; }
        if (e.target.closest("#actsclear")) {
          W.actClear().then(function () { actsData = { map: {}, chars: [], miss: 0 }; if (W.saveActs) W.saveActs(actsData); actsStat = "הפעולות נוקו."; actsSetupOpen = true; renderList(); }).catch(showErr);
          return;
        }
        var bi = e.target.closest(".beatitem");
        if (bi) { var bb = beatsList && beatsList[+bi.dataset.k]; if (bb && bb.bm) W.gotoMark(bb.bm).catch(showErr); return; }
        if (e.target.closest("#beatsfold")) { beatsPickOpen = !beatsPickOpen; renderList(); return; }
        if (e.target.classList && e.target.classList.contains("beatcb")) {
          beatSel[+e.target.dataset.i] = e.target.checked;
          refreshPrompts();
          return;
        }
        var tb = e.target.closest(".toolbtn");
        if (tb && tb.dataset.cmd === "beats") { beatsOpen = !beatsOpen; if (beatsOpen) actsOpen = false; renderList(); return; }
        if (tb && tb.dataset.cmd === "acts") { actsOpen = !actsOpen; if (actsOpen) beatsOpen = false; renderList(); return; }
        if (tb) {
          if (tb.dataset.cmd === "smart_s2t") { smartPrompt = "s2t"; setTimeout(function () { loadBundle(10); }, 2500); }
          else if (tb.dataset.cmd === "smart_t2s") smartPrompt = "t2s";
          else if (tb.dataset.cmd === "smartclear") smartPrompt = "";
          toolPending = tb.dataset.cmd; renderList();
          W.sendRequest(tb.dataset.cmd, "").catch(showErr);
          setTimeout(function () { toolPending = ""; if (view === "tools" || view === "compare") renderList(); }, 2500);
        }
        return;
      }
      if (view === "changes") {
        if (e.target.closest("#chgshow")) { var n = +$("chgdraft").value; if (n) chgRequest("compare", String(n)); return; }
        if (e.target.closest("#chghide")) { chgRequest("hide"); return; }
        var goK = function (k) {
          if (!marks2 || !marks2.length) return false;
          markIdx = ((k - 1 + marks2.length) % marks2.length) + 1;
          W.gotoMark(marks2[markIdx - 1].name).catch(showErr);
          renderList();
          var el = document.querySelector('.chgitem[data-k="' + markIdx + '"]');
          if (el && el.scrollIntoViewIfNeeded) el.scrollIntoViewIfNeeded(false);
          return true;
        };
        if (e.target.closest("#chgnext")) { if (!goK(markIdx + 1)) W.sendRequest("next", ""); return; }
        if (e.target.closest("#chgprev")) { if (!goK(markIdx ? markIdx - 1 : (marks2 ? marks2.length : 0))) W.sendRequest("prev", ""); return; }
        var ci = e.target.closest(".chgitem");
        if (ci) {
          if (ci.dataset.name) { goK(+ci.dataset.k); }
          else W.sendRequest("goto", ci.dataset.pos);
        }
        return;
      }
      var go = e.target.closest(".go");
      if (go) { var i = +go.dataset.i; markCurrent(i); W.goToScene(i).catch(showErr); return; }
      var dt = e.target.closest(".dot");
      if (dt) { var di = +dt.dataset.i; picking = picking === di ? -1 : di; renderList(); return; }
      var pk = e.target.closest(".pick");
      if (pk && picking >= 0) { scenes[picking].m = pk.dataset.m; picking = -1; persist(); renderPlotBar(); renderList(); return; }
      var tog = e.target.closest(".tog");
      if (tog) { var j = +tog.dataset.i; editing = editing === j ? -1 : j; renderList(); focusEditor(); return; }
      var seq = e.target.closest(".seq[data-start]");
      if (seq) { var st = +seq.dataset.start; collapsed[st] = !collapsed[st]; render(); return; }
      var tp = e.target.closest(".tog-plot");
      if (tp && editing >= 0) {
        var s = scenes[editing], id = tp.dataset.plot, k = s.p.indexOf(id);
        if (k >= 0) s.p.splice(k, 1); else s.p.push(id);
        persist(); renderPlotBar(); tp.classList.toggle("on"); tp.classList.toggle("off"); return;
      }
      var mv = e.target.closest(".mv");
      if (mv && editing >= 0) {
        var d = +mv.dataset.d;
        moveScene(editing, d < 0 ? editing - 1 : editing + 2);
        return;
      }
      if (e.target.closest(".done")) { editing = -1; render(); }
    });
    list.addEventListener("input", function (e) {
      if (editing < 0) return;
      if (e.target.classList.contains("ed")) { scenes[editing].s = e.target.value.replace(/\n/g, " "); debouncePersist(); }
      if (e.target.classList.contains("seqname")) { scenes[editing].q = e.target.value || " "; debouncePersist(); }
    });
    list.addEventListener("change", function (e) {
      if (e.target.id === "chgdraft") { chgSel = +e.target.value; return; }
      if (editing < 0) return;
      if (e.target.classList.contains("isseq")) {
        scenes[editing].q = e.target.checked ? "סיקוונס חדש" : "";
        persist(); renderList();
        var sn = document.querySelector(".seqname"); if (sn) { sn.focus(); sn.select(); }
      }
      if (e.target.classList.contains("seqname")) { scenes[editing].q = e.target.value.trim() || "סיקוונס"; persist(); }
    });
    list.addEventListener("keydown", function (e) {
      if (editing < 0) return;
      if (e.target.classList.contains("newplot") && e.key === "Enter") {
        e.preventDefault();
        var p = addPlot(e.target.value);
        if (p && scenes[editing].p.indexOf(p.id) < 0) scenes[editing].p.push(p.id);
        persist(); renderPlotBar(); renderList();
        var np = document.querySelector(".newplot"); if (np) np.focus();
        return;
      }
      if (e.target.classList.contains("ed") && e.key === "Enter") { e.preventDefault(); persist(); editing = -1; render(); }
      if (e.key === "Escape") { persist(); editing = -1; render(); }
    });
    wireDrag(list);
  }

  var pT;
  function debouncePersist() { clearTimeout(pT); pT = setTimeout(persist, 600); }
  function focusEditor() {
    var ed = document.querySelector(".ed");
    if (ed) { ed.focus(); ed.setSelectionRange(ed.value.length, ed.value.length); }
  }

  // ---------- drag to reorder
  function wireDrag(list) {
    var from = -1, line = null, target = -1;
    list.addEventListener("pointerdown", function (e) {
      var h = e.target.closest(".hd");
      if (!h || filter) return;
      e.preventDefault();
      from = +h.dataset.i;
      h.setPointerCapture(e.pointerId);
      line = document.createElement("div");
      line.className = "dropline";
      list.appendChild(line);
      var row = h.closest(".scene"); row.classList.add("dragging");
    });
    list.addEventListener("pointermove", function (e) {
      if (from < 0) return;
      var rows = Array.prototype.slice.call(list.querySelectorAll(".scene"));
      var lr = list.getBoundingClientRect();
      target = -1;
      for (var k = 0; k < rows.length; k++) {
        var r = rows[k].getBoundingClientRect();
        if (e.clientY < r.top + r.height / 2) { target = +rows[k].dataset.i; line.style.top = (r.top - lr.top + list.scrollTop - 3) + "px"; break; }
      }
      if (target < 0 && rows.length) {
        var lastR = rows[rows.length - 1].getBoundingClientRect();
        target = +rows[rows.length - 1].dataset.i + 1;
        line.style.top = (lastR.bottom - lr.top + list.scrollTop) + "px";
      }
      // autoscroll
      if (e.clientY < lr.top + 30) list.scrollTop -= 12;
      if (e.clientY > lr.bottom - 30) list.scrollTop += 12;
    });
    function end() {
      if (from < 0) return;
      var f = from, t = target;
      from = -1; target = -1;
      if (line) { line.remove(); line = null; }
      var d = list.querySelector(".dragging"); if (d) d.classList.remove("dragging");
      if (t >= 0) moveScene(f, t);
    }
    list.addEventListener("pointerup", end);
    list.addEventListener("pointercancel", function () { target = -1; end(); });
  }

  // ---------- auto brackets for parentheticals
  // When a paragraph turns into "הערת בימוי" (shortcut or button), wrap it in ( ).
  var wrapping = false;
  function pollParen() {
    if (wrapping || busy || !W.curPara) return;
    W.curPara().then(function (c) {
      var prev = lastPara;
      lastPara = c;
      updateLocBox(c);
      if (!prev || c.style !== PAREN || prev.style === PAREN) return;
      var t = c.text.trim();
      var inPlace = prev.text === c.text;           // style changed on the same paragraph
      if (t === "" || (inPlace && (t.charAt(0) !== "(" || t.charAt(t.length - 1) !== ")"))) {
        wrapping = true;
        return W.wrapParen().then(function () {
          return W.curPara().then(function (c2) { lastPara = c2; });
        }).catch(function () {}).then(function () { wrapping = false; });
      }
    }).catch(function () {});
  }

  // ---------- location bank
  var TYPES = ["פנים", "חוץ", "פנים/חוץ"];
  var TIMES = ["יום", "לילה", "בוקר", "צהריים", "אחר הצהריים", "ערב", "שחר"];
  var HEAD_RE = /^(פנים\/חוץ|פנים|חוץ)\.?\s*(.*)$/;

  function parseHead(t) {
    t = (t || "").trim();
    var m = HEAD_RE.exec(t);
    if (!m) return { type: "", loc: t, time: "", hasDash: false };
    var rest = m[2], loc = rest, time = "", dash = false;
    var k = rest.search(/\s[–-]\s?|[–]/);
    if (k >= 0) {
      dash = true;
      loc = rest.slice(0, k);
      time = rest.slice(k).replace(/^\s*[–-]\s*/, "");
    }
    return { type: m[1], loc: loc.trim(), time: time.trim(), hasDash: dash };
  }

  function locBank() {
    var count = {};
    scenes.forEach(function (sc) {
      var p = parseHead(sc.h);
      var l = p.loc.replace(/\s*\(.*\)\s*$/, "").trim();
      if (p.type && l) count[l] = (count[l] || 0) + 1;
    });
    customLocs.forEach(function (l) { if (!(l in count)) count[l] = 0; });
    return Object.keys(count).sort(function (a, b) { return count[b] - count[a] || a.localeCompare(b, "he"); })
      .map(function (l) { return { n: l, c: count[l], custom: customLocs.indexOf(l) >= 0 }; });
  }

  var locSig = "";
  function updateLocBox(c) {
    var box = $("locbox");
    if (!box) return;
    if (!c || c.style !== SCENE) {
      if (!locOpen) { box.hidden = true; box.innerHTML = ""; locSig = ""; }
      return;
    }
    var sig = c.text + "|" + locOpen + "|" + customLocs.length + "|" + scenes.length;
    if (sig === locSig && !box.hidden) return;
    locSig = sig;
    box.hidden = false;
    var p = parseHead(c.text);
    var bank = locBank();
    var html = '<div class="lochead"><b>כותרת סצנה</b><span class="sp"></span>' +
      '<button class="icon" id="locmanage" title="בנק לוקיישנים">' + (locOpen ? "▴" : "☰") + ' ' + bank.length + '</button></div>';
    if (!p.type) {
      html += '<div class="lochint">מתחילים ב:</div><div class="locbtns">' + TYPES.map(function (t) {
        return '<button class="lb" data-type="' + esc(t) + '">' + esc(t) + '.</button>';
      }).join("") + '</div>';
    } else if (!p.hasDash) {
      var f = p.loc;
      var list = bank.filter(function (l) { return !f || l.n.indexOf(f) >= 0; }).slice(0, 12);
      html += '<div class="lochint">' + (f ? 'לוקיישנים שמתאימים ל"' + esc(f) + '":' : 'בחר לוקיישן או המשך להקליד:') + '</div>';
      html += '<div class="loclist">' + (list.length ? list.map(function (l) {
        return '<button class="li" data-loc="' + esc(l.n) + '">' + esc(l.n) + (l.c ? ' <small>' + l.c + '</small>' : '') + '</button>';
      }).join("") : '<span class="lochint">אין לוקיישן כזה בבנק עדיין.</span>') + '</div>';
      if (f && !bank.some(function (l) { return l.n === f; })) {
        html += '<button class="lb add" data-addloc="' + esc(f) + '">+ הוסף "' + esc(f) + '" לבנק</button>';
      }
    } else {
      html += '<div class="lochint">זמן:</div><div class="locbtns">' + TIMES.map(function (t) {
        return '<button class="lb' + (p.time === t ? " on" : "") + '" data-time="' + esc(t) + '">' + esc(t) + '</button>';
      }).join("") + '</div>';
    }
    if (locOpen) {
      html += '<div class="locman">' + bank.map(function (l) {
        return '<div class="lmrow"><span class="lmloc" data-loc="' + esc(l.n) + '" title="הכנס לכותרת">' + esc(l.n) + '</span><small>' + (l.c ? l.c + " סצנות" : "ידני") + '</small>' +
          (l.custom ? '<button class="icon" data-delloc="' + esc(l.n) + '" title="הסר מהבנק">✕</button>' : '') + '</div>';
      }).join("") + '<input class="newloc" placeholder="+ לוקיישן חדש לבנק (Enter)"></div>';
    }
    box.innerHTML = html;
  }

  function setHead(type, loc, time) {
    var t = type + ". " + (loc || "");
    if (time !== undefined) t += " – " + time;
    else if (loc) t += " – ";
    return W.setParaText(t).then(function () { locSig = ""; return W.curPara().then(updateLocBox); }).catch(showErr);
  }

  function wireLoc() {
    var box = $("locbox");
    if (!box) return;
    box.addEventListener("click", function (e) {
      var c = lastPara || { text: "" };
      var p = parseHead(c.text);
      var b;
      if ((b = e.target.closest("[data-type]"))) {
        // a location picked before the type stays, and the time buttons come next
        if (p.loc) { setHead(b.dataset.type, p.loc); return; }
        W.setParaText(b.dataset.type + ". ").then(function () { locSig = ""; return W.curPara().then(updateLocBox); }).catch(showErr); return;
      }
      if ((b = e.target.closest("[data-loc]"))) {
        // the bank list can be open while the cursor is elsewhere: never overwrite a paragraph that is not a scene heading
        if (!lastPara || lastPara.style !== SCENE) { showErr("שים את הסמן על כותרת סצנה, ואז לחץ על הלוקיישן."); return; }
        if (b.classList.contains("lmloc")) locOpen = false;
        if (!p.type) { W.setParaText(b.dataset.loc).then(function () { locSig = ""; return W.curPara().then(updateLocBox); }).catch(showErr); return; }
        setHead(p.type, b.dataset.loc, p.hasDash && p.time ? p.time : undefined); return;
      }
      if ((b = e.target.closest("[data-time]"))) { setHead(p.type, p.loc, b.dataset.time); return; }
      if ((b = e.target.closest("[data-addloc]"))) {
        if (customLocs.indexOf(b.dataset.addloc) < 0) customLocs.push(b.dataset.addloc);
        persist(); setHead(p.type, b.dataset.addloc); return;
      }
      if ((b = e.target.closest("[data-delloc]"))) {
        customLocs = customLocs.filter(function (x) { return x !== b.dataset.delloc; });
        persist(); locSig = ""; updateLocBox(lastPara); return;
      }
      if (e.target.closest("#locmanage")) { locOpen = !locOpen; locSig = ""; updateLocBox(lastPara && lastPara.style === SCENE ? lastPara : { style: SCENE, text: "" }); }
    });
    box.addEventListener("keydown", function (e) {
      if (e.target.classList.contains("newloc") && e.key === "Enter" && e.target.value.trim()) {
        var v = e.target.value.trim();
        if (customLocs.indexOf(v) < 0) customLocs.push(v);
        persist(); locSig = ""; updateLocBox(lastPara && lastPara.style === SCENE ? lastPara : { style: SCENE, text: "" });
        var n = document.querySelector(".newloc"); if (n) n.focus();
      }
    });
  }

  // ---------- cursor
  var cT;
  function refreshCursor() {
    return W.cursor().then(function (c) { markStyle(c.style); markCurrent(c.sceneIndex); }).catch(function () {});
  }
  function onSel() {
    clearTimeout(cT);
    cT = setTimeout(function () { refreshCursor(); if (editing < 0) refreshScenes(); }, 350);
  }

  function showErr(e) {
    var box = $("err");
    box.textContent = "שגיאה: " + (e && e.message ? e.message : e);
    box.hidden = false;
    setTimeout(function () { box.hidden = true; }, 7000);
  }

  // ---------- start
  W.ready().then(function () {
    if (W.sceneOutline) W.sceneOutline().catch(function () {});
    buildStyleButtons();
    wire();
    wireLoc();
    W.onSelectionChange(onSel);
    setInterval(function () { if (!document.hidden) pollParen(); }, 700);
    refreshScenes().then(refreshCursor);
    setInterval(function () {
      if (document.hidden || editing >= 0) return;
      refreshNotes();
      if (view === "changes") { refreshChanges(); return; }
      if (view === "notes" || view === "compare" || view === "feedback" || view === "rewrite" || view === "todo") return;
      refreshScenes();
    }, 3000);
    if (view === "changes") refreshChanges();
    refreshNotes();
  });
})();
