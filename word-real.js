// Real Word connection (Office.js). Same interface as the dev mock.
(function () {
  var SCENE = "כותרת סצנה";
  var KEY = "scenePanel.data";
  var OLD_KEY = "scenePanel.synopses";

  function run(fn) { return Word.run(fn); }

  function sceneRanges(ps) {
    var idx = [];
    ps.items.forEach(function (p, i) { if (p.style === SCENE) idx.push(i); });
    return {
      idx: idx,
      range: function (k) {
        var start = ps.items[idx[k]];
        var end = k + 1 < idx.length ? ps.items[idx[k + 1] - 1] : ps.items[ps.items.length - 1];
        return start.getRange("Whole").expandTo(end.getRange("Whole"));
      }
    };
  }

  // colour <-> bookmark name: "#00ffff" -> "00FFFF"
  function hexOf(c) { return String(c || "").replace("#", "").toUpperCase().slice(0, 6); }
  // put back the highlight of every bookmark whose name carries a colour
  function paintMarks(ctx, names, re) {
    names.forEach(function (nm) {
      var m = re.exec(nm);
      if (m) ctx.document.getBookmarkRangeOrNullObject(nm).font.highlightColor = "#" + m[1];
    });
  }
  function textNorm(t) {
    return String(t || "").replace(/[\u200e\u200f\u202a-\u202e]/g, "").replace(/[“”״]/g, '"').replace(/[‘’׳]/g, "'")
      .replace(/[–—]/g, "-").replace(/\s+/g, " ").trim();
  }

  window.WordBridge = {
    ready: function () {
      return new Promise(function (res) {
        Office.onReady(function () {
          try {
            var st = Office.context.document.settings;
            if (!st.get("Office.AutoShowTaskpaneWithDocument")) {
              st.set("Office.AutoShowTaskpaneWithDocument", true);
              st.saveAsync();
            }
          } catch (e) {}
          res();
        });
      });
    },

    paragraphs: function () {
      return run(function (ctx) {
        var ps = ctx.document.body.paragraphs;
        ps.load("items/text,items/style");
        return ctx.sync().then(function () {
          return ps.items.map(function (p) { return { text: p.text, style: p.style }; });
        });
      });
    },

    cursor: function () {
      return run(function (ctx) {
        var sel = ctx.document.getSelection();
        var cur = sel.paragraphs.getFirst();
        cur.load("style");
        var before = ctx.document.body.getRange("Start").expandTo(sel.getRange("Start"));
        var ps = before.paragraphs;
        ps.load("items/style");
        return ctx.sync().then(function () {
          var n = 0;
          ps.items.forEach(function (p) { if (p.style === SCENE) n++; });
          return { style: cur.style, sceneIndex: n - 1 };
        });
      });
    },

    applyStyle: function (name) {
      return run(function (ctx) {
        var ps = ctx.document.getSelection().paragraphs;
        ps.load("items");
        return ctx.sync().then(function () {
          ps.items.forEach(function (p) { p.style = name; });
          return ctx.sync();
        });
      });
    },

    goToScene: function (i) {
      return run(function (ctx) {
        var ps = ctx.document.body.paragraphs;
        ps.load("items/style");
        return ctx.sync().then(function () {
          var heads = ps.items.filter(function (p) { return p.style === SCENE; });
          if (heads[i]) { heads[i].select("Start"); }
          return ctx.sync();
        });
      });
    },

    // Move scene `from` so it sits before scene `to` (to === count -> end).
    moveScene: function (from, to) {
      return run(function (ctx) {
        var ps = ctx.document.body.paragraphs;
        ps.load("items/style,items/text");
        return ctx.sync().then(function () {
          var sr = sceneRanges(ps);
          var n = sr.idx.length;
          if (from < 0 || from >= n || to === from || to === from + 1) return null;
          var src = sr.range(from);
          var ox = src.getOoxml();
          return ctx.sync().then(function () {
            var inserted;
            if (to < n) {
              inserted = ps.items[sr.idx[to]].getRange("Whole").insertOoxml(ox.value, "Before");
            } else {
              inserted = ps.items[ps.items.length - 1].getRange("Whole").insertOoxml(ox.value, "After");
            }
            src.delete();
            var ips = inserted.paragraphs;
            ips.load("items/text,items/style");
            return ctx.sync().then(function () {
              // insertOoxml can leave one extra empty paragraph at the end of the block
              var last = ips.items[ips.items.length - 1];
              var srcLastText = ps.items[(from + 1 < n ? sr.idx[from + 1] : ps.items.length) - 1].text;
              if (last && ips.items.length > 1 && last.text === "" && srcLastText !== "") {
                last.delete();
              }
              ips.items[0].select("Start");
              return ctx.sync();
            });
          });
        });
      });
    },

    // {style, text} of the cursor paragraph (cheap, for polling)
    curPara: function () {
      return run(function (ctx) {
        var p = ctx.document.getSelection().paragraphs.getFirst();
        p.load("style,text");
        return ctx.sync().then(function () { return { style: p.style, text: p.text }; });
      });
    },

    // Replace the text of the cursor paragraph (keeps its style) and put the cursor at the end
    setParaText: function (t) {
      return run(function (ctx) {
        var p = ctx.document.getSelection().paragraphs.getFirst();
        var r = p.insertText(t, "Replace");
        r.getRange("End").select();
        return ctx.sync();
      });
    },

    // Wrap the cursor paragraph in round brackets; empty -> "()" with cursor inside
    wrapParen: function () {
      return run(function (ctx) {
        var p = ctx.document.getSelection().paragraphs.getFirst();
        p.load("text");
        return ctx.sync().then(function () {
          var t = p.text.trim();
          if (t === "") {
            p.insertText("()", "Start");
            return ctx.sync().then(function () {
              var r = p.search("(", { matchCase: true }).getFirst();
              r.getRange("End").select();
              return ctx.sync();
            });
          }
          if (t.charAt(0) !== "(") p.insertText("(", "Start");
          if (t.charAt(t.length - 1) !== ")") p.insertText(")", "End");
          return ctx.sync().then(function () {
            var r = p.search(")", { matchCase: true }).getLast();
            r.getRange("Start").select();
            return ctx.sync();
          });
        });
      });
    },

    // changes list written by the macro
    readChanges: function () {
      return new Promise(function (res) {
        try {
          Office.context.document.customXmlParts.getByNamespaceAsync("urn:scripttool:chg", function (r) {
            window.CHGDBG = "ns:" + r.status + " n=" + (r.value ? r.value.length : "-") + (r.error ? " " + r.error.message : "");
            if (r.status !== "succeeded" || !r.value || !r.value.length) return res(null);
            r.value[r.value.length - 1].getXmlAsync(function (x) {
              window.CHGDBG += " xml:" + x.status + (x.error ? " " + x.error.message : "") + " len=" + (x.value ? x.value.length : 0);
              if (x.status !== "succeeded") return res(null);
              var doc = new DOMParser().parseFromString(x.value, "text/xml");
              var root = doc.documentElement;
              var dEl = root.getElementsByTagName("d")[0];
              if (dEl) {
                var lines = dEl.textContent.split("\n");
                var h = lines[0].split("|");
                var items = lines.slice(1).filter(Boolean).map(function (ln) {
                  var p = ln.split("|");
                  return { i: +p[0], pos: +p[1], text: p.slice(2).join("|") };
                });
                return res({ vs: +h[0], last: +h[1], n: +h[2], stamp: h[3], items: items });
              }
              var items2 = Array.prototype.map.call(root.getElementsByTagName("c"), function (c) {
                return { i: +c.getAttribute("i"), pos: +c.getAttribute("pos"), text: c.textContent };
              });
              res({ vs: +root.getAttribute("vs"), last: +root.getAttribute("last"), n: +root.getAttribute("n"), stamp: root.getAttribute("stamp"), items: items2 });
            });
          });
        } catch (e) { res(null); }
      });
    },

    // change regions marked by the macro (bookmarks zChgP#, higher number = earlier in the document)
    listChangeMarks: function () {
      if (!Office.context.requirements.isSetSupported("WordApi", "1.4")) return Promise.resolve(null);
      return run(function (ctx) {
        var names = ctx.document.body.getRange("Whole").getBookmarks(true, true);
        return ctx.sync().then(function () {
          var list = names.value.filter(function (n) { return /^zChgP\d+$/.test(n); })
            .sort(function (a, b) { return +b.slice(5) - +a.slice(5); });
          var paras = list.map(function (n) {
            var p = ctx.document.getBookmarkRangeOrNullObject(n).paragraphs.getFirst();
            p.load("text");
            return p;
          });
          return ctx.sync().then(function () {
            return list.map(function (n, i) { return { name: n, i: i + 1, text: (paras[i].isNullObject ? "" : paras[i].text).trim().slice(0, 90) }; });
          });
        });
      });
    },

    // Word comments (sync notes and any other notes) for the notes tab
    listNotes: function () {
      if (!Office.context.requirements.isSetSupported("WordApi", "1.4")) return Promise.resolve(null);
      return run(function (ctx) {
        var cs = ctx.document.body.getComments();
        cs.load("items/id,items/content,items/resolved,items/authorName");
        return ctx.sync().then(function () {
          var paras = cs.items.map(function (c) {
            var p = c.getRange().paragraphs.getFirst();
            p.load("text,style");
            return p;
          });
          var reps = cs.items.map(function (c) {
            try { var r = c.replies; r.load("items/content"); return r; } catch (e) { return null; }
          });
          var self = window.WordBridge;
          var sig = cs.items.map(function (c) { return c.id; }).join(",");
          if ((!self._ord || self._ord.sig !== sig) && self._ordBusy !== sig && self._ordFail !== sig) {   // computed apart, so a failure there never hides the notes
            self._ordBusy = sig;
            self.orderNotes(sig).catch(function () { self._ordFail = sig; }).then(function () { self._ordBusy = ""; });
          }
          return ctx.sync().then(function () {
            var out = cs.items.map(function (c, i) {
              var rr = reps[i] && reps[i].items ? reps[i].items.map(function (x) { return (x.content || "").trim(); }) : [];
              return { id: c.id, text: (c.content || "").trim(), resolved: !!c.resolved, author: c.authorName || "",
                       replies: rr,
                       where: (paras[i].text || "").trim().slice(0, 90), style: paras[i].style || "" };
            });
            if (!self._ord || self._ord.sig !== sig) return out;
            out.forEach(function (x) { x.scene = self._ord.scene ? self._ord.scene[x.id] || 0 : 0; });
            var pos = {};
            self._ord.ids.forEach(function (id, k) { pos[id] = k; });
            return out.sort(function (a, b) { return pos[a.id] - pos[b.id]; });
          });
        });
      });
    },
    // comment order by place in the document (pairwise compare, one sync), cached by the set of comment ids
    orderNotes: function (sig) {
      var self = window.WordBridge;
      return run(function (ctx) {
        var cs = ctx.document.body.getComments();
        cs.load("items/id");
        return ctx.sync().then(function () {
          var rg = cs.items.map(function (c) { return c.getRange(); });
          var cmp = [];
          for (var i = 0; i < rg.length; i++) for (var j = i + 1; j < rg.length; j++) cmp.push([i, j, rg[i].compareLocationWith(rg[j])]);
          var ps = ctx.document.body.paragraphs;
          ps.load("items/style");
          return ctx.sync().then(function () {
            // scene of each comment = how many scene headings come before it
            var heads = ps.items.filter(function (p) { return p.style === SCENE; });
            var hc = rg.map(function (r) { return heads.map(function (h) { return h.getRange("Start").compareLocationWith(r); }); });
            return ctx.sync().then(function () { return hc; });
          }).then(function (hc) {
            var before = cs.items.map(function () { return 0; });
            cmp.forEach(function (x) {
              var v = x[2].value;
              if (v === "After" || v === "AdjacentAfter") before[x[0]]++; else before[x[1]]++;
            });
            var idx = cs.items.map(function (c, k) { return k; }).sort(function (a, b) { return before[a] - before[b] || a - b; });
            var scene = {};
            cs.items.forEach(function (c, k) {
              scene[c.id] = hc[k].filter(function (x) { var v = x.value; return v === "Before" || v === "AdjacentBefore" || v === "InsideStart" || v === "Equal"; }).length;
            });
            self._ord = { sig: cs.items.map(function (c) { return c.id; }).join(","), ids: idx.map(function (k) { return cs.items[k].id; }), scene: scene };
          });
        });
      });
    },
    gotoNote: function (id) {
      return run(function (ctx) {
        var cs = ctx.document.body.getComments();
        cs.load("items/id");
        return ctx.sync().then(function () {
          var c = cs.items.filter(function (x) { return x.id === id; })[0];
          if (c) c.getRange().select("Select");
          return ctx.sync();
        });
      });
    },
    // deletes every comment that starts with "השוואה:" (with its replies); other comments stay. Returns how many were deleted.
    // Word on Mac throws GeneralException when many comments are deleted in one batch,
    // so each one is deleted on its own; a comment that still refuses is reopened (resolved=false) and tried once more.
    deleteCompareNotes: function () {
      var one = function (id, reopen) {
        return run(function (ctx) {
          var cs = ctx.document.body.getComments();
          cs.load("items/id");
          return ctx.sync().then(function () {
            var c = cs.items.filter(function (x) { return x.id === id; })[0];
            if (!c) return true;
            if (reopen) { c.resolved = false; }
            return ctx.sync().then(function () { c.delete(); return ctx.sync(); }).then(function () { return true; });
          });
        });
      };
      return run(function (ctx) {
        var cs = ctx.document.body.getComments();
        cs.load("items/id,items/content");
        return ctx.sync().then(function () {
          return cs.items.filter(function (c) { return /^\s*השוואה:/.test(c.content || ""); }).map(function (c) { return c.id; });
        });
      }).then(function (ids) {
        var done = 0, failed = 0;
        return ids.reduce(function (p, id) {
          return p.then(function () {
            return one(id, false).catch(function () { return one(id, true); })
              .then(function () { done++; }, function () { failed++; });
          });
        }, Promise.resolve()).then(function () { return { done: done, failed: failed }; });
      });
    },
    resolveNote: function (id, done) {
      return run(function (ctx) {
        var cs = ctx.document.body.getComments();
        cs.load("items/id");
        return ctx.sync().then(function () {
          var c = cs.items.filter(function (x) { return x.id === id; })[0];
          if (c) c.resolved = done;
          return ctx.sync();
        });
      });
    },

    replyNote: function (id, text) {
      return run(function (ctx) {
        var cs = ctx.document.body.getComments();
        cs.load("items/id");
        return ctx.sync().then(function () {
          var c = cs.items.filter(function (x) { return x.id === id; })[0];
          if (!c) throw new Error("ההערה לא נמצאה במסמך");
          c.reply(text);
          return ctx.sync();
        });
      });
    },
    // --- review card: yellow mark on the note being worked on, and inserting a prepared suggestion
    markNote: function (id, on) {
      var self = window.WordBridge;
      self._hl = self._hl || {};
      return run(function (ctx) {
        var cs = ctx.document.body.getComments();
        cs.load("items/id");
        return ctx.sync().then(function () {
          var c = cs.items.filter(function (x) { return x.id === id; })[0];
          if (!c) return;
          var r = c.getRange();
          if (on) {
            r.font.load("highlightColor");
            return ctx.sync().then(function () {
              var h = r.font.highlightColor;
              if (h === null || h === "" || h === undefined) {   // only mark text that has no highlight of its own
                r.font.highlightColor = "Yellow"; self._hl[id] = true;
              }
              r.select("Select");
              return ctx.sync();
            });
          }
          if (self._hl[id]) { r.font.highlightColor = null; delete self._hl[id]; }
          return ctx.sync();
        });
      });
    },
    // sug.ops: [{op:"replace",old,neu} | {op:"delete",old} | {op:"delpara",old} | {op:"add",after,lines:[{style,text}]}]
    // every target is located first; nothing changes unless all of them are found
    // Applies sug.ops; every target is located first and nothing changes unless all are found.
    // New text is marked green (bookmarks zCardG*); anchors for undo are bookmarks zCardU*.
    // Resolves to undo info for undoSuggestion. The comment itself is not resolved here.
    applySuggestion: function (id, sug) {
      return run(function (ctx) {
        var cs = ctx.document.body.getComments();
        cs.load("items/id");
        return ctx.sync().then(function () {
          var c = cs.items.filter(function (x) { return x.id === id; })[0];
          if (!c) throw new Error("ההערה לא נמצאה במסמך");
          var anchorPara = c.getRange().paragraphs.getFirst();
          var finds = sug.ops.map(function (o) {
            var key = o.op === "add" ? o.after : o.old;
            if (!key) return null;
            if (key.length > 250) throw new Error("קטע ארוך מדי: " + key.slice(0, 30) + "…");
            var f = { para: anchorPara.search(key, { matchCase: true }), body: ctx.document.body.search(key, { matchCase: true }) };
            f.para.load("items"); f.body.load("items");
            if (o.op === "delete") { f.sp = ctx.document.body.search(key + " ", { matchCase: true }); f.sp.load("items"); }  // take the following space too
            return f;
          });
          return ctx.sync().then(function () {
            var used = [];
            var hits = sug.ops.map(function (o, k) {
              var f = finds[k];
              if (!f) return null;
              var h = (f.sp && f.sp.items[0]) || f.para.items[0] || f.body.items[0];
              if (!h) throw new Error("לא נמצא בתסריט: \"" + (o.op === "add" ? o.after : o.old).slice(0, 40) + "\"");
              used[k] = (f.sp && f.sp.items[0]) ? o.old + " " : o.old;
              return h;
            });
            // paragraphs about to be deleted: remember text, style and a neighbour to put them back
            var dp = sug.ops.map(function (o, k) {
              if (o.op !== "delpara") return null;
              var p = hits[k].paragraphs.getFirst();
              p.load("text,style");
              var prev = p.getPreviousOrNullObject(); prev.load("isNullObject");
              var next = p.getNextOrNullObject(); next.load("isNullObject");
              return { p: p, prev: prev, next: next };
            });
            return ctx.sync().then(function () {
              var basePara = c.getRange().paragraphs.getLast();
              var stamp = String(Date.now()).slice(-7);
              var undo = [], green = [], n = 0;
              function bm(r, kind) { var nm = "zCard" + kind + stamp + "_" + (n++); r.insertBookmark(nm); return nm; }
              sug.ops.forEach(function (o, k) {
                var h = hits[k];
                if (o.op === "replace") {
                  var r = h.insertText(o.neu, "Replace");
                  r.font.highlightColor = "#00FF00";
                  green.push(r);
                  undo.push({ op: "replace", bm: bm(r, "G"), old: used[k] });
                } else if (o.op === "delete") {
                  var z = h.insertText("", "Replace");
                  var nm = null;
                  try { nm = bm(z, "U"); } catch (e) {}
                  undo.push({ op: "delete", bm: nm, text: used[k] });
                } else if (o.op === "delpara") {
                  var d = dp[k], where = !d.prev.isNullObject ? "after" : "before";
                  var nb = where === "after" ? d.prev : d.next;
                  undo.push({ op: "delpara", bm: bm(nb.getRange("Content"), "U"), where: where, text: d.p.text, style: d.p.style });
                  d.p.delete();
                } else {
                  var base = h ? h.paragraphs.getLast() : basePara, names = [];
                  o.lines.forEach(function (ln) {
                    base = base.insertParagraph(ln.text, "After");
                    base.style = ln.style;
                    var rc = base.getRange("Content");
                    rc.font.highlightColor = "#00FF00";
                    green.push(rc);
                    names.push(bm(rc, "G"));
                  });
                  undo.push({ op: "add", bms: names });
                }
              });
              if (green.length) green[0].select("Select"); else basePara.select("Start");
              return ctx.sync().then(function () { return undo; });
            });
          });
        });
      });
    },

    // Whole comparison material in one text: for every scene heading in the open document, the helper note
    // (סינופסיס N: / תסריט:) next to the scene's own paragraphs with their styles. kind "s2t" = the script is open.
    compareBundle: function (kind) {
      return run(function (ctx) {
        var ps = ctx.document.body.paragraphs;
        ps.load("items/style,items/text");
        var cs = ctx.document.body.getComments();
        cs.load("items/id,items/content,items/resolved");
        return ctx.sync().then(function () {
          var isHelper = kind === "s2t" ? function (t) { return /^סינופסיס \d+:/.test(t); } : function (t) { return /^תסריט:/.test(t); };
          var helpers = cs.items.filter(function (c) { return isHelper((c.content || "").trim()); });
          var sr = sceneRanges(ps);
          var hc = helpers.map(function (c) { var r = c.getRange(); return sr.idx.map(function (i) { return ps.items[i].getRange("Start").compareLocationWith(r); }); });
          return ctx.sync().then(function () {
            var byScene = {};
            helpers.forEach(function (c, k) {
              var n = hc[k].filter(function (x) { var v = x.value; return v === "Before" || v === "AdjacentBefore" || v === "InsideStart" || v === "Equal"; }).length - 1;
              if (n >= 0) byScene[n] = (byScene[n] ? byScene[n] + "\n" : "") + (c.content || "").trim().replace(/^(סינופסיס \d+:|תסריט:)\s*/, "");
            });
            var here = kind === "s2t" ? "תסריט" : "סינופסיס", other = kind === "s2t" ? "סינופסיס" : "תסריט";
            var out = [], missing = 0;
            sr.idx.forEach(function (hi, k) {
              var end = k + 1 < sr.idx.length ? sr.idx[k + 1] : ps.items.length;
              var body = ps.items.slice(hi + 1, end).filter(function (p) { return (p.text || "").trim(); })
                .map(function (p) { return "[" + (p.style || "") + "] " + p.text.trim(); });
              var hn = byScene[k];
              if (!hn) missing++;
              out.push("### סצנה " + (k + 1) + ": " + (ps.items[hi].text || "").trim() + "\n" +
                "--- " + other + ":\n" + (hn || "(אין הערת עזר לסצנה הזו: ייתכן שהיא קיימת רק ב" + here + ")") + "\n" +
                "--- " + here + ":\n" + (body.join("\n") || "(ריק)"));
            });
            return { text: out.join("\n\n"), scenes: sr.idx.length, helpers: helpers.length, missing: missing };
          });
        });
      });
    },

    // The scene a comment sits in: heading index k, heading paragraph and body paragraphs (until the next heading).
    _noteScene: function (ctx, id) {
      var cs = ctx.document.body.getComments();
      cs.load("items/id");
      var ps = ctx.document.body.paragraphs;
      ps.load("items/style,items/text");
      return ctx.sync().then(function () {
        var c = cs.items.filter(function (x) { return x.id === id; })[0];
        if (!c) throw new Error("ההערה לא נמצאה במסמך");
        var ar = c.getRange();
        var sr = sceneRanges(ps);
        if (!sr.idx.length) throw new Error("אין כותרות סצנה במסמך");
        var hc = sr.idx.map(function (i) { return ps.items[i].getRange("Start").compareLocationWith(ar); });
        return ctx.sync().then(function () {
          var k = hc.filter(function (x) { var v = x.value; return v === "Before" || v === "AdjacentBefore" || v === "InsideStart" || v === "Equal"; }).length - 1;
          if (k < 0) throw new Error("ההערה לא נמצאת בתוך סצנה");
          var hi = sr.idx[k], end = k + 1 < sr.idx.length ? sr.idx[k + 1] : ps.items.length;
          return { c: c, k: k, head: ps.items[hi], body: ps.items.slice(hi + 1, end) };
        });
      });
    },

    // Current text of the scene a comment sits in (for the "before" view of a scene rewrite).
    sceneOfNote: function (id) {
      var self = this;
      return run(function (ctx) {
        return self._noteScene(ctx, id).then(function (s) {
          return { n: s.k + 1, head: s.head.text, paras: s.body.map(function (p) { return { text: p.text, style: p.style }; }) };
        });
      });
    },

    // Rewrites the whole scene a comment sits in: op.lines replace the body; the heading is kept.
    // Refuses when other open notes sit in the scene body (deleting the text would delete them).
    replaceScene: function (id, op) {
      var self = this;
      return run(function (ctx) {
        return self._noteScene(ctx, id).then(function (s) {
          var bodyRange = s.body.length ? s.body[0].getRange("Whole").expandTo(s.body[s.body.length - 1].getRange("Whole")) : null;
          var inBody = bodyRange ? bodyRange.getComments() : null;
          if (inBody) inBody.load("items/id,items/resolved");
          var anchorIn = null;
          if (bodyRange) { anchorIn = s.c.getRange().compareLocationWith(bodyRange); }
          return ctx.sync().then(function () {
            var others = inBody ? inBody.items.filter(function (x) { return x.id !== id && !x.resolved; }) : [];
            if (others.length) throw new Error("בגוף הסצנה יש עוד " + others.length + " הערות פתוחות. טפל בהן או סמן אותן טופל, ואז הכנס שוב.");
            if (anchorIn && /Inside|Equal/.test(anchorIn.value)) throw new Error("ההערה מעוגנת בגוף הסצנה ולא בכותרת, ולכן היא תימחק. בקש מ-Claude לעגן אותה על כותרת הסצנה.");
            var stamp = String(Date.now()).slice(-7), n = 0;
            function bm(r, kind) { var nm = "zCard" + kind + stamp + "_" + (n++); r.insertBookmark(nm); return nm; }
            var oldParas = s.body.map(function (p) { return { text: p.text, style: p.style }; });
            // the heading stays as it is: the comment (and the synopsis helper note) are anchored on it
            var lines = op.lines.filter(function (ln) { return ln.style !== "כותרת סצנה"; }), oldHead = null;
            if (!lines.length) throw new Error("השכתוב ריק");
            var base = s.head, names = [], green = [];
            lines.forEach(function (ln) {
              base = base.insertParagraph(ln.text, "After");
              base.style = ln.style;
              var rc = base.getRange("Content");
              rc.font.highlightColor = "#00FF00";
              green.push(rc);
              names.push(bm(rc, "G"));
            });
            s.body.forEach(function (p) { p.delete(); });
            var hb = bm(s.head.getRange("Content"), "U");
            if (green.length) green[0].select("Select");
            return ctx.sync().then(function () { return [{ op: "scene", bm: hb, bms: names, old: oldParas, oldHead: oldHead }]; });
          });
        });
      });
    },

    // Puts the text back the way it was before applySuggestion, using its undo info (last change first).
    undoSuggestion: function (undo) {
      return run(function (ctx) {
        var rs = {};
        undo.forEach(function (u) {
          (u.bms || []).concat(u.bm ? [u.bm] : []).forEach(function (nm) { rs[nm] = ctx.document.getBookmarkRangeOrNullObject(nm); rs[nm].load("isNullObject"); });
        });
        return ctx.sync().then(function () {
          var missing = 0;
          function ok(nm) { if (!nm || !rs[nm] || rs[nm].isNullObject) { missing++; return null; } return rs[nm]; }
          undo.slice().reverse().forEach(function (u) {
            var r;
            if (u.op === "replace") { if ((r = ok(u.bm))) { r = r.insertText(u.old, "Replace"); r.font.highlightColor = null; } }
            else if (u.op === "delete") { if ((r = ok(u.bm))) r.insertText(u.text, "Start"); }
            else if (u.op === "delpara") {
              if ((r = ok(u.bm))) {
                var np = r.paragraphs.getFirst().insertParagraph(u.text, u.where === "after" ? "After" : "Before");
                np.style = u.style;
              }
            } else if (u.op === "scene") {
              (u.bms || []).forEach(function (nm) { if ((r = ok(nm))) r.paragraphs.getFirst().delete(); });
              if ((r = ok(u.bm))) {
                var hp = r.paragraphs.getFirst();
                if (u.oldHead !== null && u.oldHead !== undefined) hp.insertText(u.oldHead, "Replace");
                var b2 = hp;
                u.old.forEach(function (op) { b2 = b2.insertParagraph(op.text, "After"); b2.style = op.style; });
              }
            } else (u.bms || []).forEach(function (nm) { if ((r = ok(nm))) r.paragraphs.getFirst().delete(); });
          });
          return ctx.sync().then(function () { if (missing) throw new Error("חלק מהשינוי לא נמצא, בדוק את הטקסט (אפשר גם Cmd+Z)"); });
        });
      });
    },

    // Jump to a passage quoted in a suggestion and mark it turquoise (bookmark zCardT*), replacing the previous one.
    markFind: function (text) {
      return run(function (ctx) {
        var names = ctx.document.body.getRange("Whole").getBookmarks(true, true);
        var hits = ctx.document.body.search(text.slice(0, 250), { matchCase: true });
        hits.load("items");
        return ctx.sync().then(function () {
          names.value.filter(function (nm) { return /^zCardT/.test(nm); }).forEach(function (nm) {
            ctx.document.getBookmarkRangeOrNullObject(nm).font.highlightColor = null;
            ctx.document.deleteBookmark(nm);
          });
          var h = hits.items[0];
          if (!h) return false;
          h.font.load("highlightColor");
          return ctx.sync().then(function () {
            var hc = h.font.highlightColor;
            if (hc === null || hc === "" || hc === undefined) {
              h.font.highlightColor = "Turquoise";
              h.insertBookmark("zCardT" + String(Date.now()).slice(-7));
            }
            h.select("Select");
            return ctx.sync().then(function () { return true; });
          });
        });
      });
    },

    // beats: every beat is coloured from its first paragraph to the paragraph before the next beat (or the end of the scene).
    // beats = [{sn, quote, color}]; returns the bookmark name of each beat, or null when its opening line was not found
    beatMark: function (beats) {
      return run(function (ctx) {
        var body = ctx.document.body;
        var names = body.getRange("Whole").getBookmarks(true, true);
        var ps = body.paragraphs;
        ps.load("items/style,items/text");
        return ctx.sync().then(function () {
          names.value.filter(function (nm) { return /^zBeat/.test(nm); }).forEach(function (nm) {
            ctx.document.getBookmarkRangeOrNullObject(nm).font.highlightColor = null;
            ctx.document.deleteBookmark(nm);
          });
          var sr = sceneRanges(ps);
          var norm = function (t) {
            return String(t || "").replace(/[‎‏‪-‮]/g, "").replace(/[“”״]/g, '"').replace(/[‘’׳]/g, "'")
              .replace(/[–—]/g, "-").replace(/\s+/g, " ").trim();
          };
          var texts = ps.items.map(function (p) { return norm(p.text); });
          var CH = "דמות", PAR = "הערת בימוי";
          var bounds = function (k) {
            return { from: sr.idx[k] + 1, to: k + 1 < sr.idx.length ? sr.idx[k + 1] - 1 : ps.items.length - 1 };
          };
          var found = beats.map(function (b) {
            var k = b.sn - 1;
            if (k < 0 || k >= sr.idx.length) return -1;
            var bd = bounds(k), q = norm(b.quote);
            if (!q) return -1;
            var look = function (qq) { for (var i = bd.from; i <= bd.to; i++) { if (texts[i] && texts[i].indexOf(qq) >= 0) return i; } return -1; };
            var at = look(q);
            if (at < 0 && q.length > 24) at = look(q.slice(0, 24));
            if (at < 0) return -1;
            // a beat that opens with dialogue starts at the character name (and parenthetical) above it
            for (var s = 0; s < 2 && at - 1 >= bd.from && (ps.items[at - 1].style === CH || ps.items[at - 1].style === PAR); s++) at--;
            return at;
          });
          var results = beats.map(function () { return null; });
          var stamp = String(Date.now()).slice(-6);
          sr.idx.forEach(function (h, k) {
            var bd = bounds(k), list = [];
            beats.forEach(function (b, j) { if (b.sn - 1 === k && found[j] >= 0) list.push(j); });
            list.sort(function (a, c) { return found[a] - found[c] || a - c; });
            list.forEach(function (j, t) {
              var st = t === 0 ? bd.from : found[j];
              var en = t + 1 < list.length ? found[list[t + 1]] - 1 : bd.to;
              if (en < st || st > bd.to) return;
              var r = ps.items[st].getRange("Whole").expandTo(ps.items[en].getRange("Whole"));
              r.font.highlightColor = beats[j].color;
              var nm = "zBeat" + hexOf(beats[j].color) + "_" + stamp + "_" + j;
              r.insertBookmark(nm);
              results[j] = nm;
            });
          });
          paintMarks(ctx, names.value, /^zAct([0-9A-F]{6})_/);
          return ctx.sync().then(function () { return results; });
        });
      });
    },

    loadBeats: function () {
      try { return Office.context.document.settings.get("scenePanel.beats") || []; } catch (e) { return []; }
    },
    saveBeats: function (list) {
      try { var st = Office.context.document.settings; st.set("scenePanel.beats", list); st.saveAsync(); } catch (e) {}
    },

    // actions: items = [{sn, quote, color}]; each action is searched inside the paragraph of its scene that holds it.
    // returns true/false per item
    actMark: function (items) {
      return run(function (ctx) {
        var body = ctx.document.body;
        var names = body.getRange("Whole").getBookmarks(true, true);
        var ps = body.paragraphs;
        ps.load("items/style,items/text");
        return ctx.sync().then(function () {
          names.value.filter(function (nm) { return /^zAct/.test(nm); }).forEach(function (nm) {
            ctx.document.getBookmarkRangeOrNullObject(nm).font.highlightColor = null;
            ctx.document.deleteBookmark(nm);
          });
          paintMarks(ctx, names.value, /^zBeat([0-9A-F]{6})_/);
          var sr = sceneRanges(ps);
          var texts = ps.items.map(function (p) { return textNorm(p.text); });
          var searches = items.map(function (it) {
            var k = it.sn - 1, q = textNorm(it.quote);
            if (k < 0 || k >= sr.idx.length || !q) return null;
            var from = sr.idx[k] + 1, to = k + 1 < sr.idx.length ? sr.idx[k + 1] - 1 : ps.items.length - 1;
            var short = q.split(" ").slice(0, 4).join(" ");
            for (var i = from; i <= to; i++) {
              if (texts[i] && (texts[i].indexOf(q) >= 0 || texts[i].indexOf(short) >= 0)) {
                var full = ps.items[i].search(it.quote.slice(0, 250), { matchCase: false });
                var part = ps.items[i].search(short, { matchCase: false });
                full.load("items"); part.load("items");
                return { full: full, part: part };
              }
            }
            return null;
          });
          return ctx.sync().then(function () {
            var stamp = String(Date.now()).slice(-6), out = items.map(function () { return false; });
            items.forEach(function (it, k) {
              var sch = searches[k];
              if (!sch) return;
              var h = sch.full.items[0] || sch.part.items[0];
              if (!h) return;
              h.font.highlightColor = it.color;
              h.insertBookmark("zAct" + hexOf(it.color) + "_" + stamp + "_" + k);
              out[k] = true;
            });
            return ctx.sync().then(function () { return out; });
          });
        });
      });
    },

    actClear: function () {
      return run(function (ctx) {
        var names = ctx.document.body.getRange("Whole").getBookmarks(true, true);
        return ctx.sync().then(function () {
          names.value.filter(function (nm) { return /^zAct/.test(nm); }).forEach(function (nm) {
            ctx.document.getBookmarkRangeOrNullObject(nm).font.highlightColor = null;
            ctx.document.deleteBookmark(nm);
          });
          paintMarks(ctx, names.value, /^zBeat([0-9A-F]{6})_/);
          return ctx.sync();
        });
      });
    },

    // keep the panel told about the selected text (plain text), every time the selection changes
    watchSelection: function (cb) {
      try {
        var read = function () {
          Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, function (r) {
            if (r.status === "succeeded") cb(String(r.value || ""));
          });
        };
        Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, read);
        read();
      } catch (e) {}
    },

    // ---- suggestions from Claude's chat answer, inserted as tracked changes ----
    sugSupport: function () {
      var r = Office.context.requirements;
      return { track: r.isSetSupported("WordApi", "1.4"), review: r.isSetSupported("WordApi", "1.6") };
    },

    // items = [{id, sn, ops}] (ops as parseSug). Every suggestion is found first, then inserted on its own with
    // tracking on, and gets bookmarks zSug<id>_<n> over everything it changed. Returns [{ok, err, bms}] per item.
    sugMark: function (items) {
      var mode0 = null;
      var quoteVariants = function (k) {
        var v = [k], a = k.replace(/״/g, '"').replace(/׳/g, "'"), b = k.replace(/"/g, "״").replace(/'/g, "׳");
        [a, b, k.replace(/\s+/g, " ").trim()].forEach(function (x) { if (v.indexOf(x) < 0) v.push(x); });
        return v.map(function (x) { return x.slice(0, 250).replace(/\^/g, "^^"); });
      };
      return run(function (ctx) {
        var doc = ctx.document, body = doc.body;
        doc.load("changeTrackingMode");
        var ps = body.paragraphs;
        ps.load("items/style,items/text");
        return ctx.sync().then(function () {
          mode0 = doc.changeTrackingMode;
          var sr = sceneRanges(ps);
          // queue every search: inside the scene first, then the whole script
          var finds = items.map(function (it) {
            var k = it.sn - 1, scRange = k >= 0 && k < sr.idx.length ? sr.range(k) : null;
            return it.ops.map(function (o) {
              if (o.op === "scene") return null;
              var key = o.op === "add" ? o.after : o.old, q = [];
              if (!key) return null;
              var keys = quoteVariants(key);
              if (o.op === "delete") keys = keys.map(function (x) { return x + " "; }).concat(keys);   // take the following space too
              if (o.op === "add" || o.op === "delpara") {
                var short = textNorm(key).split(" ").slice(0, 5).join(" ");
                if (short && short !== key) keys = keys.concat(quoteVariants(short));
              }
              keys.forEach(function (x) {
                if (scRange) { var a = scRange.search(x, { matchCase: false }); a.load("items"); q.push(a); }
                var b = body.search(x, { matchCase: false }); b.load("items"); q.push(b);
              });
              return q;
            });
          });
          return ctx.sync().then(function () {
            var out = [];
            var chain = Promise.resolve();
            items.forEach(function (it, i) {
              chain = chain.then(function () {
                var hits = [], err = "";
                it.ops.forEach(function (o, j) {
                  if (o.op === "scene") {
                    if (!(it.sn >= 1 && it.sn <= sr.idx.length)) err = err || "לא ידוע איזו סצנה לשכתב";
                    hits.push(null); return;
                  }
                  var q = finds[i][j], h = null;
                  (q || []).some(function (c) { h = c.items[0] || null; return !!h; });
                  if (!h) err = err || "לא נמצא בתסריט: \"" + String(o.op === "add" ? o.after : o.old).slice(0, 40) + "\"";
                  hits.push(h);
                });
                if (err) { out.push({ ok: false, err: err, bms: [] }); return; }
                var marks = [];
                doc.changeTrackingMode = "TrackAll";
                it.ops.forEach(function (o, j) {
                  var h = hits[j];
                  if (o.op === "replace") {
                    var r = h.insertText(o.neu, "After");
                    h.delete();
                    marks.push(h.expandTo(r));
                  } else if (o.op === "delete") {
                    h.delete(); marks.push(h);
                  } else if (o.op === "delpara") {
                    var pp = h.paragraphs.getFirst(), rr = pp.getRange("Whole");
                    pp.delete(); marks.push(rr);
                  } else if (o.op === "add") {
                    var base = h.paragraphs.getLast(), first = null;
                    o.lines.forEach(function (ln) {
                      base = base.insertParagraph(ln.text, "After");
                      base.style = ln.style;
                      if (!first) first = base;
                    });
                    marks.push(first.getRange("Whole").expandTo(base.getRange("Whole")));
                  } else if (o.op === "scene") {
                    var k = it.sn - 1, hi = sr.idx[k], end = k + 1 < sr.idx.length ? sr.idx[k + 1] - 1 : ps.items.length - 1;
                    var head = ps.items[hi], b2 = head, f2 = null;
                    o.lines.filter(function (ln) { return ln.style !== "כותרת סצנה"; }).forEach(function (ln) {
                      b2 = b2.insertParagraph(ln.text, "After");
                      b2.style = ln.style;
                      if (!f2) f2 = b2;
                    });
                    var last = b2;
                    for (var x = hi + 1; x <= end; x++) { ps.items[x].delete(); last = ps.items[x]; }
                    if (f2) marks.push(f2.getRange("Whole").expandTo(last.getRange("Whole")));
                  }
                });
                // bookmarks with tracking off, so they are not part of the suggestion
                doc.changeTrackingMode = mode0;
                var bms = marks.map(function (m, n) { var nm = "zSug" + it.id + "_" + n; m.insertBookmark(nm); return nm; });
                return ctx.sync().then(function () { out.push({ ok: true, err: "", bms: bms }); }, function (e) {
                  doc.changeTrackingMode = mode0;
                  return ctx.sync().catch(function () {}).then(function () { out.push({ ok: false, err: (e && e.message) || String(e), bms: [] }); });
                });
              });
            });
            return chain.then(function () {
              var firstOk = out.filter(function (o) { return o.ok; })[0];
              if (firstOk) doc.getBookmarkRangeOrNullObject(firstOk.bms[0]).select("Start");
              doc.changeTrackingMode = mode0;
              return ctx.sync().then(function () { return out; });
            });
          });
        });
      }).catch(function (e) {
        // never leave tracking on after an error
        if (mode0 === null) throw e;
        return run(function (c2) { c2.document.changeTrackingMode = mode0; return c2.sync(); }).then(function () { throw e; }, function () { throw e; });
      });
    },

    // accept (true) or reject (false) the tracked changes under these bookmarks, then drop the bookmarks
    sugResolve: function (bms, accept) {
      if (!Office.context.requirements.isSetSupported("WordApi", "1.6"))
        return Promise.reject(new Error("הגרסה הזו של Word לא מאפשרת לאשר מהחלונית. אשר או דחה בלשונית \"סקירה\" של Word."));
      return run(function (ctx) {
        var rs = bms.map(function (nm) { var r = ctx.document.getBookmarkRangeOrNullObject(nm); r.load("isNullObject"); return r; });
        return ctx.sync().then(function () {
          rs.forEach(function (r) {
            if (r.isNullObject) return;
            var tc = r.getTrackedChanges();
            if (accept) tc.acceptAll(); else tc.rejectAll();
          });
          return ctx.sync();
        }).then(function () {
          bms.forEach(function (nm) { try { ctx.document.deleteBookmark(nm); } catch (e) {} });
          return ctx.sync().catch(function () {});
        });
      });
    },

    // how many tracked changes are still under each bookmark (-1 = the bookmark is gone); null when Word can't tell
    sugStatus: function (bms) {
      if (!bms.length || !Office.context.requirements.isSetSupported("WordApi", "1.6")) return Promise.resolve(null);
      return run(function (ctx) {
        var rs = bms.map(function (nm) { var r = ctx.document.getBookmarkRangeOrNullObject(nm); r.load("isNullObject"); return r; });
        return ctx.sync().then(function () {
          var tcs = rs.map(function (r) { if (r.isNullObject) return null; var t = r.getTrackedChanges(); t.load("items"); return t; });
          return ctx.sync().then(function () {
            var m = {};
            bms.forEach(function (nm, i) { m[nm] = tcs[i] ? tcs[i].items.length : -1; });
            return m;
          });
        });
      });
    },

    loadSugs: function () {
      try { return Office.context.document.settings.get("scenePanel.sugs") || null; } catch (e) { return null; }
    },
    saveSugs: function (data) {
      try { var st = Office.context.document.settings; st.set("scenePanel.sugs", data); st.saveAsync(); } catch (e) {}
    },

    loadChars: function () {
      try { return Office.context.document.settings.get("scenePanel.chars") || []; } catch (e) { return []; }
    },
    saveChars: function (list) {
      try { var st = Office.context.document.settings; st.set("scenePanel.chars", list); st.saveAsync(); } catch (e) {}
    },

    loadActs: function () {
      try { return Office.context.document.settings.get("scenePanel.acts") || null; } catch (e) { return null; }
    },
    saveActs: function (data) {
      try { var st = Office.context.document.settings; st.set("scenePanel.acts", data); st.saveAsync(); } catch (e) {}
    },

    beatClear: function () {
      return run(function (ctx) {
        var names = ctx.document.body.getRange("Whole").getBookmarks(true, true);
        return ctx.sync().then(function () {
          names.value.filter(function (nm) { return /^zBeat/.test(nm); }).forEach(function (nm) {
            ctx.document.getBookmarkRangeOrNullObject(nm).font.highlightColor = null;
            ctx.document.deleteBookmark(nm);
          });
          paintMarks(ctx, names.value, /^zAct([0-9A-F]{6})_/);
          return ctx.sync();
        });
      });
    },

    // remove what the card left behind: green / turquoise marks and undo anchors (bookmarks zCard*)
    clearCardMarks: function () {
      if (!Office.context.requirements.isSetSupported("WordApi", "1.4")) return Promise.resolve();
      return run(function (ctx) {
        var names = ctx.document.body.getRange("Whole").getBookmarks(true, true);
        return ctx.sync().then(function () {
          names.value.filter(function (nm) { return /^zCard/.test(nm); }).forEach(function (nm) {
            if (/^zCard[GT]/.test(nm)) ctx.document.getBookmarkRangeOrNullObject(nm).font.highlightColor = null;
            ctx.document.deleteBookmark(nm);
          });
          return ctx.sync();
        });
      });
    },

    gotoMark: function (name) {
      return run(function (ctx) {
        var r = ctx.document.getBookmarkRangeOrNullObject(name);
        r.select("Start");
        return ctx.sync();
      });
    },

    // leave a request for the macro (picked up within ~2 seconds)
    sendRequest: function (cmd, arg) {
      return new Promise(function (res, rej) {
        try {
          var esc = function (t) { return String(t).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;"); };
          Office.context.document.customXmlParts.addAsync('<req xmlns="urn:scripttool:req" cmd="' + esc(cmd) + '" arg="' + esc(arg) + '"/>', function (r) {
            if (r.status === "succeeded") res(); else rej(new Error("request failed"));
          });
        } catch (e) { rej(e); }
      });
    },

    loadData: function () {
      try {
        var st = Office.context.document.settings;
        var d = st.get(KEY);
        if (d) return d;
        var old = st.get(OLD_KEY);
        if (old) return { scenes: old.map(function (o) { return { h: o.h, s: o.s, q: "", p: [] }; }), plots: [] };
      } catch (e) {}
      return null;
    },

    // personal list, stored in the document's settings (like the scene data)
    loadAnswers: function () {
      try { return Office.context.document.settings.get("scenePanel.answers") || []; } catch (e) { return []; }
    },
    saveAnswers: function (list) {
      try { var st = Office.context.document.settings; st.set("scenePanel.answers", list); st.saveAsync(); } catch (e) {}
    },
    loadFeedback: function () {
      try { return Office.context.document.settings.get("scenePanel.feedback") || []; } catch (e) { return []; }
    },
    saveFeedback: function (list) {
      try { var st = Office.context.document.settings; st.set("scenePanel.feedback", list); st.saveAsync(); } catch (e) {}
    },
    loadTodo: function () {
      try { return Office.context.document.settings.get("scenePanel.todo") || []; } catch (e) { return []; }
    },
    saveTodo: function (list) {
      try { var st = Office.context.document.settings; st.set("scenePanel.todo", list); st.saveAsync(); } catch (e) {}
    },
    currentSceneTitle: function () {
      return run(function (ctx) {
        var sel = ctx.document.getSelection();
        var before = ctx.document.body.getRange("Start").expandTo(sel.getRange("Start"));
        var ps = before.paragraphs;
        ps.load("items/style,items/text");
        return ctx.sync().then(function () {
          for (var i = ps.items.length - 1; i >= 0; i--) if (ps.items[i].style === SCENE) return ps.items[i].text.trim();
          return "";
        });
      });
    },
    gotoHeading: function (text) {
      return run(function (ctx) {
        var hits = ctx.document.body.search(text.slice(0, 250), { matchCase: true });
        hits.load("items");
        return ctx.sync().then(function () {
          if (hits.items[0]) hits.items[0].select("Start");
          return ctx.sync();
        });
      });
    },

    saveData: function (data) {
      try {
        var st = Office.context.document.settings;
        st.set(KEY, data);
        st.saveAsync();
      } catch (e) {}
    },

    onSelectionChange: function (cb) {
      try {
        Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, cb);
      } catch (e) {}
    }
  };
})();
