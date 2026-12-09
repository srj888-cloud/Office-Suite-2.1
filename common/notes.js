/* e-Office Suite 2.1 - Notes (the Notes tab of index.html).

   A note is the short matter typed in the eOffice note sheet with a draft,
   so that officers know what the draft is about before opening it. Each
   note belongs to one draft; it is not numbered (eOffice numbers notes).

   Kept in this browser, apart from the draft itself, so an app saving its
   draft can never overwrite the note:
     localStorage "os21_notes"       { draftId: { text, updated } }
     localStorage "os21_note_words"  the word panel, one word or sentence
                                     per line, "# Name" starts a group
                                     (the starter list below until changed)
   The drafts backup file carries both (common/drafts.js).

   index.html: OfficeNotes.mount(el, { openDraft(id) }),
               OfficeNotes.show(draftId), OfficeNotes.renderWordsEditor(el)
*/
var OfficeNotes = (function () {
  "use strict";

  var KEY = "os21_notes";
  // the note written with no draft selected ("--- Select ---")
  var FREE = "_free";
  var WORDS_KEY = "os21_note_words";

  var STARTER_WORDS = [
    "# സമർപ്പണം",
    "പരിശോധിച്ച് ഉത്തരവിനായി സമർപ്പിക്കുന്നു.",
    "അംഗീകാരത്തിനായി സമർപ്പിക്കുന്നു.",
    "കരട് അംഗീകാരത്തിനായി സമർപ്പിക്കുന്നു.",
    "കരട് കത്ത് അംഗീകാരത്തിനായി സമർപ്പിക്കുന്നു.",
    "കരട് നടപടിക്രമം അംഗീകാരത്തിനായി സമർപ്പിക്കുന്നു.",
    "ഒപ്പിനായി സമർപ്പിക്കുന്നു.",
    "അറിവിലേക്കായി സമർപ്പിക്കുന്നു.",
    "നിർദ്ദേശത്തിനായി സമർപ്പിക്കുന്നു.",
    "# പരിശോധന",
    "പരിശോധിച്ചു.",
    "ശരിയാണെന്ന് കാണുന്നു.",
    "ബന്ധപ്പെട്ട രേഖകൾ ഫയലിൽ ചേർത്തിട്ടുണ്ട്.",
    "ആവശ്യമായ ഫണ്ട് ലഭ്യമാണ്.",
    "ബജറ്റ് വിഹിതം ലഭ്യമാണ്.",
    "മുൻകുറിപ്പ് പ്രകാരം",
    "പരാമർശം (1) പ്രകാരം",
    "പരാമർശം (2) പ്രകാരം",
    "# നിർദ്ദേശം",
    "അനുമതി നൽകാവുന്നതാണ്.",
    "ഭരണാനുമതി നൽകാവുന്നതാണ്.",
    "ആവശ്യമായ നടപടി സ്വീകരിക്കാവുന്നതാണ്.",
    "റിപ്പോർട്ട് ആവശ്യപ്പെടാവുന്നതാണ്.",
    "ഓർമ്മക്കുറിപ്പ് അയക്കാവുന്നതാണ്.",
    "ഫയലിൽ സൂക്ഷിക്കാവുന്നതാണ്.",
    "# വാക്കുകൾ",
    "ആയതിനാൽ",
    "ഇക്കാര്യത്തിൽ",
    "മേൽ സൂചിപ്പിച്ച",
    "ബന്ധപ്പെട്ട",
    "ഭരണാനുമതി",
    "സാമ്പത്തികാനുമതി",
    "ക്വട്ടേഷൻ",
    "ടെണ്ടർ",
    "വിതരണ ഉത്തരവ്",
    "അപേക്ഷ",
    "# English",
    "Submitted for orders.",
    "Submitted for approval.",
    "Draft submitted for approval.",
    "Put up for signature.",
    "Submitted for information.",
    "Verified and found correct.",
    "Relevant papers are placed in the file.",
    "Funds are available.",
    "May be approved.",
    "Necessary action may be taken.",
    "Reminder may be sent.",
    "May be filed.",
    "As per the reference cited,",
    "As per the previous note,",
  ].join("\n");

  /* ── storage ── */
  function readAll() {
    try {
      var o = JSON.parse(localStorage.getItem(KEY) || "{}");
      return o && typeof o === "object" && !Array.isArray(o) ? o : {};
    } catch (e) {
      return {};
    }
  }

  function getNote(id) {
    var n = readAll()[id];
    return n && typeof n.text === "string" ? n : null;
  }

  function setNote(id, text) {
    var all = readAll();
    if (text.trim()) all[id] = { text: text, updated: Date.now() };
    else delete all[id];
    localStorage.setItem(KEY, JSON.stringify(all));
  }

  function hasNote(id) {
    var n = getNote(id);
    return !!(n && n.text.trim());
  }

  function wordsText() {
    var t = null;
    try {
      t = localStorage.getItem(WORDS_KEY);
    } catch (e) {}
    return t == null ? STARTER_WORDS : t;
  }

  // [{ name, words: [...] }]
  function wordGroups() {
    var groups = [];
    var cur = null;
    wordsText()
      .split(/\r?\n/)
      .forEach(function (line) {
        var l = line.trim();
        if (!l) return;
        if (l.charAt(0) === "#") {
          cur = { name: l.replace(/^#+\s*/, "") || "Words", words: [] };
          groups.push(cur);
          return;
        }
        if (!cur) {
          cur = { name: "Words", words: [] };
          groups.push(cur);
        }
        cur.words.push(l);
      });
    return groups.filter(function (g) {
      return g.words.length;
    });
  }

  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  /* ── the Notes tab ── */
  var root = null;
  var opts = {};
  var drafts = [];
  var draftId = ""; // the draft whose note is shown ("" = no draft: the note on its own)
  var group = 0;
  var timer = null;
  var inserting = false; // a word button is adding text (not the user typing)
  var shownSpelling = null; // how the word buttons spell ർ now

  function $(sel) {
    return root.querySelector(sel);
  }

  function mount(el, options) {
    root = el;
    opts = options || {};
    root.innerHTML =
      '<div class="nt-head">' +
      '<h2 id="ntTitle">📝 Notes</h2>' +
      '<p class="nt-hint">A short note for the officers, to paste in the eOffice note sheet. ' +
      "Select the draft it is for, if any: each draft has its own note. It is saved as you type.</p>" +
      "</div>" +
      '<div class="nt-for">' +
      '<label for="ntDraft">Note for the draft</label>' +
      '<select id="ntDraft"></select>' +
      '<button type="button" class="btn-sm btn-outline" data-act="open" title="Open this draft in its app">Open draft</button>' +
      '<span class="nt-for-hint"></span>' +
      "</div>" +
      '<div class="nt-empty" hidden></div>' +
      '<div class="nt-editor">' +
      '<div class="nt-words" aria-label="Common words: click to add">' +
      '<div class="nt-groups" role="group" aria-label="Word groups"></div>' +
      '<div class="nt-chips"></div>' +
      "</div>" +
      '<textarea id="ntBody" rows="12" spellcheck="false" placeholder="Type the note, or click the words above to add them."></textarea>' +
      '<div class="nt-actions">' +
      '<button type="button" class="btn-sm btn-sample" data-act="copy">📋 Copy for eOffice</button>' +
      '<button type="button" class="btn-sm btn-outline" data-act="clear">Clear note</button>' +
      '<span class="rd-note nt-status" role="status"></span>' +
      "</div>" +
      '<p class="nt-tip">The words come from <strong>Settings → Note words</strong>, where you can add your own.</p>' +
      "</div>";

    root.addEventListener("click", onClick);
    $("#ntDraft").addEventListener("change", function () {
      flush();
      select(this.value);
    });
    var body = $("#ntBody");
    body.addEventListener("input", function (e) {
      // typed by the user (not a word button): remember their chillu spelling
      if (e.inputType && !inserting && window.OfficePhrases && OfficePhrases.noteChilluStyle) {
        OfficePhrases.noteChilluStyle(body.value);
      }
      if (spelled("ർ", body.value) !== shownSpelling) renderWords(); // the buttons follow the spelling
      status("Editing…");
      clearTimeout(timer);
      timer = setTimeout(flush, 700);
    });
    body.addEventListener("blur", flush);
    window.addEventListener("pagehide", flush);
    window.addEventListener("storage", function (e) {
      if (e.key === WORDS_KEY) renderWords();
    });
    renderWords();
  }

  function status(text, kind) {
    var el = $(".nt-status");
    el.textContent = text || "";
    el.className = "rd-note nt-status" + (kind ? " " + kind : "");
  }

  function flush() {
    clearTimeout(timer);
    timer = null;
    if (!root) return;
    var key = draftId || FREE;
    var text = $("#ntBody").value;
    var had = getNote(key);
    if ((had ? had.text : "") === text) return;
    try {
      setNote(key, text);
    } catch (e) {
      status("Could not save the note in this browser. " + e.message, "error");
      return;
    }
    status("Saved " + new Date().toLocaleTimeString("en-IN", { hour: "2-digit", minute: "2-digit" }), "ok");
    if (draftId) markOption(draftId);
    document.dispatchEvent(new CustomEvent("officenotes:changed"));
  }

  // a long title is cut short so the list stays on screen
  function cutTitle(t) {
    t = String(t || "");
    return t.length > 70 ? t.slice(0, 68).replace(/\s+\S*$/, "") + "…" : t;
  }

  function optionLabel(d) {
    var icons = window.OfficeDrafts ? OfficeDrafts.APP_ICONS : {};
    return (
      (icons[d.app] || "") + " " + cutTitle(window.OfficeDrafts && OfficeDrafts.shortTitle ? OfficeDrafts.shortTitle(d.title) : d.title) +
      (window.OfficeDrafts ? " · " + OfficeDrafts.when(d.updated) : "") +
      (hasNote(d.id) ? "  📝" : "")
    );
  }

  function markOption(id) {
    var sel = $("#ntDraft");
    for (var i = 0; i < sel.options.length; i++) {
      if (sel.options[i].value === id) {
        drafts.forEach(function (d) {
          if (d.id === id) sel.options[i].textContent = optionLabel(d);
        });
      }
    }
  }

  // Show the Notes tab: wanted = the draft to open (a 📝 Note button). Without
  // one, the tab keeps what the user chose; it starts at "--- Select ---".
  function show(wanted) {
    if (!root) return;
    flush();
    OfficeDrafts.list().then(
      function (list) {
        drafts = list;
        var sel = $("#ntDraft");
        root.querySelector(".nt-for").hidden = false;
        $(".nt-editor").hidden = false;
        $(".nt-empty").hidden = true;
        sel.innerHTML =
          '<option value="">--- Select ---</option>' +
          list
            .map(function (d) {
              return '<option value="' + esc(d.id) + '">' + esc(optionLabel(d)) + "</option>";
            })
            .join("");
        var ids = list.map(function (d) {
          return d.id;
        });
        var pick = [wanted, draftId].filter(function (id) {
          return id && ids.indexOf(id) !== -1;
        })[0] || "";
        select(pick);
      },
      function () {
        $(".nt-empty").hidden = false;
        $(".nt-empty").textContent = "Saved drafts are not available in this browser (private window or storage blocked).";
        $(".nt-editor").hidden = true;
      },
    );
  }

  function select(id) {
    draftId = id || "";
    $("#ntDraft").value = draftId;
    var n = getNote(draftId || FREE);
    $("#ntBody").value = n ? n.text : "";
    status(n ? "Saved " + (window.OfficeDrafts ? OfficeDrafts.when(n.updated) : "") : "");
    $('[data-act="open"]').style.display = draftId ? "" : "none";
    $(".nt-for-hint").textContent = draftId
      ? ""
      : drafts.length
        ? "Select a draft if the note is for one (not required)."
        : "No drafts yet: this note is kept on its own.";
  }

  function renderWords() {
    if (!root) return;
    var groups = wordGroups();
    if (group >= groups.length) group = 0;
    shownSpelling = spelled("ർ", $("#ntBody").value);
    $(".nt-groups").innerHTML = groups
      .map(function (g, i) {
        return (
          '<button type="button" class="sc-chip" data-act="group" data-i="' + i + '" aria-pressed="' +
          (i === group) + '">' + esc(g.name) + "</button>"
        );
      })
      .join("");
    $(".nt-chips").innerHTML = groups.length
      ? groups[group].words
          .map(function (w, i) {
            return (
              '<button type="button" class="nt-word" data-act="word" data-i="' + i + '">' +
              esc(spelled(w, $("#ntBody").value)) + "</button>"
            );
          })
          .join("")
      : '<span class="nt-tip">No words yet. Add them in Settings → Note words.</span>';
  }

  // put the word at the cursor, with a space before and after where needed
  // the user's chillu spelling (ര്‍ or ർ): see OfficePhrases.matchChillu
  function spelled(text, context) {
    return window.OfficePhrases && OfficePhrases.matchChillu ? OfficePhrases.matchChillu(text, context) : text;
  }

  function insertWord(text) {
    var el = $("#ntBody");
    text = spelled(text, el.value);
    var start = el.selectionStart == null ? el.value.length : el.selectionStart;
    var end = el.selectionEnd == null ? start : el.selectionEnd;
    var before = el.value.slice(0, start);
    var after = el.value.slice(end);
    var pre = before && !/\s$/.test(before) ? " " : "";
    var post = after && /^\s/.test(after) ? "" : " ";
    var ins = pre + text + post;
    el.focus();
    el.setSelectionRange(start, end);
    // execCommand keeps Ctrl+Z (undo) working; fall back to setting the value
    var ok = false;
    inserting = true;
    try {
      ok = document.execCommand("insertText", false, ins);
    } catch (e) {}
    inserting = false;
    if (!ok) {
      el.value = before + ins + after;
      el.setSelectionRange(start + ins.length, start + ins.length);
      el.dispatchEvent(new Event("input", { bubbles: true }));
    }
  }

  function noteHtml(text) {
    return text
      .trim()
      .split(/\n\s*\n/)
      .map(function (p) {
        return "<p>" + esc(p.trim()).replace(/\n/g, "<br>") + "</p>";
      })
      .join("");
  }

  function copyNote() {
    flush();
    var text = $("#ntBody").value.trim();
    if (!text) {
      status("The note is empty.", "error");
      return;
    }
    var html = noteHtml(text);
    var done = function () {
      status("✓ Copied. Paste it in the eOffice note sheet (Ctrl+V).", "ok");
    };
    var fallback = function () {
      var holder = document.createElement("div");
      holder.contentEditable = "true";
      holder.style.cssText = "position:fixed;left:-9999px;top:0;";
      holder.innerHTML = html;
      document.body.appendChild(holder);
      var range = document.createRange();
      range.selectNodeContents(holder);
      var s = window.getSelection();
      s.removeAllRanges();
      s.addRange(range);
      var ok = false;
      try {
        ok = document.execCommand("copy");
      } catch (e) {}
      s.removeAllRanges();
      document.body.removeChild(holder);
      if (ok) done();
      else status("Could not copy. Select the note and press Ctrl+C.", "error");
    };
    try {
      if (navigator.clipboard && window.ClipboardItem) {
        navigator.clipboard
          .write([
            new ClipboardItem({
              "text/html": new Blob([html], { type: "text/html" }),
              "text/plain": new Blob([text], { type: "text/plain" }),
            }),
          ])
          .then(done, fallback);
        return;
      }
    } catch (e) {}
    fallback();
  }

  function onClick(e) {
    var b = e.target.closest("[data-act]");
    if (!b || !root.contains(b)) return;
    var act = b.getAttribute("data-act");
    if (act === "group") {
      group = +b.getAttribute("data-i");
      renderWords();
    } else if (act === "word") {
      var g = wordGroups()[group];
      if (g) insertWord(g.words[+b.getAttribute("data-i")]);
    } else if (act === "copy") {
      copyNote();
    } else if (act === "clear") {
      if (!$("#ntBody").value.trim() || !confirm("Clear this note?")) return;
      $("#ntBody").value = "";
      flush();
      status("Note cleared.", "ok");
    } else if (act === "open") {
      flush();
      if (draftId && opts.openDraft) opts.openDraft(draftId);
    }
  }

  /* ── Settings → Note words ── */
  function renderWordsEditor(el) {
    el.innerHTML =
      '<p class="pf-note">The words shown above the note in the Notes tab. One word or sentence per line; ' +
      "a line starting with <strong>#</strong> begins a group (for example <code># English</code>).</p>" +
      '<textarea class="nw-text" rows="16" spellcheck="false" aria-label="Note words"></textarea>' +
      '<div class="backup-actions">' +
      '<button type="button" class="btn-sm btn-sample" data-nw="save">Save words</button>' +
      '<button type="button" class="btn-sm btn-outline" data-nw="reset">Use the starter list</button>' +
      "</div>" +
      '<p class="rd-note nw-status" role="status"></p>';
    var ta = el.querySelector(".nw-text");
    var st = el.querySelector(".nw-status");
    ta.value = wordsText();
    el.onclick = function (e) {
      var b = e.target.closest("[data-nw]");
      if (!b) return;
      if (b.getAttribute("data-nw") === "save") {
        try {
          localStorage.setItem(WORDS_KEY, ta.value.replace(/\r\n/g, "\n").trim());
        } catch (ex) {
          st.textContent = "Could not save. " + ex.message;
          st.className = "rd-note nw-status error";
          return;
        }
        st.textContent = "✓ Saved. " + wordGroups().length + " group(s) of words.";
        st.className = "rd-note nw-status ok";
      } else {
        if (!confirm("Replace your note words with the starter list?")) return;
        localStorage.removeItem(WORDS_KEY);
        ta.value = STARTER_WORDS;
        st.textContent = "✓ The starter list is back.";
        st.className = "rd-note nw-status ok";
      }
      renderWords();
    };
  }

  return {
    KEY: KEY,
    WORDS_KEY: WORDS_KEY,
    mount: mount,
    show: show,
    flush: flush,
    hasNote: hasNote,
    getNote: getNote,
    wordGroups: wordGroups,
    renderWordsEditor: renderWordsEditor,
  };
})();
