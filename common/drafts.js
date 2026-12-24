/* Office Suite - drafts saved in this browser.

   Drafts are kept in the browser's IndexedDB database "officeSuite21"
   (store "drafts"), so no export/import is needed day to day. A draft is
   the same data the app's own JSON export holds, plus a title and times:
     { id, app: "letter" | "notice" | "proceedings", title,
       created, updated, data }

   Storage belongs to this browser on this computer (and to the address the
   app is opened from). Clearing browsing data removes it, so the Drafts
   window offers "Back up all drafts" (one JSON file) and "Restore backup".

   Templates (reusable starting points, saved with Create template) live
   in a second store, "templates": { id, app, name, data, sheetUrl,
   created, updated }. A draft started from a template remembers
   templateId / templateName / sheetUrl (used by mail merge), and dataSheet
   {wb, wbName, sheet}: the saved data sheet its mail merge uses.

   Used by the three apps (auto-save + Drafts window) and by index.html
   (Recent drafts). An app takes part by defining, in its APP settings:
     draftApp             "letter" / "notice" / "proceedings"
     getDraftData()       -> object (what the JSON export holds)
     applyDraftData(data)    fills the form from that object
     draftTitle(data)     -> short title for the list
*/
var OfficeDrafts = (function () {
  // Version 2.1 keeps its own database. The live 2.0 site (same web
  // address, so the same browser storage) uses "officeSuite" at version 1
  // and cannot open it once it is upgraded; see migrateFromOld().
  var DB_NAME = "officeSuite21";
  var DB_VERSION = 1; // drafts + templates
  var OLD_DB = "officeSuite"; // version 2.0's drafts
  var STORE = "drafts";
  var TSTORE = "templates";
  var APP_FILES = {
    letter: "Letter Generator.html",
    notice: "Notice.html",
    proceedings: "Proceedings.html",
  };
  var APP_NAMES = {
    letter: "Letter",
    notice: "Circular / Notice",
    proceedings: "Proceedings",
  };
  var APP_ICONS = { letter: "✉️", notice: "📢", proceedings: "⚖️" };

  /* ── storage ── */
  var dbPromise = null;
  function openDb() {
    if (!dbPromise) {
      dbPromise = new Promise(function (resolve, reject) {
        if (!window.indexedDB) {
          reject(new Error("This browser cannot save drafts (no IndexedDB)."));
          return;
        }
        var created = false;
        var req = indexedDB.open(DB_NAME, DB_VERSION);
        req.onupgradeneeded = function (e) {
          created = e.oldVersion === 0;
          var db = req.result;
          // existing drafts are kept; only missing stores are added
          [STORE, TSTORE].forEach(function (name) {
            if (!db.objectStoreNames.contains(name)) {
              var store = db.createObjectStore(name, { keyPath: "id" });
              store.createIndex("updated", "updated");
              store.createIndex("app", "app");
            }
          });
        };
        req.onblocked = function () {
          reject(new Error("Close the other Office Suite tabs and reload this page to update saved drafts."));
        };
        req.onsuccess = function () {
          var db = req.result;
          if (!created) {
            resolve(db);
            // every start: if the 2.0 database was upgraded again (for
            // example by an old cached copy of 2.1), repair it
            repairOldIfBroken(db);
            return;
          }
          // first start of 2.1 in this browser: bring over the 2.0 drafts
          migrateFromOld(db).then(
            function () {
              resolve(db);
            },
            function () {
              resolve(db);
            },
          );
        };
        req.onerror = function () {
          reject(req.error);
        };
      });
      dbPromise.catch(function () {
        dbPromise = null; // allow a retry later
      });
    }
    return dbPromise;
  }

  /* ── version 2.0's drafts ──
     On the first start of 2.1 in a browser, its drafts (and any templates
     an earlier 2.1 test put there) are copied into this database. If an
     earlier 2.1 had upgraded the 2.0 database to version 2 (which 2.0 can
     no longer open), it is rebuilt at version 1 with its drafts, so the
     2.0 site works again. The 2.0 data is otherwise left untouched. */
  function rawOpen(name, version, upgrade) {
    return new Promise(function (resolve, reject) {
      var q = version ? indexedDB.open(name, version) : indexedDB.open(name);
      q.onupgradeneeded = function () {
        if (upgrade) upgrade(q.result);
      };
      q.onsuccess = function () {
        resolve(q.result);
      };
      q.onerror = function () {
        reject(q.error);
      };
    });
  }
  function readAll(db, store) {
    return new Promise(function (resolve) {
      if (!db.objectStoreNames.contains(store)) {
        resolve([]);
        return;
      }
      var r = db.transaction(store, "readonly").objectStore(store).getAll();
      r.onsuccess = function () {
        resolve(r.result || []);
      };
      r.onerror = function () {
        resolve([]);
      };
    });
  }
  function putAll(db, store, items) {
    return new Promise(function (resolve) {
      if (!items.length) {
        resolve();
        return;
      }
      var tx = db.transaction(store, "readwrite");
      var s = tx.objectStore(store);
      items.forEach(function (i) {
        s.put(i);
      });
      tx.oncomplete = tx.onerror = tx.onabort = function () {
        resolve();
      };
    });
  }
  function oldDbVersion() {
    // only look at the 2.0 database if it exists (opening it would create it)
    if (!indexedDB.databases) return Promise.resolve(0);
    return indexedDB.databases().then(
      function (list) {
        var d = (list || []).filter(function (x) {
          return x.name === OLD_DB;
        })[0];
        return d ? d.version || 0 : 0;
      },
      function () {
        return 0;
      },
    );
  }
  function migrateFromOld(newDb) {
    return oldDbVersion().then(function (v) {
      if (!v) return;
      return rawOpen(OLD_DB).then(function (old) {
        return Promise.all([readAll(old, STORE), readAll(old, TSTORE)]).then(function (both) {
          old.close();
          var drafts = both[0];
          return putAll(newDb, STORE, drafts)
            .then(function () {
              return putAll(newDb, TSTORE, both[1]);
            })
            .then(function () {
              // repair in the background; a 2.0 tab left open only delays it
              if (v >= 2) restoreOldDb(drafts);
            });
        });
      });
    });
  }
  // Later starts: only when the 2.0 database is at version 2 (which 2.0
  // cannot open). Anything in it that 2.1 does not have yet (or has an
  // older copy of) is kept here, then the 2.0 database is rebuilt.
  function repairOldIfBroken(newDb) {
    oldDbVersion().then(function (v) {
      if (v < 2) return;
      return rawOpen(OLD_DB).then(function (old) {
        return Promise.all([readAll(old, STORE), readAll(old, TSTORE)]).then(function (both) {
          old.close();
          return Promise.all([readAll(newDb, STORE), readAll(newDb, TSTORE)]).then(function (mine) {
            function newer(items, have) {
              var byId = {};
              have.forEach(function (h) {
                byId[h.id] = h;
              });
              return items.filter(function (i) {
                return !byId[i.id] || (i.updated || 0) > (byId[i.id].updated || 0);
              });
            }
            return putAll(newDb, STORE, newer(both[0], mine[0]))
              .then(function () {
                return putAll(newDb, TSTORE, newer(both[1], mine[1]));
              })
              .then(function () {
                restoreOldDb(both[0]);
              });
          });
        });
      });
    }).catch(function () {});
  }

  function restoreOldDb(drafts) {
    var del = indexedDB.deleteDatabase(OLD_DB);
    del.onsuccess = function () {
      rawOpen(OLD_DB, 1, function (db) {
        var s = db.createObjectStore(STORE, { keyPath: "id" });
        s.createIndex("updated", "updated");
        s.createIndex("app", "app");
      }).then(function (db) {
        return putAll(db, STORE, drafts).then(function () {
          db.close();
        });
      }, function () {});
    };
  }

  function run(mode, work, storeName) {
    storeName = storeName || STORE;
    return openDb().then(function (db) {
      // another tab upgrading the database closes this connection
      db.onversionchange = function () {
        db.close();
        dbPromise = null;
      };
      return new Promise(function (resolve, reject) {
        var tx = db.transaction(storeName, mode);
        var req = work(tx.objectStore(storeName));
        tx.oncomplete = function () {
          resolve(req ? req.result : undefined);
        };
        tx.onerror = tx.onabort = function () {
          reject(tx.error || new Error("Draft storage error"));
        };
      });
    });
  }

  function get(id) {
    return run("readonly", function (s) {
      return s.get(id);
    });
  }
  function put(draft) {
    return run("readwrite", function (s) {
      return s.put(draft);
    });
  }
  function remove(id) {
    return run("readwrite", function (s) {
      return s.delete(id);
    }).then(function (r) {
      try {
        var notes = JSON.parse(localStorage.getItem(NOTES_KEY) || "{}");
        if (notes && notes[id]) {
          delete notes[id];
          localStorage.setItem(NOTES_KEY, JSON.stringify(notes));
        }
      } catch (e) {}
      return r;
    });
  }
  // newest first; app is optional
  function list(app) {
    return run("readonly", function (s) {
      return s.getAll();
    }).then(function (all) {
      return (all || [])
        .filter(function (d) {
          return !app || d.app === app;
        })
        .sort(function (a, b) {
          return (b.updated || 0) - (a.updated || 0);
        });
    });
  }

  /* templates: same shape of calls as drafts */
  function tplGet(id) {
    return run("readonly", function (s) {
      return s.get(id);
    }, TSTORE);
  }
  // tells the suite page and the open apps that the templates changed (they
  // get a "storage" event; common/templates.js reads the list again)
  var TPL_SIGNAL = "os21_templates_changed";
  function tplChanged(r) {
    try {
      localStorage.setItem(TPL_SIGNAL, newId());
    } catch (e) {}
    return r;
  }
  function tplPut(tpl) {
    return run("readwrite", function (s) {
      return s.put(tpl);
    }, TSTORE).then(tplChanged);
  }
  function tplRemove(id) {
    return run("readwrite", function (s) {
      return s.delete(id);
    }, TSTORE).then(tplChanged);
  }
  // by name (A-Z); app is optional
  function tplList(app) {
    return run("readonly", function (s) {
      return s.getAll();
    }, TSTORE).then(function (all) {
      return (all || [])
        .filter(function (d) {
          return !app || d.app === app;
        })
        .sort(function (a, b) {
          return String(a.name).localeCompare(String(b.name));
        });
    });
  }

  function newId() {
    return (
      Date.now().toString(36) + Math.random().toString(36).slice(2, 8)
    );
  }

  // Ask the browser not to clear our storage when space runs low
  var persistAsked = false;
  function askPersist() {
    if (persistAsked) return;
    persistAsked = true;
    try {
      if (navigator.storage && navigator.storage.persist) {
        navigator.storage.persist();
      }
    } catch (e) {}
  }

  /* ── backup ── */
  // Schedules (Home tab, common/schedules.js) are kept in localStorage; the
  // backup reads and merges them here so an app's Drafts window backs them up too.
  var SCHED_KEY = "os21_schedules";
  // Notes (Notes tab, common/notes.js): { draftId: { text, updated } }, and
  // the word panel's list (only when changed from the starter list)
  var NOTES_KEY = "os21_notes";
  var NOTE_WORDS_KEY = "os21_note_words";
  function readNotes() {
    try {
      var o = JSON.parse(localStorage.getItem(NOTES_KEY) || "{}");
      return o && typeof o === "object" && !Array.isArray(o) ? o : {};
    } catch (e) {
      return {};
    }
  }
  function mergeNotes(incoming) {
    var have = readNotes();
    var n = 0;
    Object.keys(incoming || {}).forEach(function (id) {
      var x = incoming[id];
      if (!x || typeof x.text !== "string") return;
      if (have[id] && (have[id].updated || 0) >= (x.updated || 0)) return;
      have[id] = { text: x.text, updated: x.updated || Date.now() };
      n++;
    });
    if (n) localStorage.setItem(NOTES_KEY, JSON.stringify(have));
    return n;
  }
  // Files (Files tab, common/files.js): [{ key, fileNo, description, status, ... }]
  var FILES_KEY = "os21_files";
  var FILE_PLANS_KEY = "os21_file_plans";
  function readFiles() {
    try {
      var l = JSON.parse(localStorage.getItem(FILES_KEY) || "[]");
      return Array.isArray(l) ? l : [];
    } catch (e) {
      return [];
    }
  }
  // the newer copy of a file wins
  function mergeFiles(incoming) {
    var have = readFiles();
    var n = 0;
    incoming.forEach(function (f) {
      if (!f || typeof f.key !== "string" || !f.key) return;
      for (var i = 0; i < have.length; i++) {
        if (have[i].key === f.key) {
          if ((f.updated || 0) > (have[i].updated || 0)) {
            have[i] = f;
            n++;
          }
          return;
        }
      }
      have.push(f);
      n++;
    });
    if (n) {
      localStorage.setItem(FILES_KEY, JSON.stringify(have));
      document.dispatchEvent(new CustomEvent("officefiles:changed"));
    }
    return n;
  }
  function readSchedules() {
    try {
      var l = JSON.parse(localStorage.getItem(SCHED_KEY) || "[]");
      return Array.isArray(l) ? l : [];
    } catch (e) {
      return [];
    }
  }
  // newer copies win; resolves nothing, returns how many were added or updated
  function mergeSchedules(incoming) {
    var have = readSchedules();
    var n = 0;
    incoming.forEach(function (s) {
      if (!s || !s.id || !s.title || !/^\d{4}-\d{2}-\d{2}$/.test(s.due || "")) return;
      for (var i = 0; i < have.length; i++) {
        if (have[i].id === s.id) {
          if ((s.updated || 0) > (have[i].updated || 0)) {
            have[i] = s;
            n++;
          }
          return;
        }
      }
      have.push(s);
      n++;
    });
    if (n) {
      localStorage.setItem(SCHED_KEY, JSON.stringify(have));
      document.dispatchEvent(new CustomEvent("officeschedules:changed"));
    }
    return n;
  }

  // the saved data sheets (datasheets.js) for the backup file: the values of
  // every sheet, without the uploaded Excel file
  function dataSheetsForBackup() {
    if (!window.OfficeData) return Promise.resolve([]);
    return OfficeData.list().then(
      function (all) {
        return all.map(function (wb) {
          return {
            id: wb.id,
            name: wb.name,
            fileName: wb.fileName || "",
            uploaded: wb.uploaded,
            updated: wb.updated,
            sheets: wb.sheets,
          };
        });
      },
      function () {
        return [];
      },
    );
  }

  function countSheets(wbs) {
    return wbs.reduce(function (n, w) {
      return n + (Array.isArray(w.sheets) ? w.sheets.length : 0);
    }, 0);
  }

  function exportAll() {
    // resolves to { drafts, templates, phrases, schedules, notes, files, sheets } counts (zeros when nothing was saved)
    return Promise.all([list(), tplList(), dataSheetsForBackup()]).then(function (both) {
      var drafts = both[0];
      var templates = both[1];
      var dataSheets = both[2];
      var schedules = readSchedules();
      var files = readFiles();
      var notes = readNotes();
      var noteCount = Object.keys(notes).length;
      var noteWords = localStorage.getItem(NOTE_WORDS_KEY);
      var filePlans = localStorage.getItem(FILE_PLANS_KEY);
      var hasPhrases = window.OfficePhrases && OfficePhrases.isCustom();
      if (!drafts.length && !templates.length && !hasPhrases && !schedules.length && !files.length && !noteCount && noteWords == null && filePlans == null && !dataSheets.length) {
        return { drafts: 0, templates: 0, phrases: 0, schedules: 0, notes: 0, files: 0, sheets: 0 };
      }
      var out = {
        type: "office-suite-drafts",
        version: 2,
        exported: new Date().toISOString(),
        drafts: drafts,
        templates: templates,
      };
      if (schedules.length) out.schedules = schedules;
      if (files.length) out.files = files;
      if (noteCount) out.notes = notes;
      if (noteWords != null) out.noteWords = noteWords;
      if (filePlans != null) out.filePlans = filePlans;
      if (dataSheets.length) out.dataSheets = dataSheets;
      // the phrase list travels with the drafts (only when it was changed)
      if (window.OfficePhrases && OfficePhrases.isCustom()) {
        out.phrases = OfficePhrases.getList();
      }
      var blob = new Blob([JSON.stringify(out, null, 2)], {
        type: "application/json",
      });
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download =
        "office_suite_drafts_" + new Date().toISOString().slice(0, 10) + ".json";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      return {
        drafts: drafts.length,
        templates: templates.length,
        phrases: out.phrases ? out.phrases.length : 0,
        schedules: schedules.length,
        notes: noteCount,
        files: files.length,
        sheets: countSheets(dataSheets),
      };
    });
  }

  // Adds drafts from a backup file. A draft already here is replaced only
  // when the backup copy is newer. Resolves to {added, updated, skipped}.
  function importFile(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () {
        var json;
        try {
          json = JSON.parse(reader.result);
        } catch (e) {
          reject(new Error("Could not read the file. Choose a drafts backup file."));
          return;
        }
        if (!json || json.type !== "office-suite-drafts" || !Array.isArray(json.drafts)) {
          reject(new Error("This is not an Office Suite drafts backup file."));
          return;
        }
        var counts = { added: 0, updated: 0, skipped: 0, phrases: 0, templates: 0, schedules: 0, notes: 0, files: 0, sheets: 0 };
        if (Array.isArray(json.files)) {
          try {
            counts.files = mergeFiles(json.files);
          } catch (e) {}
        }
        if (json.notes && typeof json.notes === "object") {
          try {
            counts.notes = mergeNotes(json.notes);
          } catch (e) {}
        }
        // your own word list stays; the backup's is used when you have none
        if (typeof json.noteWords === "string" && localStorage.getItem(NOTE_WORDS_KEY) == null) {
          try {
            localStorage.setItem(NOTE_WORDS_KEY, json.noteWords);
          } catch (e) {}
        }
        // your own file plans stay; the backup's are used when you have none
        if (typeof json.filePlans === "string" && localStorage.getItem(FILE_PLANS_KEY) == null) {
          try {
            localStorage.setItem(FILE_PLANS_KEY, json.filePlans);
          } catch (e) {}
        }
        if (Array.isArray(json.schedules)) {
          try {
            counts.schedules = mergeSchedules(json.schedules);
          } catch (e) {}
        }
        if (Array.isArray(json.phrases) && window.OfficePhrases) {
          try {
            counts.phrases = OfficePhrases.mergeList(json.phrases);
          } catch (e) {}
        }
        var valid = json.drafts.filter(function (d) {
          return d && d.id && APP_FILES[d.app] && d.data;
        });
        var validTemplates = (Array.isArray(json.templates) ? json.templates : []).filter(function (d) {
          return d && d.id && APP_FILES[d.app] && d.data && d.name;
        });
        // data sheets first: a workbook saved here under another id keeps
        // its id, and the templates' links follow it
        var sheetsIn =
          window.OfficeData && Array.isArray(json.dataSheets)
            ? OfficeData.importShared(json.dataSheets).catch(function () {
                return null;
              })
            : Promise.resolve(null);
        sheetsIn.then(function (res) {
          if (res) {
            counts.sheets = res.added + res.updated;
            validTemplates.forEach(function (t) {
              if (t.dataSheet && res.map[t.dataSheet.wb]) {
                t.dataSheet = Object.assign({}, t.dataSheet, { wb: res.map[t.dataSheet.wb] });
              }
            });
          }
          return Promise.all(
          valid.map(function (d) {
            return get(d.id).then(function (have) {
              if (have && (have.updated || 0) >= (d.updated || 0)) {
                counts.skipped++;
                return;
              }
              counts[have ? "updated" : "added"]++;
              return put(d);
            });
          }).concat(
            validTemplates.map(function (d) {
              return tplGet(d.id).then(function (have) {
                if (have && (have.updated || 0) >= (d.updated || 0)) return;
                counts.templates++;
                return tplPut(d);
              });
            }),
          ),
          );
        }).then(function () {
          askPersist();
          resolve(counts);
        }, reject);
      };
      reader.onerror = function () {
        reject(new Error("Could not read the file."));
      };
      reader.readAsText(file);
    });
  }

  /* ── helpers for lists ── */
  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }
  function when(t) {
    if (!t) return "";
    var d = new Date(t);
    var now = new Date();
    var time = d.toLocaleTimeString("en-IN", { hour: "2-digit", minute: "2-digit" });
    if (d.toDateString() === now.toDateString()) return "Today " + time;
    var y = new Date(now);
    y.setDate(now.getDate() - 1);
    if (d.toDateString() === y.toDateString()) return "Yesterday " + time;
    return (
      d.toLocaleDateString("en-IN", { day: "2-digit", month: "short", year: "numeric" }) +
      " " +
      time
    );
  }

  /* ── inside an app: auto-save and the Drafts window ── */
  var current = null; // the draft being edited
  var origin = null; // { templateId, templateName, sheetUrl } when started from a template
  // {wb, wbName, sheet}: the saved data sheet (datasheets.js) this draft's
  // mail merge uses; kept with the draft so it loads again when reopened
  var dataSheetRef = null;
  var lastJson = null; // what was last saved (or loaded)
  var timer = null;
  var saving = null;
  var pendingStep = null; // "fileKey|stepId": the planner step a new draft is for

  function setStatus(text, kind, tip) {
    var el = document.getElementById("draftStatus");
    if (!el) return;
    el.textContent = text;
    el.title = tip || text || ""; // the bar may cut a long status short
    el.className = "draft-status" + (kind ? " " + kind : "");
  }

  function urlWithDraft(id) {
    var params = new URLSearchParams(location.search);
    if (id) params.set("draft", id);
    else params.delete("draft");
    params.delete("template");
    // a File No. / planner step given by the Files tab is for the first draft only
    params.delete("fileNo");
    params.delete("fstep");
    var q = params.toString();
    return location.pathname + (q ? "?" + q : "");
  }

  // Save now if anything changed. Resolves when stored.
  // the draft's name, or "" when it has no subject / title and no File No.
  function titleOf(data) {
    var t = (APP.draftTitle(data) || "").trim();
    return /^Untitled (letter|proceedings|notice)$/.test(t) ? "" : t;
  }

  // text or tables typed in (not only the details filled from the profile)
  function hasText(data) {
    return ["letterBody", "orderBodyText", "references", "toAddresses", "to", "toItems", "copyTo", "copyToItems", "enclosures", "tables", "excelFiles", "documentTitle", "noticeTitle", "subject"]
      .some(function (k) {
        var v = data[k];
        if (typeof v === "string") return !!v.trim();
        return !!v && Object.keys(v).length > 0;
      });
  }

  // While a template is being made in an empty form (common/templates.js) the
  // form is not kept as a draft. A draft already saved goes on saving.
  var paused = false;
  function pause(on) {
    paused = !!on && !current;
    if (paused) setStatus("New template", "", "This form is for a template; it is not kept as a draft");
    else setStatus("");
  }

  // Something typed that is not saved anywhere: a new draft without a title,
  // or a template not saved yet. Returns what to tell the user, or "".
  function unsavedText() {
    if (current) return "";
    var data;
    try {
      data = APP.getDraftData();
    } catch (e) {
      return "";
    }
    if (JSON.stringify(data) === lastJson || !hasText(data)) return "";
    if (paused) return "The template you are making is not saved yet.";
    return titleOf(data) ? "" : "This draft has no " + titleWord() + ", so it is not saved.";
  }
  function titleWord() {
    return APP.draftApp === "letter" ? "subject" : "title";
  }

  // Before the form is replaced (another draft, a template…): true to go on
  var leaving = false;
  function confirmLeave() {
    var why = unsavedText();
    if (!why) return true;
    if (!confirm(why + "\n\nClick Cancel to go back to it, or OK to go on and lose what you typed.")) return false;
    leaving = true;
    return true;
  }

  function saveNow() {
    clearTimeout(timer);
    timer = null;
    if (saving) return saving.then(saveNow);
    var data;
    try {
      data = APP.getDraftData();
    } catch (e) {
      return Promise.resolve();
    }
    var json = JSON.stringify(data);
    if (json === lastJson) return Promise.resolve();
    if (paused) return Promise.resolve();
    var title = titleOf(data);
    // a new draft is kept once it has a name; one already saved keeps its last name
    if (!title && !current) {
      if (hasText(data)) {
        setStatus("⚠ No " + titleWord(), "error", "Not saved yet: type the " + titleWord() + " (or the File No.) and it is saved automatically");
      } else setStatus("");
      return Promise.resolve();
    }
    var now = Date.now();
    var draft = current
      ? Object.assign({}, current)
      : { id: newId(), app: APP.draftApp, created: now };
    if (!current && origin) {
      if (origin.templateId) {
        draft.templateId = origin.templateId;
        draft.templateName = origin.templateName;
      }
      if (origin.sheetUrl) draft.sheetUrl = origin.sheetUrl;
    }
    draft.title = title || current.title;
    draft.updated = now;
    draft.data = data;
    if (dataSheetRef) draft.dataSheet = dataSheetRef;
    else delete draft.dataSheet;
    setStatus("Saving…");
    saving = put(draft).then(
      function () {
        var isNew = !current;
        current = draft;
        lastJson = json;
        saving = null;
        var at = new Date(now).toLocaleTimeString("en-IN", { hour: "2-digit", minute: "2-digit" });
        setStatus("✓ " + at, "ok", "Saved in this browser at " + at);
        if (isNew) {
          askPersist();
          if (pendingStep) linkToStep(pendingStep, draft.id);
          pendingStep = null;
          // a reload now reopens this draft
          try {
            history.replaceState(history.state, "", urlWithDraft(draft.id));
          } catch (e) {}
        }
      },
      function (err) {
        saving = null;
        setStatus("Not saved", "error");
        showToast("Could not save the draft in this browser. " + (err && err.message ? err.message : ""), "error");
      },
    );
    return saving;
  }

  // Any edit or click (form fields, add/remove buttons, address picker,
  // table tools) schedules a check; saveNow() only writes when the form
  // data actually changed. The Drafts bar and window are ignored.
  function changed(e) {
    var t = e.target;
    if (!t || !t.closest) return;
    if (t.closest(".draft-bar, .draft-actions, .draft-list, .draft-backup, .merge-search, .merge-saved")) return;
    if (e.type === "input" && t.closest("#formPanel")) setStatus("Editing…");
    clearTimeout(timer);
    timer = setTimeout(saveNow, 1500);
  }

  // After "Clear form": keep the saved draft as it was; further typing
  // starts a new draft instead of overwriting it with an empty form.
  function detach() {
    if (typeof APP === "undefined" || !APP.draftApp) return;
    clearTimeout(timer);
    current = null;
    try {
      lastJson = JSON.stringify(APP.getDraftData());
    } catch (e) {}
    setStatus("New draft");
    try {
      history.replaceState(history.state, "", urlWithDraft(null));
    } catch (e) {}
  }

  function goTo(url) {
    saveNow().then(function () {
      if (confirmLeave()) location.href = url;
    });
  }

  function openDraft(id) {
    goTo(urlWithDraft(id));
  }

  function newDraft() {
    goTo(urlWithDraft(null));
  }

  // Start a new draft from a template (the current draft is saved first)
  function openTemplate(id) {
    var url = urlWithDraft(null);
    goTo(url + (url.indexOf("?") === -1 ? "?" : "&") + "template=" + encodeURIComponent(id));
  }

  // Which template (and Google Sheet link, saved data sheet) this draft came from, if any
  function getOrigin() {
    var src = current || origin;
    if ((!src || (!src.templateId && !src.sheetUrl)) && !dataSheetRef) return null;
    src = src || {};
    return {
      templateId: src.templateId || "",
      templateName: src.templateName || "",
      sheetUrl: src.sheetUrl || "",
      dataSheet: dataSheetRef,
    };
  }

  // Remember the saved data sheet mail merge uses for this draft (null: none)
  function setDataSheet(ref) {
    ref = ref && ref.wb && ref.sheet ? { wb: ref.wb, wbName: ref.wbName || "", sheet: ref.sheet } : null;
    if (JSON.stringify(ref) === JSON.stringify(dataSheetRef)) return;
    dataSheetRef = ref;
    if (!current) return; // a new draft takes it on its first save
    var d = Object.assign({}, current);
    if (ref) d.dataSheet = ref;
    else delete d.dataSheet;
    current = d;
    put(d);
  }

  // Remember a Google Sheet link for this draft (and the template it came from)
  function setSheetUrl(url) {
    if (current) {
      current.sheetUrl = url;
      put(current);
    } else {
      origin = Object.assign({}, origin || {}, { sheetUrl: url });
    }
    var o = getOrigin();
    if (o && o.templateId) {
      tplGet(o.templateId).then(function (tpl) {
        if (tpl && tpl.sheetUrl !== url) {
          tpl.sheetUrl = url;
          tplPut(tpl);
        }
      });
    }
  }

  /* ── titles in lists: without the office name in front ── */
  // A subject or title usually starts with the office name ("ഗവ. ആർട്സ് …
  // കോളേജ് ഉദുമ - …"), which pushes the words that matter out of sight in
  // a list. shortTitle() leaves it out (for showing only; the draft keeps
  // its title). Chillu spellings, spaces and punctuation may differ.
  function newChillu(s) {
    return String(s || "")
      .replace(/ര്\u200D/g, "ർ")
      .replace(/ല്\u200D/g, "ൽ")
      .replace(/ള്\u200D/g, "ൾ")
      .replace(/ന്\u200D/g, "ൻ")
      .replace(/ണ്\u200D/g, "ൺ")
      .replace(/ക്\u200D/g, "ൿ");
  }
  var LOOSE_DROP = /[\s.,:;\-–—()'"“”‘’\/|\u200C\u200D]/g;
  function loose(s) {
    return newChillu(s).toLowerCase().replace(LOOSE_DROP, "");
  }

  function officeNames() {
    var out = [];
    ["officeProfile", "rtiProfile"].forEach(function (key) {
      try {
        var p = JSON.parse(localStorage.getItem(key) || "null");
        if (!p) return;
        ["officeName", "officeNameEn"].forEach(function (k) {
          var v = String(p[k] || "").split("\n")[0].trim();
          if (v && out.indexOf(v) === -1) out.push(v);
        });
      } catch (e) {}
    });
    return out.sort(function (a, b) {
      return b.length - a.length;
    });
  }

  function shortTitle(title) {
    var t = newChillu(String(title || "").trim());
    if (!t) return t;
    var names = officeNames();
    for (var n = 0; n < names.length; n++) {
      var want = loose(names[n]);
      if (want.length < 4) continue;
      var have = "";
      for (var i = 0; i < t.length && have.length < want.length; i++) {
        have += t.charAt(i).toLowerCase().replace(LOOSE_DROP, "");
      }
      if (have !== want) continue;
      var rest = t.slice(i).replace(/^[\s.,:;\-–—|\/]+/, "");
      if (rest.length >= 3) return rest;
    }
    return t;
  }

  /* ── clone: a separate copy to edit, the original stays as it is ── */
  var CLONED_KEY = "os21_cloned"; // sessionStorage: the copy just made, so its app says so

  // Save a copy of a draft under a new id. Its note and planner links stay
  // with the original; the template, data sheet and File No. come along.
  function clone(id) {
    return get(id).then(function (d) {
      if (!d) throw new Error("That draft was not found in this browser.");
      var now = Date.now();
      var copy = JSON.parse(JSON.stringify(d));
      copy.id = newId();
      copy.created = now;
      copy.updated = now;
      copy.clonedFrom = d.id;
      copy.clonedTitle = d.title;
      return put(copy).then(function () {
        try {
          sessionStorage.setItem(CLONED_KEY, copy.id);
        } catch (e) {}
        return copy;
      });
    });
  }

  // the question asked before a copy is made (a click by mistake makes none)
  function confirmClone(d) {
    return confirm(
      "Make a copy of the draft “" + shortTitle(d ? d.title : "") + "”?\n\n" +
        "The copy opens for editing; the original stays as it is.",
    );
  }

  // in an app: save what is typed, make the copy and open it here
  function cloneAndOpen(id) {
    id = id || (current && current.id);
    saveNow()
      .then(function () {
        return get(id);
      })
      .then(function (d) {
        if (!confirmClone(d)) return null;
        return clone(id);
      })
      .then(
        function (copy) {
          if (copy) goTo(urlWithDraft(copy.id));
        },
        function (err) {
          showToast("Could not make a copy. " + (err && err.message ? err.message : ""), "error");
        },
      );
  }

  function deleteDraft(id) {
    get(id).then(function (d) {
      if (!d) return;
      if (!confirm('Delete the draft "' + d.title + '"? This cannot be undone.')) return;
      remove(id).then(function () {
        if (current && current.id === id) {
          current = null;
          lastJson = JSON.stringify(APP.getDraftData()); // don't re-save it straight away
          setStatus("Draft deleted");
          try {
            history.replaceState(history.state, "", urlWithDraft(null));
          } catch (e) {}
        }
        showToast("Draft deleted");
        showWindow();
      });
    });
  }

  function showWindow() {
    saveNow().then(function () {
      return list(APP.draftApp);
    }).then(
      function (drafts) {
        var html =
          '<div class="draft-actions">' +
          '<button type="button" class="btn btn-small" onclick="OfficeDrafts.newDraft()">+ New draft</button>' +
          '<button type="button" class="btn btn-small" title="A file saved with Download Draft; it opens as a new draft" onclick="document.getElementById(\'draftFileInput\').click()">📂 Open a draft file</button>' +
          '<input type="file" id="draftFileInput" accept=".json,application/json" hidden onchange="OfficeDrafts.openDraftFile(this)">' +
          '<span class="draft-hint">A draft is saved automatically once it has a ' + titleWord() + ' (or a File No.).</span>' +
          "</div>";
        if (!drafts.length) {
          html += '<p class="draft-empty">No saved drafts yet. Type the ' + titleWord() + ' in the form and the draft is saved here.</p>';
        } else {
          html += '<ul class="draft-list">';
          drafts.forEach(function (d) {
            var isOpen = current && current.id === d.id;
            html +=
              '<li class="draft-item' + (isOpen ? " current" : "") + '">' +
              '<div class="draft-info"><strong title="' + esc(d.title) + '">' + esc(shortTitle(d.title)) + "</strong>" +
              "<small>" + esc(when(d.updated)) + (d.clonedFrom ? " · ⧉ copy" : "") + (isOpen ? " · open now" : "") + "</small></div>" +
              (isOpen
                ? ""
                : '<button type="button" class="btn btn-primary btn-small" onclick="OfficeDrafts.openDraft(\'' + esc(d.id) + "')\">Open</button>") +
              '<button type="button" class="btn btn-small" title="Make a copy to edit; this draft stays as it is" onclick="OfficeDrafts.cloneAndOpen(\'' +
              esc(d.id) + "')\">⧉ Clone</button>" +
              '<button type="button" class="btn btn-danger btn-small" onclick="OfficeDrafts.deleteDraft(\'' + esc(d.id) + "')\">Delete</button>" +
              "</li>";
          });
          html += "</ul>";
        }
        html +=
          '<div class="draft-backup">' +
          '<button type="button" class="btn btn-small" onclick="OfficeDrafts.backup()">Back up drafts &amp; templates</button>' +
          '<button type="button" class="btn btn-small" onclick="document.getElementById(\'draftRestoreInput\').click()">Restore backup</button>' +
          '<input type="file" id="draftRestoreInput" accept=".json,application/json" hidden onchange="OfficeDrafts.restore(this)">' +
          '<span class="draft-hint">One file with the drafts, notes, templates and phrases of all three apps, and the schedules. Keep a copy before clearing browser data or changing computers.</span>' +
          "</div>";
        showModal("My Drafts · " + (APP_NAMES[APP.draftApp] || ""), html);
      },
      function (err) {
        showToast("Could not open saved drafts. " + (err && err.message ? err.message : ""), "error");
      },
    );
  }

  /* ── Open a draft file: one saved with Download Draft, as a new draft ── */
  function appOfData(d) {
    if ("orderBodyText" in d || "documentTitle" in d) return "proceedings";
    if ("noticeTitle" in d) return "notice";
    if ("fromAddress" in d || "toAddresses" in d) return "letter";
    if ("letterBody" in d) return APP.draftApp === "proceedings" ? "letter" : APP.draftApp;
    return "";
  }

  function openDraftFile(input) {
    var file = input.files && input.files[0];
    input.value = "";
    if (!file) return;
    var r = new FileReader();
    r.onload = function () {
      var json = null;
      try {
        json = JSON.parse(r.result);
      } catch (e) {}
      if (!json || typeof json !== "object") {
        showToast("Could not read the file. Choose a file saved with Download Draft.", "error");
        return;
      }
      if (json.type === "office-suite-templates") {
        showToast("This is a templates file. Open it with Template ▾ → 📑 Templates → Upload templates.", "error");
        return;
      }
      if (json.type === "office-suite-drafts") {
        showToast("This is a backup file. Use Restore backup, at the bottom of this window.", "error");
        return;
      }
      var data = Object.assign({}, json.data && typeof json.data === "object" ? json.data : json);
      var app = appOfData(data);
      if (!app) {
        showToast("This is not a draft file. Choose a file saved with Download Draft.", "error");
        return;
      }
      if (app !== APP.draftApp) {
        var name = { letter: "Letter", proceedings: "Proceedings", notice: "Circular" }[app];
        showToast("This is a " + name + " draft. Open it from 📂 Drafts in " + name + ".", "error");
        return;
      }
      if (!json.data) {
        // Proceedings files hold the form itself with these beside it
        delete data.filename;
        delete data.exportDate;
        delete data.version;
      }
      saveNow().then(function () {
        if (!confirmLeave()) return;
        var now = Date.now();
        var draft = {
          id: newId(),
          app: app,
          title: titleOf(data) || String(json.name || json.filename || file.name.replace(/\.json$/i, "")).trim(),
          data: data,
          created: now,
          updated: now,
        };
        return put(draft).then(function () {
          askPersist();
          location.href = urlWithDraft(draft.id);
        });
      }).catch(function (err) {
        leaving = false;
        showToast("Could not open the file. " + (err && err.message ? err.message : ""), "error");
      });
    };
    r.readAsText(file);
  }

  function backup() {
    saveNow()
      .then(exportAll)
      .then(
        function (c) {
          if (!c.drafts && !c.templates && !c.phrases && !c.schedules && !c.notes && !c.files && !c.sheets) {
            showToast("There is nothing to back up yet.", "error");
            return;
          }
          showToast(
            "Backed up " + c.drafts + " draft(s)" +
              (c.templates ? ", " + c.templates + " template(s)" : "") +
              (c.phrases ? ", " + c.phrases + " phrase(s)" : "") +
              (c.notes ? ", " + c.notes + " note(s)" : "") +
              (c.schedules ? ", " + c.schedules + " schedule(s)" : "") +
              (c.files ? ", " + c.files + " file description(s)" : "") +
              (c.sheets ? ", " + c.sheets + " data sheet(s)" : "") + ".",
          );
        },
        function (err) {
          showToast("Could not back up drafts. " + err.message, "error");
        },
      );
  }

  function restore(input) {
    var file = input.files && input.files[0];
    input.value = "";
    if (!file) return;
    importFile(file).then(
      function (c) {
        showToast(
          "Restored: " + c.added + " new, " + c.updated + " updated" +
            (c.skipped ? ", " + c.skipped + " already up to date" : "") +
            (c.templates ? ", " + c.templates + " template(s)" : "") +
            (c.phrases ? ", " + c.phrases + " phrase(s) added" : "") +
            (c.notes ? ", " + c.notes + " note(s)" : "") +
            (c.schedules ? ", " + c.schedules + " schedule(s)" : "") +
              (c.files ? ", " + c.files + " file description(s)" : "") +
              (c.sheets ? ", " + c.sheets + " data sheet(s)" : "") + ".",
        );
        if (document.getElementById("draftRestoreInput")) showWindow();
      },
      function (err) {
        showToast(err.message, "error");
      },
    );
  }

  // Inside the e-Office Suite tabs: ask the suite to open this draft's note
  // (postMessage also works when the pages are opened from disk).
  function openNote() {
    saveNow().then(function () {
      if (!current) {
        showToast("Type the " + titleWord() + " first: the note belongs to a saved draft.", "error");
        return;
      }
      try {
        window.parent.postMessage({ type: "officesuite:note", draft: current.id }, "*");
      } catch (e) {}
    });
  }

  /* ── file numbers (also used by common/files.js) ── */
  var FORMAT = /([A-Za-z][A-Za-z.]*)\s*\/\s*(\d+)\s*\/\s*(\d{4})\s*-\s*([A-Za-z]+\s*\d*)/;

  // the key a file number is grouped by ("" when there is none)
  function fileKey(raw) {
    var s = String(raw == null ? "" : raw).replace(/\s+/g, " ").trim();
    if (!s) return "";
    var m = FORMAT.exec(s);
    if (m) {
      return (
        m[1].replace(/\.$/, "") + "/" + parseInt(m[2], 10) + "/" + m[3] + "-" + m[4].replace(/\s+/g, "")
      ).toUpperCase();
    }
    return s.toUpperCase();
  }

  function isEofficeFormat(raw) {
    return FORMAT.test(String(raw || ""));
  }

  // Where this draft got a File No. it still has unchanged: the draft it is a
  // copy of, or its template. Resolves to { kind, title } or null.
  function fileNoSource(raw) {
    var key = fileKey(raw);
    var from = current && current.clonedFrom;
    var src = current || origin;
    function same(d) {
      var x = (d && d.data) || {};
      return !!key && fileKey(x.refNumber || x.orderNumber) === key;
    }
    return (from ? get(from) : Promise.resolve(null))
      .then(function (d) {
        if (same(d)) return { kind: "copy", title: d.title };
        if (!src || !src.templateId) return null;
        return tplGet(src.templateId).then(function (t) {
          return same(t) ? { kind: "template", title: t.name } : null;
        });
      })
      .catch(function () {
        return null;
      });
  }

  // "📁 File" in the draft bar: the suite opens this draft's file (by its File No.)
  function openFile() {
    var el = document.getElementById("refNumber") || document.getElementById("orderNumber");
    var no = el ? el.value.trim() : "";
    if (!no) {
      showToast("Type the File No. first: a draft's file is found by its number.", "error");
      return;
    }
    saveNow().then(function () {
      try {
        window.parent.postMessage({ type: "officesuite:file", fileNo: no }, "*");
      } catch (e) {}
    });
  }

  function addBar() {
    var header = document.querySelector("#formPanel .panel-header");
    if (!header || document.getElementById("draftStatus")) return;
    var bar = document.createElement("span");
    bar.className = "draft-bar";
    bar.innerHTML =
      '<span id="draftStatus" class="draft-status"></span>' +
      '<button type="button" class="draft-btn" onclick="OfficeDrafts.showWindow()" title="Saved drafts in this browser">📂<span class="db-lbl"> Drafts</span></button>' +
      (window.parent !== window
        ? '<button type="button" class="draft-btn" onclick="OfficeDrafts.openFile()" title="Open this draft\'s file: its planner, reminders and other drafts">📁 File</button>' +
          '<button type="button" class="draft-btn" onclick="OfficeDrafts.openNote()" title="Write the eOffice note for this draft">📝<span class="db-lbl"> Note</span></button>'
        : "");
    var fsBtn = document.getElementById("formFsBtn");
    header.insertBefore(bar, fsBtn || null);
  }

  // The Files tab's "✍ Draft" (common/files.js): the new draft is linked to
  // its planner step once it is saved.
  function linkToStep(ref, draftId) {
    var bar = ref.lastIndexOf("|");
    if (bar < 1) return;
    var key = ref.slice(0, bar);
    var stepId = ref.slice(bar + 1);
    try {
      var list = JSON.parse(localStorage.getItem(FILES_KEY) || "[]");
      var changed = false;
      list.forEach(function (f) {
        if (f.key !== key || !Array.isArray(f.steps)) return;
        f.steps.forEach(function (s) {
          if (s.id === stepId && !s.draftId) {
            s.draftId = draftId;
            changed = true;
          }
        });
        if (changed) f.updated = Date.now();
      });
      if (changed) localStorage.setItem(FILES_KEY, JSON.stringify(list));
    } catch (e) {}
  }

  // Fill the File No. of a new draft (Letter / Circular: refNumber, Proceedings: orderNumber)
  function fillFileNo(fileNo) {
    var el = document.getElementById("refNumber") || document.getElementById("orderNumber");
    if (!el) return;
    el.value = fileNo;
    el.dispatchEvent(new Event("input", { bubbles: true }));
  }

  function initApp() {
    if (typeof APP === "undefined" || !APP.draftApp) return;
    addBar();
    var params = new URLSearchParams(location.search);
    var id = params.get("draft");
    var templateId = !id && params.get("template");
    var fileNo = !id && params.get("fileNo");
    pendingStep = (!id && params.get("fstep")) || null;
    var ready = templateId
      ? tplGet(templateId).then(
          function (tpl) {
            if (!tpl || tpl.app !== APP.draftApp) {
              showToast("That template was not found in this browser.", "error");
              return;
            }
            APP.applyDraftData(tpl.data);
            origin = { templateId: tpl.id, templateName: tpl.name, sheetUrl: tpl.sheetUrl || "" };
            dataSheetRef = tpl.dataSheet || null;
            setStatus("New draft from “" + tpl.name + "”", "ok");
            // for "Recently used" in the Templates window (not a change to the template)
            tplPut(Object.assign({}, tpl, { used: Date.now() })).catch(function () {});
          },
          function (err) {
            showToast("Saved templates are not available in this browser. " + (err && err.message ? err.message : ""), "error");
          },
        )
      : id
      ? get(id).then(
          function (d) {
            if (!d || d.app !== APP.draftApp) {
              showToast("That draft was not found in this browser.", "error");
              try {
                history.replaceState(history.state, "", urlWithDraft(null));
              } catch (e) {}
              return;
            }
            APP.applyDraftData(d.data);
            current = d;
            dataSheetRef = d.dataSheet || null;
            setStatus("Opened " + when(d.updated), "ok");
            var justCloned = null;
            try {
              justCloned = sessionStorage.getItem(CLONED_KEY);
            } catch (e) {}
            if (justCloned === d.id) {
              try {
                sessionStorage.removeItem(CLONED_KEY);
              } catch (e) {}
              setStatus("⧉ Copy", "ok", "This is a copy of “" + (d.clonedTitle || d.title) + "”; the original is kept as it was");
              showToast("You are editing a copy. The original draft “" + (d.clonedTitle || d.title) + "” is kept as it was.");
            }
          },
          function (err) {
            setStatus("Drafts unavailable", "error");
            showToast("Saved drafts are not available in this browser. " + (err && err.message ? err.message : ""), "error");
          },
        )
      : Promise.resolve();
    ready.then(function () {
      if (fileNo) fillFileNo(fileNo);
      try {
        lastJson = JSON.stringify(APP.getDraftData()); // starting point: no save until something changes
      } catch (e) {}
      ["input", "change", "click"].forEach(function (type) {
        document.addEventListener(type, changed, true);
      });
      document.addEventListener("visibilitychange", function () {
        if (document.visibilityState === "hidden") saveNow();
      });
      window.addEventListener("pagehide", saveNow);
      window.addEventListener("beforeunload", function (e) {
        if (leaving || !unsavedText()) return;
        e.preventDefault();
        e.returnValue = "";
      });
      // the template bar and mail merge tools (templates.js) start now
      document.dispatchEvent(new Event("officedrafts:ready"));
    });
  }

  // Templates saved by older versions in the shared "ml_templates" slot
  // (Letter and Notice) are moved to the templates store once.
  function moveOldTemplates() {
    var old;
    try {
      if (localStorage.getItem("ml_templates_moved")) return;
      old = JSON.parse(localStorage.getItem("ml_templates") || "[]");
    } catch (e) {
      return;
    }
    if (!Array.isArray(old) || !old.length) {
      try {
        localStorage.setItem("ml_templates_moved", "1");
      } catch (e) {}
      return;
    }
    tplList().then(function (have) {
      var jobs = [];
      old.forEach(function (o, i) {
        if (!o || !o.data || !o.name) return;
        var d = o.data;
        var app = d.noticeTitle !== undefined || Array.isArray(d.to) ? "notice" : d.toAddresses !== undefined ? "letter" : null;
        if (!app) return;
        var dup = have.some(function (h) {
          return h.app === app && h.name === o.name;
        });
        if (dup) return;
        var now = Date.now() + i;
        jobs.push(tplPut({ id: newId(), app: app, name: String(o.name), data: d, sheetUrl: "", created: now, updated: now }));
      });
      return Promise.all(jobs).then(function () {
        return jobs.length;
      });
    }).then(function (moved) {
      try {
        localStorage.setItem("ml_templates_moved", "1");
      } catch (e) {}
      // let open lists (home page cards, template bar) show them
      if (moved) document.dispatchEvent(new Event("officetemplates:changed"));
    }, function () {});
  }

  // run after each app's own start-up code (window.onload / DOMContentLoaded)
  if (typeof window !== "undefined") {
    window.addEventListener("load", function () {
      setTimeout(initApp, 0);
      setTimeout(moveOldTemplates, 50);
    });
  }

  return {
    APP_FILES: APP_FILES,
    APP_NAMES: APP_NAMES,
    APP_ICONS: APP_ICONS,
    list: list,
    get: get,
    remove: remove,
    exportAll: exportAll,
    importFile: importFile,
    esc: esc,
    when: when,
    saveNow: saveNow,
    pause: pause,
    confirmLeave: confirmLeave,
    openDraftFile: openDraftFile,
    detach: detach,
    showWindow: showWindow,
    openDraft: openDraft,
    newDraft: newDraft,
    deleteDraft: deleteDraft,
    clone: clone,
    confirmClone: confirmClone,
    shortTitle: shortTitle,
    newChillu: newChillu,
    cloneAndOpen: cloneAndOpen,
    backup: backup,
    restore: restore,
    openNote: openNote,
    openFile: openFile,
    fileKey: fileKey,
    isEofficeFormat: isEofficeFormat,
    fileNoSource: fileNoSource,
    // templates
    tplGet: tplGet,
    tplPut: tplPut,
    tplRemove: tplRemove,
    tplList: tplList,
    TPL_SIGNAL: TPL_SIGNAL,
    newId: newId,
    openTemplate: openTemplate,
    getOrigin: getOrigin,
    setSheetUrl: setSheetUrl,
    setDataSheet: setDataSheet,
  };
})();
