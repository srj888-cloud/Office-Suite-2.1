/* Saved data sheets: Excel workbooks kept in the browser for mail merge.

   Settings -> Data sheets uploads a workbook (.xlsx / .xls, or a .csv, which
   is a workbook with one sheet named after the file); every sheet is
   read and kept in its own database ("officeSuite21data", store "workbooks"),
   apart from the drafts:
     { id, name, fileName, size, uploaded, updated,
       sheets: [{ name, headers: [..], rows: [[..], ..] }],
       file: Blob (the uploaded file, given back by Download) }
   The first row with any value is the column names; the values are the text
   Excel shows (dates as 01-04-2026 when the cell uses the short date format).
   Empty rows are skipped. A change writes localStorage "os21_data_stamp" so
   other tabs and the app frames can refresh.

   In each app, Mail Merge gets a "📚 Saved data…" list of Workbook › Sheet;
   choosing one loads its rows like an uploaded CSV. The choice is kept with
   the draft (OfficeDrafts.setDataSheet) and a template can link a sheet, so
   both load it again by themselves. A link is {wb: id, wbName, sheet}; when
   the id is not found (a template from a colleague) the name is tried.
*/
var OfficeData = (function () {
  var DB_NAME = "officeSuite21data";
  var DB_VERSION = 1;
  var STORE = "workbooks";
  var STAMP = "os21_data_stamp";
  var XLSX_URL = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
  var MAX_SHOWN = 300; // rows shown in the sheet viewer

  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  /* ── storage ── */
  var dbPromise = null;
  function openDb() {
    if (!dbPromise) {
      dbPromise = new Promise(function (resolve, reject) {
        if (!window.indexedDB) {
          reject(new Error("This browser cannot save data sheets (no IndexedDB)."));
          return;
        }
        var req = indexedDB.open(DB_NAME, DB_VERSION);
        req.onupgradeneeded = function () {
          var db = req.result;
          if (!db.objectStoreNames.contains(STORE)) db.createObjectStore(STORE, { keyPath: "id" });
        };
        req.onsuccess = function () {
          resolve(req.result);
        };
        req.onerror = function () {
          dbPromise = null;
          reject(req.error || new Error("Could not open the data sheets."));
        };
      });
    }
    return dbPromise;
  }

  function tx(mode, fn) {
    return openDb().then(function (db) {
      return new Promise(function (resolve, reject) {
        var t = db.transaction(STORE, mode);
        var store = t.objectStore(STORE);
        var out = fn(store);
        t.oncomplete = function () {
          resolve(out && "result" in out ? out.result : out);
        };
        t.onerror = function () {
          reject(t.error || new Error("Could not save the data sheet."));
        };
        t.onabort = function () {
          reject(t.error || new Error("Could not save the data sheet (the browser may be out of space)."));
        };
      });
    });
  }

  // all workbooks, newest first
  function list() {
    return tx("readonly", function (s) {
      return s.getAll();
    }).then(function (all) {
      return (all || []).sort(function (a, b) {
        return (b.updated || 0) - (a.updated || 0);
      });
    });
  }

  function get(id) {
    return tx("readonly", function (s) {
      return s.get(id);
    });
  }

  function changed() {
    try {
      localStorage.setItem(STAMP, String(Date.now()));
    } catch (e) {}
    document.dispatchEvent(new CustomEvent("officedata:changed"));
  }

  function put(wb) {
    return tx("readwrite", function (s) {
      s.put(wb);
    }).then(function () {
      changed();
      return wb;
    });
  }

  function remove(id) {
    return tx("readwrite", function (s) {
      s.delete(id);
    }).then(changed);
  }

  // one sheet as {headers, rows: [{Column: value}]}, the shape mail merge uses
  function sheetData(id, sheetName) {
    return get(id).then(function (wb) {
      if (!wb) return null;
      var sh = (wb.sheets || []).filter(function (x) {
        return x.name === sheetName;
      })[0];
      if (!sh) return null;
      return {
        workbook: wb.name,
        sheet: sh.name,
        headers: sh.headers.slice(),
        rows: sh.rows.map(function (r) {
          var o = {};
          sh.headers.forEach(function (h, i) {
            o[h] = r[i] == null ? "" : String(r[i]);
          });
          return o;
        }),
      };
    });
  }

  /* ── reading a workbook ── */
  var xlsxPromise = null;
  function ensureXlsx() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    if (!xlsxPromise) {
      xlsxPromise = new Promise(function (resolve, reject) {
        var s = document.createElement("script");
        s.src = XLSX_URL;
        s.onload = function () {
          resolve(window.XLSX);
        };
        s.onerror = function () {
          xlsxPromise = null;
          reject(new Error("Could not load the Excel reader. Check the internet connection and try again."));
        };
        document.head.appendChild(s);
      });
    }
    return xlsxPromise;
  }

  function pad(n) {
    return (n < 10 ? "0" : "") + n;
  }

  // the text of one cell, as Excel shows it
  function cellText(c) {
    if (!c || c.t === "z" || c.t === "e") return "";
    if (c.t === "d" && c.v instanceof Date) {
      var z = String(c.z || "");
      // format 14 (the short date): SheetJS writes it US style (m/d/yy);
      // in Kerala it is dd-mm-yyyy
      if (!c.w || !z || /^m+\/d+\/y+$/i.test(z) || z === "14") {
        var d = c.v;
        // SheetJS keeps dates at local midnight; a few hours either side
        // round to the right day
        d = new Date(d.getTime() + 12 * 3600 * 1000);
        return pad(d.getDate()) + "-" + pad(d.getMonth() + 1) + "-" + d.getFullYear();
      }
    }
    // a long number (an account number) in full, not as 1.23457E+11
    if (c.t === "n" && /E\+/.test(String(c.w || "")) && Number.isSafeInteger(c.v)) return String(c.v);
    if (c.w != null) return String(c.w).trim();
    return c.v == null ? "" : String(c.v).trim();
  }

  function colName(i) {
    var s = "";
    i++;
    while (i > 0) {
      var m = (i - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      i = Math.floor((i - 1) / 26);
    }
    return s;
  }

  function readSheet(X, ws, name) {
    if (!ws || !ws["!ref"]) return { name: name, headers: [], rows: [] };
    var range = X.utils.decode_range(ws["!ref"]);
    var all = [];
    for (var r = range.s.r; r <= range.e.r; r++) {
      var row = [];
      var any = false;
      for (var c = range.s.c; c <= range.e.c; c++) {
        var v = cellText(ws[X.utils.encode_cell({ r: r, c: c })]);
        if (v) any = true;
        row.push(v);
      }
      if (any) all.push(row);
    }
    if (!all.length) return { name: name, headers: [], rows: [] };
    var head = all[0];
    // drop columns empty in every row (right of the table, gaps)
    var keep = [];
    for (var k = 0; k < head.length; k++) {
      var used = all.some(function (rw) {
        return rw[k];
      });
      if (used) keep.push(k);
    }
    var seen = {};
    var headers = keep.map(function (k) {
      var h = String(head[k] || "").replace(/\s+/g, " ").trim() || "Column " + colName(k + range.s.c);
      var base = h;
      var n = 2;
      while (seen[h.toLowerCase()]) h = base + " " + n++;
      seen[h.toLowerCase()] = 1;
      return h;
    });
    var rows = all.slice(1).map(function (rw) {
      return keep.map(function (k) {
        return rw[k] || "";
      });
    });
    return { name: name, headers: headers, rows: rows };
  }

  function isCsv(file) {
    return /\.(csv|txt)$/i.test(file.name || "");
  }

  // Cells and merged cells as read ({ r, c, rs, cs } each) without the empty
  // rows and columns around them, and with the same number of cells in every
  // row. null when there is no text at all.
  function trimTable(cells, merges) {
    var r0 = Infinity, c0 = Infinity, r1 = -1, c1 = -1;
    cells.forEach(function (row, r) {
      (row || []).forEach(function (text, c) {
        if (!text) return;
        r0 = Math.min(r0, r);
        c0 = Math.min(c0, c);
        r1 = Math.max(r1, r);
        c1 = Math.max(c1, c);
      });
    });
    if (r1 < 0) return null;
    var out = [];
    for (var r = r0; r <= r1; r++) {
      var row = [];
      for (var c = c0; c <= c1; c++) row.push((cells[r] && cells[r][c]) || "");
      out.push(row);
    }
    var kept = [];
    merges.forEach(function (m) {
      var top = Math.max(m.r, r0), left = Math.max(m.c, c0);
      var rs = Math.min(m.r + m.rs - 1, r1) - top + 1, cs = Math.min(m.c + m.cs - 1, c1) - left + 1;
      if (rs < 1 || cs < 1 || rs * cs < 2) return;
      kept.push({ r: top - r0, c: left - c0, rs: rs, cs: cs });
    });
    return { cells: out, merges: kept };
  }

  // A File -> the tables on its sheets, for the text of a draft:
  // [{ name, cells: [[text]], merges }]; empty sheets are left out
  function readTables(file) {
    var csv = isCsv(file);
    return Promise.all([ensureXlsx(), csv ? file.text() : file.arrayBuffer()]).then(function (res) {
      var X = res[0];
      var wb;
      try {
        wb = csv
          ? X.read(res[1].replace(/^\uFEFF/, ""), { type: "string", raw: true })
          : X.read(new Uint8Array(res[1]), { type: "array", cellDates: true, cellNF: true });
      } catch (e) {
        throw new Error("Could not read " + file.name + ". Is it an Excel or CSV file?");
      }
      var out = [];
      wb.SheetNames.forEach(function (name) {
        var ws = wb.Sheets[name] || {};
        var cells = [];
        Object.keys(ws).forEach(function (k) {
          if (k.charAt(0) === "!") return;
          var text = cellText(ws[k]).replace(/\r\n?/g, "\n");
          if (!text) return;
          var at = X.utils.decode_cell(k);
          (cells[at.r] = cells[at.r] || [])[at.c] = text;
        });
        var table = trimTable(
          cells,
          (ws["!merges"] || []).map(function (m) {
            return { r: m.s.r, c: m.s.c, rs: m.e.r - m.s.r + 1, cs: m.e.c - m.s.c + 1 };
          }),
        );
        if (table) out.push({ name: name, cells: table.cells, merges: table.merges });
      });
      if (!out.length) throw new Error(file.name + " is empty.");
      return out;
    });
  }

  // a File -> {sheets:[..]} (not saved)
  function readFile(file) {
    var csv = isCsv(file);
    return ensureXlsx().then(function (X) {
      return new Promise(function (resolve, reject) {
        var fr = new FileReader();
        fr.onload = function () {
          try {
            var wb = csv
              ? // read as UTF-8 text (Malayalam) and keep every value as typed
                X.read(String(fr.result).replace(/^\uFEFF/, ""), { type: "string", raw: true })
              : X.read(new Uint8Array(fr.result), { type: "array", cellDates: true, cellNF: true });
            var sheets = wb.SheetNames.map(function (n) {
              return readSheet(X, wb.Sheets[n], csv ? baseName(file.name) : n);
            }).filter(function (s) {
              return s.headers.length;
            });
            if (!sheets.length) {
              reject(new Error("No data found in " + file.name + "."));
              return;
            }
            resolve({ sheets: sheets });
          } catch (e) {
            reject(new Error("Could not read " + file.name + ". Is it an Excel or CSV file?"));
          }
        };
        fr.onerror = function () {
          reject(new Error("Could not read " + file.name + "."));
        };
        if (csv) fr.readAsText(file, "utf-8");
        else fr.readAsArrayBuffer(file);
      });
    });
  }

  function newId() {
    return "wb_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  }

  function baseName(fn) {
    return String(fn || "Data").replace(/\.[^.]+$/, "").trim() || "Data";
  }

  // read a file and save it: as a new workbook, or into `into` (the id of a
  // workbook to replace), or into the workbook with the same name
  function upload(file, into) {
    return Promise.all([readFile(file), list()]).then(function (res) {
      var parsed = res[0];
      var all = res[1];
      var now = Date.now();
      var name = baseName(file.name);
      var old = into
        ? all.filter(function (w) {
            return w.id === into;
          })[0]
        : all.filter(function (w) {
            return w.name.toLowerCase() === name.toLowerCase();
          })[0];
      if (old && !into) {
        if (!confirm('A workbook named "' + old.name + '" is already saved. Replace it with ' + file.name + "?")) return null;
      }
      var wb = {
        id: old ? old.id : newId(),
        name: old ? old.name : name,
        fileName: file.name,
        size: file.size,
        uploaded: old ? old.uploaded : now,
        updated: now,
        sheets: parsed.sheets,
        file: file,
      };
      return put(wb).then(function () {
        return { wb: wb, replaced: !!old, before: old };
      });
    });
  }

  function rename(id, name) {
    return get(id).then(function (wb) {
      if (!wb) return;
      wb.name = name;
      return put(wb);
    });
  }

  function download(wb) {
    if (wb.file) {
      var a = document.createElement("a");
      a.href = URL.createObjectURL(wb.file);
      a.download = wb.fileName || wb.name + ".xlsx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(function () {
        URL.revokeObjectURL(a.href);
      }, 5000);
      return Promise.resolve();
    }
    // no copy of the file (restored from a backup): build one from the values
    return ensureXlsx().then(function (X) {
      var book = X.utils.book_new();
      wb.sheets.forEach(function (s) {
        X.utils.book_append_sheet(book, X.utils.aoa_to_sheet([s.headers].concat(s.rows)), s.name.slice(0, 31));
      });
      X.writeFile(book, wb.name + ".xlsx");
    });
  }

  /* ── Settings -> Data sheets ── */
  var ui = null; // {el, open: {wbId, sheet}, q}

  function sizeText(n) {
    if (!n) return "";
    if (n < 1024) return n + " bytes";
    if (n < 1024 * 1024) return Math.round(n / 1024) + " KB";
    return (n / 1024 / 1024).toFixed(1) + " MB";
  }

  function whenText(t) {
    if (!t) return "";
    var d = new Date(t);
    return pad(d.getDate()) + "-" + pad(d.getMonth() + 1) + "-" + d.getFullYear() + " " + d.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
  }

  function status(text, kind) {
    if (!ui) return;
    var st = ui.el.querySelector(".ds-status");
    st.textContent = text || "";
    st.className = "rd-note ds-status" + (kind ? " " + kind : "");
  }

  function sheetSummary(wb) {
    return wb.sheets.length + " sheet" + (wb.sheets.length === 1 ? "" : "s");
  }

  function cardHtml(wb) {
    var open = ui.open && ui.open.wbId === wb.id ? ui.open.sheet : null;
    var chips = wb.sheets
      .map(function (s) {
        var on = open === s.name;
        return (
          '<button type="button" class="ds-sheet' + (on ? " active" : "") + '" data-ds="view" data-sheet="' + esc(s.name) + '"' +
          ' aria-pressed="' + (on ? "true" : "false") + '" title="' + esc(s.headers.join(", ")) + '">' +
          esc(s.name) + ' <small>' + s.rows.length + " row" + (s.rows.length === 1 ? "" : "s") + " · " + s.headers.length + " col</small></button>"
        );
      })
      .join("");
    return (
      '<div class="ds-card" data-id="' + esc(wb.id) + '">' +
      '<div class="ds-head"><div class="ds-title"><strong>📚 ' + esc(wb.name) + "</strong>" +
      '<small>' + esc(wb.fileName || "") + (wb.size ? " · " + sizeText(wb.size) : "") + " · " + sheetSummary(wb) +
      " · updated " + esc(whenText(wb.updated)) + "</small></div>" +
      '<div class="ds-acts">' +
      '<button type="button" class="btn-sm btn-outline" data-ds="replace" title="Upload a newer copy of the Excel file into this workbook">⟳ Replace file</button>' +
      '<button type="button" class="btn-sm btn-outline" data-ds="rename">✎ Rename</button>' +
      '<button type="button" class="btn-sm btn-outline" data-ds="download" title="Download the Excel file">⬇ Download</button>' +
      '<button type="button" class="btn-sm btn-outline ds-del" data-ds="delete" title="Delete this workbook from the browser">🗑</button>' +
      "</div></div>" +
      '<div class="ds-sheets">' + chips + "</div>" +
      (open !== null ? '<div class="ds-view"></div>' : "") +
      "</div>"
    );
  }

  function viewHtml(sh) {
    var q = (ui.q || "").toLowerCase();
    var rows = [];
    sh.rows.forEach(function (r, i) {
      if (!q || r.join(" ").toLowerCase().indexOf(q) !== -1) rows.push({ n: i + 1, r: r });
    });
    var shown = rows.slice(0, MAX_SHOWN);
    return (
      '<div class="ds-view-bar"><input type="search" class="ds-q" placeholder="Search rows" value="' + esc(ui.q || "") + '" aria-label="Search the rows">' +
      '<small>' + (q ? rows.length + " of " + sh.rows.length + " rows" : sh.rows.length + " rows") +
      (rows.length > MAX_SHOWN ? " · first " + MAX_SHOWN + " shown" : "") + "</small>" +
      '<button type="button" class="btn-sm btn-outline" data-ds="close">Close</button></div>' +
      '<div class="ds-table-wrap"><table class="ds-table"><thead><tr><th>#</th>' +
      sh.headers
        .map(function (h) {
          return "<th>" + esc(h) + "</th>";
        })
        .join("") +
      "</tr></thead><tbody>" +
      shown
        .map(function (x) {
          return (
            "<tr><td class=\"ds-n\">" + x.n + "</td>" +
            sh.headers
              .map(function (h, i) {
                return "<td>" + esc(x.r[i]) + "</td>";
              })
              .join("") +
            "</tr>"
          );
        })
        .join("") +
      "</tbody></table></div>"
    );
  }

  var listCache = [];
  function paint() {
    if (!ui) return Promise.resolve();
    return list().then(
      function (all) {
        listCache = all;
        var box = ui.el.querySelector(".ds-list");
        if (!all.length) {
          box.innerHTML =
            '<p class="ds-empty">No data sheets yet. Upload the Excel workbook with your data (staff list, students, suppliers, fund details…). ' +
            "Each sheet can then be used for mail merge.</p>";
          return;
        }
        box.innerHTML = all.map(cardHtml).join("");
        if (ui.open) {
          var wb = all.filter(function (w) {
            return w.id === ui.open.wbId;
          })[0];
          var sh =
            wb &&
            wb.sheets.filter(function (s) {
              return s.name === ui.open.sheet;
            })[0];
          var v = box.querySelector('.ds-card[data-id="' + cssEsc(ui.open.wbId) + '"] .ds-view');
          if (sh && v) v.innerHTML = viewHtml(sh);
          else ui.open = null;
        }
      },
      function (err) {
        ui.el.querySelector(".ds-list").innerHTML = '<p class="ds-empty">' + esc(err.message) + "</p>";
      },
    );
  }

  function cssEsc(s) {
    return window.CSS && CSS.escape ? CSS.escape(s) : String(s).replace(/["\\]/g, "\\$&");
  }

  function findWb(id) {
    return listCache.filter(function (w) {
      return w.id === id;
    })[0];
  }

  function doUpload(file, into) {
    status("Reading " + file.name + "…");
    return upload(file, into).then(
      function (res) {
        if (!res) {
          status("");
          return;
        }
        var wb = res.wb;
        var msg = "✓ " + (res.replaced ? "Replaced" : "Saved") + ' "' + wb.name + '": ' +
          wb.sheets
            .map(function (s) {
              return s.name + " (" + s.rows.length + ")";
            })
            .join(", ") + ".";
        if (res.before) {
          var gone = res.before.sheets
            .map(function (s) {
              return s.name;
            })
            .filter(function (n) {
              return !wb.sheets.some(function (s) {
                return s.name === n;
              });
            });
          if (gone.length) msg += " Sheets no longer in the file: " + gone.join(", ") + ".";
        }
        status(msg, "ok");
        return paint();
      },
      function (err) {
        status(err.message, "error");
      },
    );
  }

  function pickFile(into) {
    var inp = ui.el.querySelector(".ds-file");
    inp.setAttribute("data-into", into || "");
    inp.value = "";
    inp.click();
  }

  function onClick(e) {
    var b = e.target.closest("[data-ds]");
    if (!b) return;
    var act = b.getAttribute("data-ds");
    var card = b.closest(".ds-card");
    var id = card && card.getAttribute("data-id");
    var wb = id && findWb(id);
    if (act === "upload") return pickFile("");
    if (!wb) return;
    if (act === "replace") return pickFile(id);
    if (act === "view") {
      var sheet = b.getAttribute("data-sheet");
      var same = ui.open && ui.open.wbId === id && ui.open.sheet === sheet;
      ui.open = same ? null : { wbId: id, sheet: sheet };
      ui.q = "";
      return paint();
    }
    if (act === "close") {
      ui.open = null;
      return paint();
    }
    if (act === "rename") {
      var name = prompt("Name of the workbook:", wb.name);
      if (name == null) return;
      name = name.trim();
      if (!name || name === wb.name) return;
      var clash = listCache.some(function (w) {
        return w.id !== id && w.name.toLowerCase() === name.toLowerCase();
      });
      if (clash) {
        status('Another workbook is already named "' + name + '".', "error");
        return;
      }
      return rename(id, name).then(function () {
        status('✓ Renamed to "' + name + '".', "ok");
        return paint();
      });
    }
    if (act === "download") {
      return download(wb).catch(function (err) {
        status(err.message, "error");
      });
    }
    if (act === "delete") {
      if (!confirm('Delete the workbook "' + wb.name + '" (' + sheetSummary(wb) + ") from this browser?")) return;
      if (ui.open && ui.open.wbId === id) ui.open = null;
      return remove(id).then(function () {
        status('✓ Deleted "' + wb.name + '".', "ok");
        return paint();
      });
    }
  }

  function renderManager(el) {
    if (!ui || ui.el !== el) {
      ui = { el: el, open: null, q: "" };
      el.innerHTML =
        '<p class="pf-note">Keep your data in one Excel workbook, one table per sheet (staff list, students, suppliers, ' +
        "fund details…). The first row of each sheet has the column names; each row below it is one record. " +
        "Upload the workbook here once: it is kept in this browser, and Mail Merge can use any of its sheets. " +
        "A <strong>CSV</strong> file (for example one tab of a Google Sheet, File → Download → CSV) is kept as a workbook with one sheet. " +
        "When you change the Excel file, use <strong>⟳ Replace file</strong> (or upload a file with the same name) to bring this copy up to date. " +
        "The sheets are in the backup file (<strong>Backup</strong> tab); a restored workbook's ⬇ Download gives a new Excel file with the same values.</p>" +
        '<div class="backup-actions"><button type="button" class="btn-sm btn-sample" data-ds="upload">⬆ Upload workbook</button>' +
        '<input type="file" class="ds-file" accept=".xlsx,.xls,.xlsm,.ods,.csv" hidden></div>' +
        '<p class="rd-note ds-status" role="status"></p>' +
        '<div class="ds-list"></div>';
      el.addEventListener("click", onClick);
      el.querySelector(".ds-file").addEventListener("change", function () {
        var f = this.files && this.files[0];
        if (f) doUpload(f, this.getAttribute("data-into") || "");
      });
      el.addEventListener("input", function (e) {
        if (!e.target.classList.contains("ds-q")) return;
        ui.q = e.target.value;
        var v = el.querySelector(".ds-view");
        var wb = ui.open && findWb(ui.open.wbId);
        var sh =
          wb &&
          wb.sheets.filter(function (s) {
            return s.name === ui.open.sheet;
          })[0];
        if (!v || !sh) return;
        var pos = e.target.selectionStart;
        v.innerHTML = viewHtml(sh);
        var q = v.querySelector(".ds-q");
        q.focus();
        try {
          q.setSelectionRange(pos, pos);
        } catch (ex) {}
      });
    }
    status("");
    return paint();
  }

  // another tab changed the data sheets
  window.addEventListener("storage", function (e) {
    if (e.key === STAMP && ui && !ui.el.closest("[hidden]")) paint();
  });

  /* ── links to a sheet: {wb, wbName, sheet} ── */
  var SEP = "::"; // option values: workbook id + SEP + sheet name (ids have no ':')

  function refLabel(ref) {
    return (ref.wbName || "?") + " › " + ref.sheet;
  }

  // the saved workbook and sheet a link points to, or null
  function resolve(ref, all) {
    if (!ref || !ref.sheet) return null;
    var wb =
      all.filter(function (w) {
        return w.id === ref.wb;
      })[0] ||
      (ref.wbName &&
        all.filter(function (w) {
          return w.name.toLowerCase() === String(ref.wbName).toLowerCase();
        })[0]);
    if (!wb) return null;
    var ok = wb.sheets.some(function (s) {
      return s.name === ref.sheet;
    });
    return ok ? { wb: wb.id, wbName: wb.name, sheet: ref.sheet } : null;
  }

  // <option>s for every saved sheet; first: the "none" option given
  function optionsHtml(all, selected, none) {
    var cur = selected ? resolve(selected, all) : null;
    var html = '<option value="">' + esc(none) + "</option>";
    all.forEach(function (wb) {
      html +=
        '<optgroup label="' + esc(wb.name) + '">' +
        wb.sheets
          .map(function (s) {
            var on = cur && cur.wb === wb.id && cur.sheet === s.name;
            return (
              '<option value="' + esc(wb.id + SEP + s.name) + '"' + (on ? " selected" : "") + ">" +
              esc(s.name) + " (" + s.rows.length + (s.rows.length === 1 ? " row" : " rows") + ")</option>"
            );
          })
          .join("") +
        "</optgroup>";
    });
    // linked to a sheet that is not here: keep the link as an option
    if (selected && !cur) {
      html += '<option value="' + esc((selected.wb || "") + SEP + selected.sheet) + '" data-missing="1" selected>' +
        esc(refLabel(selected)) + " (not saved in this browser)</option>";
    }
    return html;
  }

  // the link an option value stands for
  function refFromValue(value, all, fallback) {
    if (!value) return null;
    var i = value.indexOf(SEP);
    if (i < 0) return null;
    var id = value.slice(0, i);
    var sheet = value.slice(i + SEP.length);
    var wb = all.filter(function (w) {
      return w.id === id;
    })[0];
    if (!wb) return fallback && fallback.sheet === sheet ? fallback : null;
    return { wb: id, wbName: wb.name, sheet: sheet };
  }

  /* ── in an app: Mail Merge from a saved sheet ── */
  function fillPicker() {
    var sel = document.getElementById("mergeSaved");
    if (!sel) return Promise.resolve();
    return list().then(
      function (all) {
        sel.innerHTML = optionsHtml(all, null, all.length ? "📚 Saved data…" : "📚 Saved data (none yet)");
        sel.title = all.length
          ? "Fill the {placeholders} from a sheet saved in Settings → Data sheets"
          : "Upload a workbook in Settings → Data sheets; its sheets are then listed here";
      },
      function (err) {
        // say why instead of hiding the list
        sel.innerHTML = '<option value="">📚 Saved data: not available</option>';
        sel.title = "The saved data sheets could not be read in this browser. " + (err && err.message ? err.message : "");
      },
    );
  }

  // load a linked sheet into Mail Merge; resolves true when loaded
  function loadRef(ref) {
    return list().then(function (all) {
      var r = resolve(ref, all);
      if (!r) {
        showToast(
          "The data sheet “" + refLabel(ref) + "” is not saved in this browser. Upload it in Settings → Data sheets, " +
            "or choose another sheet in Mail merge.",
          "error",
        );
        return false;
      }
      return sheetData(r.wb, r.sheet).then(function (d) {
        if (!d || !d.rows.length) {
          showToast("“" + refLabel(r) + "” has no rows.", "error");
          return false;
        }
        loadMergeRows(d.headers, d.rows, r);
        if (window.OfficeDrafts && OfficeDrafts.setDataSheet) OfficeDrafts.setDataSheet(r);
        return true;
      });
    });
  }

  function initMerge() {
    var controls = document.getElementById("mailMergeControls");
    if (!controls || document.getElementById("mergeSaved") || typeof loadMergeRows !== "function") return;
    var sel = document.createElement("select");
    sel.id = "mergeSaved";
    sel.className = "merge-saved";
    sel.setAttribute("aria-label", "Load a saved data sheet");
    sel.style.cssText = "max-width:230px;padding:4px 6px;border:1px solid #ccd6dd;border-radius:6px;font:inherit;font-size:0.8rem;background:#fff";
    controls.insertBefore(sel, document.getElementById("mergeClearBtn"));
    sel.addEventListener("change", function () {
      var v = sel.value;
      sel.value = "";
      if (!v) return;
      list().then(function (all) {
        var ref = refFromValue(v, all);
        if (ref) loadRef(ref);
      });
    });
    fillPicker();
    window.addEventListener("storage", function (e) {
      if (e.key === STAMP) fillPicker();
    });
    // and again just before it is used, in case a change was missed
    sel.addEventListener("pointerenter", fillPicker);
    // an uploaded file, or Clear: the draft no longer uses a saved sheet
    document.addEventListener("officemerge:loaded", function (e) {
      if (!(e.detail && e.detail.source) && window.OfficeDrafts) OfficeDrafts.setDataSheet(null);
    });
    document.addEventListener("officemerge:cleared", function () {
      if (window.OfficeDrafts) OfficeDrafts.setDataSheet(null);
    });
    // a draft or template that uses a saved sheet: load it now
    var o = window.OfficeDrafts && OfficeDrafts.getOrigin();
    if (o && o.dataSheet) loadRef(o.dataSheet);
  }
  document.addEventListener("officedrafts:ready", initMerge);

  /* ── sheets shared in a templates file ── */
  // the workbooks (only the linked sheets, no file) for these links
  function exportRefs(refs) {
    return list().then(function (all) {
      var byWb = {};
      refs.forEach(function (ref) {
        var r = resolve(ref, all);
        if (!r) return;
        (byWb[r.wb] = byWb[r.wb] || {})[r.sheet] = 1;
      });
      return all
        .filter(function (wb) {
          return byWb[wb.id];
        })
        .map(function (wb) {
          return {
            id: wb.id,
            name: wb.name,
            fileName: wb.fileName || "",
            uploaded: wb.uploaded,
            updated: wb.updated,
            sheets: wb.sheets.filter(function (s) {
              return byWb[wb.id][s.name];
            }),
          };
        });
    });
  }

  function validSheet(s) {
    return s && typeof s.name === "string" && Array.isArray(s.headers) && Array.isArray(s.rows);
  }

  // Save sheets from a templates file. A workbook with the same id (or
  // name) gets the sheets it lacks, and newer copies of the ones it has.
  // Resolves {map: {fileId: localId}, added, updated} (counts of sheets).
  function importShared(wbs) {
    var out = { map: {}, added: 0, updated: 0 };
    if (!Array.isArray(wbs) || !wbs.length) return Promise.resolve(out);
    return list().then(function (all) {
      var jobs = [];
      wbs.forEach(function (inc) {
        if (!inc || !inc.id || !inc.name || !Array.isArray(inc.sheets)) return;
        var sheets = inc.sheets.filter(validSheet);
        if (!sheets.length) return;
        var local =
          all.filter(function (w) {
            return w.id === inc.id;
          })[0] ||
          all.filter(function (w) {
            return w.name.toLowerCase() === String(inc.name).toLowerCase();
          })[0];
        if (!local) {
          var now = Date.now();
          var wb = {
            id: inc.id,
            name: String(inc.name),
            fileName: inc.fileName || "",
            size: 0,
            uploaded: inc.uploaded || now,
            updated: inc.updated || now,
            sheets: sheets,
            file: null,
          };
          all.push(wb);
          out.map[inc.id] = wb.id;
          out.added += sheets.length;
          jobs.push(put(wb));
          return;
        }
        out.map[inc.id] = local.id;
        var copy = Object.assign({}, local, { sheets: local.sheets.slice() });
        var changedHere = false;
        sheets.forEach(function (s) {
          var i = -1;
          copy.sheets.forEach(function (x, k) {
            if (x.name === s.name) i = k;
          });
          if (i === -1) {
            copy.sheets.push(s);
            out.added++;
            changedHere = true;
          } else if ((inc.updated || 0) > (local.updated || 0)) {
            copy.sheets[i] = s;
            out.updated++;
            changedHere = true;
          }
        });
        if (changedHere) {
          // the uploaded file no longer matches: Download builds one from the values
          copy.file = null;
          copy.updated = Math.max(local.updated || 0, inc.updated || 0) || Date.now();
          jobs.push(put(copy));
        }
      });
      return Promise.all(jobs).then(function () {
        return out;
      });
    });
  }

  return {
    list: list,
    get: get,
    sheetData: sheetData,
    upload: upload,
    readFile: readFile,
    readTables: readTables,
    trimTable: trimTable,
    rename: rename,
    remove: remove,
    put: put,
    download: download,
    renderManager: renderManager,
    ensureXlsx: ensureXlsx,
    resolve: resolve,
    refLabel: refLabel,
    optionsHtml: optionsHtml,
    refFromValue: refFromValue,
    loadRef: loadRef,
    exportRefs: exportRefs,
    importShared: importShared,
    STAMP: STAMP,
  };
})();
