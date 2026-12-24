/* e-Office Suite 2.1 - adding a table from Excel (Letter, Circular, Proceedings).

   Upload Excel       a window shows the table before it goes into the draft;
                      a workbook with more sheets gives a choice of sheet.
   Paste from Excel   the same window, for cells copied in Excel (or Google
                      Sheets, Word): no file needed.
   Replace            on a table's card: a corrected file or pasted cells take
                      the place of the table; its place in the text, splits and
                      column alignment stay.

   Files are read by OfficeData.readTables (common/datasheets.js); the table is
   drawn by buildTableHTMLFromData (common/office-core.js). Each app gives
     APP.excelTables = { add(table, name), get(id), replace(id, table, name) }
   where table is { cells, merges } and get returns { align, splits }.
   Styles: common/app-theme.css (.xt-...).
*/
var ExcelTables = (function () {
  "use strict";

  var PREVIEW_ROWS = 25;
  var openBox = null;

  /* ── pasted cells ── */
  // the text of a cell; Excel's HTML is wrapped at any place, so only <br>
  // and paragraphs are line breaks
  function textOf(node) {
    var out = "";
    node.childNodes.forEach(function (n) {
      if (n.nodeType === 3) out += n.nodeValue.replace(/\s+/g, " ");
      else if (n.nodeType !== 1 || /^(STYLE|SCRIPT)$/.test(n.nodeName)) return;
      else if (n.nodeName === "BR") out += "\n";
      else if (/^(P|DIV|LI)$/.test(n.nodeName)) out += "\n" + textOf(n) + "\n";
      else out += textOf(n);
    });
    return out;
  }

  function tidy(text) {
    return text
      .split("\n")
      .map(function (l) {
        return l.replace(/\s+/g, " ").trim();
      })
      .join("\n")
      .replace(/\n{2,}/g, "\n")
      .trim();
  }

  function fromHtml(html) {
    var table = new DOMParser().parseFromString(html, "text/html").querySelector("table");
    if (!table) return null;
    var cells = [];
    var merges = [];
    var taken = {};
    Array.prototype.forEach.call(table.rows, function (tr, r) {
      cells[r] = cells[r] || [];
      var c = 0;
      Array.prototype.forEach.call(tr.cells, function (td) {
        while (taken[r + "," + c]) c++;
        var rs = Math.min(td.rowSpan || 1, table.rows.length - r);
        var cs = td.colSpan || 1;
        for (var i = r; i < r + rs; i++) for (var j = c; j < c + cs; j++) taken[i + "," + j] = true;
        cells[r][c] = tidy(textOf(td));
        if (rs * cs > 1) merges.push({ r: r, c: c, rs: rs, cs: cs });
        c += cs;
      });
    });
    return OfficeData.trimTable(cells, merges);
  }

  // tab-separated text; a cell with line breaks is in quotes
  function fromText(text) {
    if (!/\t|\n./.test(text)) return null;
    var cells = [[""]];
    var row = cells[0];
    var quoted = false;
    text = text.replace(/\r\n?/g, "\n");
    for (var i = 0; i < text.length; i++) {
      var ch = text.charAt(i);
      var k = row.length - 1;
      if (quoted) {
        if (ch !== '"') row[k] += ch;
        else if (text.charAt(i + 1) === '"') row[k] += text.charAt(++i);
        else quoted = false;
      } else if (ch === '"' && row[k] === "") quoted = true;
      else if (ch === "\t") row.push("");
      else if (ch === "\n") cells.push((row = [""]));
      else row[k] += ch;
    }
    return OfficeData.trimTable(
      cells.map(function (rw) {
        return rw.map(tidy);
      }),
      [],
    );
  }

  function fromClipboard(data) {
    var html = data.getData("text/html");
    return (html && fromHtml(html)) || fromText(data.getData("text/plain") || "");
  }

  /* ── the window ── */
  // what to look at before the table is used
  function notes(table) {
    var out = [];
    var all = [].concat.apply([], table.cells);
    if (all.some(function (t) { return /^#+$/.test(t); }))
      out.push("A cell shows only #####: its column is too narrow in Excel. Widen the column and copy again, or upload the file.");
    if (all.some(function (t) { return /^-?\d(\.\d+)?E\+\d+$/i.test(t); }))
      out.push("A long number came shortened (like 1.23E+11). Upload the file instead, or format the column as Text in Excel.");
    if (table.cells.length > 200) out.push("This is a long table (" + table.cells.length + " rows).");
    return out;
  }

  // Resolves to { table, name }, or null when cancelled.
  // o: { title, ok, file, note, align, splits }
  function ask(o) {
    if (openBox) return Promise.resolve(null);
    return new Promise(function (resolve) {
      var sheets = null; // [{ name, cells, merges }]
      var chosen = 0;
      var name = "";
      var box = (openBox = document.createElement("dialog"));
      box.className = "xt-dialog";
      box.setAttribute("aria-labelledby", "xtTitle");
      box.innerHTML =
        '<h3 id="xtTitle"></h3><div class="xt-body"></div><p class="xt-error" role="alert"></p>' +
        '<div class="xt-btns"><button type="button" class="xt-ok" hidden></button><button type="button" class="xt-cancel">Cancel</button></div>' +
        '<input type="file" accept=".xlsx,.xls,.csv" hidden>';
      box.querySelector("h3").textContent = o.title;
      var body = box.querySelector(".xt-body");
      var ok = box.querySelector(".xt-ok");
      var picker = box.querySelector("input[type=file]");
      ok.textContent = o.ok;

      function done(result) {
        if (box.open) box.close();
        box.remove();
        openBox = null;
        resolve(result);
      }
      function error(text) {
        box.querySelector(".xt-error").textContent = text || "";
      }

      function showSource() {
        body.innerHTML =
          "<p>In Excel, select the cells with their headings and copy them (Ctrl+C). Then click in the box and press <b>Ctrl+V</b>.</p>" +
          '<textarea class="xt-paste" rows="3" aria-label="Paste the copied cells here" placeholder="Paste here"></textarea>' +
          '<p>or <button type="button" class="xt-file">Choose an Excel / CSV file</button></p>';
        body.querySelector(".xt-file").onclick = function () {
          picker.click();
        };
        var area = body.querySelector("textarea");
        area.addEventListener("paste", function (e) {
          e.preventDefault();
          var t = null;
          try {
            t = fromClipboard(e.clipboardData);
          } catch (err) {}
          if (!t) return error("That is not a table. Copy more than one cell in Excel, then paste here.");
          showTable([{ name: "", cells: t.cells, merges: t.merges }], "Pasted table");
        });
        // only pasted cells go in the box
        area.addEventListener("input", function () {
          area.value = "";
        });
        area.focus();
      }

      function draw() {
        var t = sheets[chosen];
        var rows = t.cells.length;
        var part = rows > PREVIEW_ROWS + 5;
        var merges = part
          ? t.merges
              .filter(function (m) {
                return m.r < PREVIEW_ROWS;
              })
              .map(function (m) {
                return { r: m.r, c: m.c, rs: Math.min(m.rs, PREVIEW_ROWS - m.r), cs: m.cs };
              })
          : t.merges;
        body.querySelector(".xt-preview").innerHTML = buildTableHTMLFromData(
          part ? t.cells.slice(0, PREVIEW_ROWS) : t.cells,
          [],
          merges,
          o.align,
        );
        body.querySelector(".xt-count").textContent =
          rows + (rows === 1 ? " row, " : " rows, ") + tableColumnCount(t.cells) + " columns" +
          (part ? ". The first " + PREVIEW_ROWS + " rows are shown here; all of them are used." : "");
        body.querySelector(".xt-notes").innerHTML = notes(t)
          .map(function (n) {
            return "<p>⚠ " + escapeHtml(n) + "</p>";
          })
          .join("");
      }

      function showTable(list, from) {
        sheets = list;
        chosen = 0;
        name = from;
        error("");
        body.innerHTML =
          (list.length > 1
            ? '<label class="xt-sheet">Sheet <select>' +
              list
                .map(function (s, i) {
                  return '<option value="' + i + '">' + escapeHtml(s.name) + " (" + s.cells.length + " rows)</option>";
                })
                .join("") +
              "</select></label>"
            : "") +
          '<div class="xt-preview" tabindex="0" aria-label="The table as it will be in the draft"></div>' +
          '<p class="xt-count"></p><div class="xt-notes"></div>' +
          (o.note ? "<p>" + escapeHtml(o.note) + "</p>" : "");
        var sel = body.querySelector("select");
        if (sel)
          sel.onchange = function () {
            chosen = +sel.value;
            draw();
          };
        draw();
        ok.hidden = false;
        (sel || ok).focus();
      }

      function readFile(file) {
        return OfficeData.readTables(file).then(function (list) {
          showTable(list, file.name);
        });
      }

      ok.onclick = function () {
        var s = sheets[chosen];
        done({
          table: { cells: s.cells, merges: s.merges },
          name: name + (sheets.length > 1 ? " › " + s.name : ""),
        });
      };
      box.querySelector(".xt-cancel").onclick = function () {
        done(null);
      };
      box.addEventListener("cancel", function (e) {
        if (e.target !== box) return; // the file picker was closed
        e.preventDefault();
        done(null);
      });
      picker.onchange = function () {
        var file = picker.files[0];
        picker.value = "";
        if (file)
          readFile(file).catch(function (err) {
            error(err.message);
          });
      };

      document.body.appendChild(box);
      if (!o.file) {
        box.showModal();
        showSource();
        return;
      }
      readFile(o.file).then(
        function () {
          box.showModal();
          (body.querySelector("select") || ok).focus();
        },
        function (err) {
          showToast(err.message, "error");
          done(null);
        },
      );
    });
  }

  function add(result) {
    if (!result) return;
    var tag = APP.excelTables.add(result.table, result.name);
    showToast("Table added as " + tag + ". Use Edit Table to change its text or alignment.");
  }

  // one window after the other when more files are chosen
  function upload(files) {
    var list = Array.prototype.slice.call(files);
    return list.reduce(function (before, file) {
      return before
        .then(function () {
          return ask({
            title: "Add table: " + file.name,
            ok: "Insert table",
            file: file,
          });
        })
        .then(add);
    }, Promise.resolve());
  }

  function paste() {
    return ask({ title: "Paste a table from Excel", ok: "Insert table" }).then(add);
  }

  function replace(id) {
    var now = APP.excelTables.get(id) || {};
    return ask({
      title: "Replace table " + String(id).replace("TABLE_", ""),
      ok: "Replace table",
      note: "The table keeps its place in the text, its splits and its column alignment. Changes made in Edit Table are lost.",
      align: now.align,
    }).then(function (result) {
      if (!result) return;
      APP.excelTables.replace(id, result.table, result.name);
      showToast("Table replaced.");
    });
  }

  return { upload: upload, paste: paste, replace: replace, fromHtml: fromHtml, fromText: fromText };
})();
