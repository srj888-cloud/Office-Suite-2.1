/* e-Office Suite 2.1 - the compact title bar of each app's form.

   One bar instead of a title, a large language switch, a Template row and
   a Mail Merge box:
     [മലയാളം|English] [📑 Template ▾] [📊 Mail merge]    Saved · 📂 Drafts · 📝 Note · ⛶
   The existing controls are MOVED, not rebuilt, so they work as before:
     - the language switch goes into the bar;
     - the Template row (common/templates.js) opens as a small menu under
       the bar;
     - the Mail Merge box stays at the top of the form, shown only when
       "Mail merge" is clicked; while a sheet is loaded the button shows the
       row ("Row 3 / 25").
   The placeholder line ("From template ... Placeholders: {Name}") stays
   visible at the top of the form. Styles: common/app-theme.css.
*/
(function () {
  "use strict";

  var form, header, body, pop, tplBtn, mergeBtn, merge;

  function el(id) {
    return document.getElementById(id);
  }

  function barButton(label, title) {
    var b = document.createElement("button");
    b.type = "button";
    b.className = "ab-btn";
    b.title = title;
    b.innerHTML = '<span class="ab-label"></span><span class="ab-note"></span>';
    b.querySelector(".ab-label").textContent = label;
    return b;
  }

  /* ── Template menu ── */
  function setPop(open) {
    if (!pop) return;
    if (open) {
      pop.style.top = header.offsetTop + header.offsetHeight + 6 + "px";
      pop.hidden = false;
      tplBtn.setAttribute("aria-expanded", "true");
      var first = pop.querySelector("select:not([disabled]), button");
      if (first) first.focus();
    } else {
      pop.hidden = true;
      tplBtn.setAttribute("aria-expanded", "false");
    }
  }

  /* ── Mail merge box ── */
  function mergeLoaded() {
    var panel = el("mergePanel");
    return !!(panel && panel.style.display !== "none");
  }

  function syncMergeButton() {
    if (!mergeBtn) return;
    var ind = el("mergeRowIndicator");
    var loaded = mergeLoaded();
    mergeBtn.classList.toggle("ab-on", loaded || !merge.hidden);
    mergeBtn.setAttribute("aria-expanded", merge.hidden ? "false" : "true");
    mergeBtn.querySelector(".ab-note").textContent =
      loaded && ind ? ind.textContent.replace(/\s+/g, " ").trim() : "";
  }

  function showMerge(open) {
    merge.hidden = !open;
    if (open) {
      // the upload buttons are what you need first
      var controls = el("mailMergeControls");
      if (controls && controls.style.display === "none") controls.style.display = "flex";
      body.scrollTop = 0;
    }
    syncMergeButton();
  }

  /* ── placeholder line stays in sight ── */
  function moveInfo() {
    var info = el("tplInfo");
    if (!info || !body || info.parentNode === body) return;
    info.classList.add("ab-info");
    body.insertBefore(info, merge && merge.parentNode === body ? merge.nextSibling : body.firstChild);
  }

  function build() {
    form = el("formPanel");
    if (!form || form.querySelector(".ab-left")) return;
    header = form.querySelector(".panel-header");
    body = form.querySelector(".panel-body");
    if (!header || !body) return;
    document.documentElement.classList.add("has-app-bar");

    var title = header.querySelector(":scope > span:first-child");
    if (title && !title.classList.contains("draft-bar")) title.classList.add("ab-title");

    var left = document.createElement("div");
    left.className = "ab-left";

    var lang = body.querySelector(".lang-switch");
    if (lang) {
      lang.setAttribute("role", "group");
      lang.setAttribute("aria-label", "Language of the draft");
      left.appendChild(lang);
    }

    var anchor = el("templateSelect") || el("documentType");
    var group = anchor && anchor.closest(".form-group");
    if (group) {
      tplBtn = barButton("Template ▾", "Start from a template, save this form as one, manage templates, or upload a file");
      tplBtn.setAttribute("aria-haspopup", "true");
      tplBtn.setAttribute("aria-expanded", "false");
      pop = document.createElement("div");
      pop.className = "ab-pop";
      pop.id = "abTemplateMenu";
      pop.hidden = true;
      pop.setAttribute("role", "dialog");
      pop.setAttribute("aria-label", "Templates");
      pop.appendChild(group);
      form.insertBefore(pop, body);
      tplBtn.addEventListener("click", function (e) {
        e.stopPropagation();
        setPop(pop.hidden);
      });
      // a template action opens its own window: close the menu
      pop.addEventListener("click", function (e) {
        if (e.target.closest("[data-tpl]")) setPop(false);
      });
      pop.addEventListener("change", function (e) {
        if (e.target.id === "tplStart" && e.target.value) setPop(false);
      });
      left.appendChild(tplBtn);
    }

    merge = body.querySelector(".merge-section");
    if (merge) {
      mergeBtn = barButton("Mail merge", "Fill the {placeholders} from a CSV or Excel sheet, one row at a time");
      mergeBtn.setAttribute("aria-expanded", "false");
      merge.classList.add("ab-merge");
      var label = merge.querySelector(".merge-label");
      if (label) label.classList.add("ab-hide"); // the bar button does this now
      body.insertBefore(merge, body.firstChild);
      merge.hidden = true;
      mergeBtn.addEventListener("click", function () {
        showMerge(merge.hidden);
      });
      left.appendChild(mergeBtn);
      if (window.MutationObserver) {
        new MutationObserver(function () {
          // a sheet was just loaded (e.g. by a template): show the box
          if (mergeLoaded() && merge.hidden && !merge.getAttribute("data-seen")) {
            merge.setAttribute("data-seen", "1");
            merge.hidden = false;
            // with Upload / Saved data, to change the sheet
            var controls = el("mailMergeControls");
            if (controls && controls.style.display === "none") controls.style.display = "flex";
          }
          if (!mergeLoaded()) merge.removeAttribute("data-seen");
          syncMergeButton();
        }).observe(merge, {
          subtree: true,
          childList: true,
          characterData: true,
          attributes: true,
          attributeFilter: ["style"],
        });
      }
      syncMergeButton();
    }

    header.insertBefore(left, header.firstChild);
    buildMenuButton();
    moveInfo();

    document.addEventListener("click", function (e) {
      if (pop && !pop.hidden && !pop.contains(e.target) && !tplBtn.contains(e.target)) setPop(false);
    });
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && pop && !pop.hidden) {
        setPop(false);
        tplBtn.focus();
      }
    });
    window.addEventListener("resize", function () {
      if (pop && !pop.hidden) setPop(true);
    });
  }

  /* ── Copy for eOffice at the top of the preview ──
     The preview bar gets the main action:
       Letter Preview              [Hide ⟩] [📋 Copy for eOffice] [▾]
     "▾" opens the "include sections" ticks and Download Draft, moved from
     the bottom of the form (that block goes away). Alt+C copies from
     anywhere in the app (Ctrl+Shift+C belongs to the browser).
     "Hide ⟩" gives the form the full width; the form bar then shows
     "📋 Copy for eOffice" and "⟨ Preview" (remembered in this browser). */
  var HIDE_KEY = "os21_preview_hidden";
  var origCopy = null;
  var copyPop = null;
  var moreBtn = null;

  function copyNow() {
    if (origCopy) origCopy.click(); // each app's own copy, unchanged
  }

  function setCopyPop(open) {
    if (!copyPop) return;
    var pp = el("previewPanel");
    var ph = pp.querySelector(".panel-header");
    if (open) copyPop.style.top = ph.offsetTop + ph.offsetHeight + 6 + "px";
    copyPop.hidden = !open;
    moreBtn.setAttribute("aria-expanded", open ? "true" : "false");
  }

  function setPreviewHidden(hidden) {
    document.documentElement.classList.toggle("preview-hidden", hidden);
    try {
      if (hidden) localStorage.setItem(HIDE_KEY, "1");
      else localStorage.removeItem(HIDE_KEY);
    } catch (e) {}
    if (hidden) setCopyPop(false);
  }

  function copyButton(cls) {
    var b = document.createElement("button");
    b.type = "button";
    b.className = "ab-copy " + (cls || "");
    b.textContent = "📋 Copy for eOffice";
    b.title = "Copy the draft, ready to paste in eOffice (Alt+C)";
    b.addEventListener("click", copyNow);
    return b;
  }

  function buildPreview() {
    var pp = el("previewPanel");
    var opts = el("copyOptionsPanel");
    if (!pp || !opts || pp.querySelector(".ab-pacts")) return;
    var ph = pp.querySelector(".panel-header");
    var block = opts.parentNode;
    var kids = Array.prototype.slice.call(block.children);
    origCopy = kids.filter(function (b) {
      return b.tagName === "BUTTON" && /Copy Draft/.test(b.textContent);
    })[0];
    var download = kids.filter(function (b) {
      return b.tagName === "BUTTON" && /Download Draft/.test(b.textContent);
    })[0];
    if (!ph || !origCopy) return;

    // the preview bar: its title on the left, the actions on the right
    var title = document.createElement("span");
    title.className = "ab-ptitle";
    title.textContent = ph.textContent.trim();
    ph.textContent = "";
    ph.classList.add("ab-preview-bar");
    ph.appendChild(title);
    var acts = document.createElement("div");
    acts.className = "ab-pacts";
    var hideBtn = barButton("Hide ⟩", "Hide the preview: the form gets the full width");
    hideBtn.addEventListener("click", function () {
      setPreviewHidden(true);
    });
    moreBtn = document.createElement("button");
    moreBtn.type = "button";
    moreBtn.className = "ab-copy ab-copy-more";
    moreBtn.textContent = "▾";
    moreBtn.title = "What to include in the copy, and Download Draft";
    moreBtn.setAttribute("aria-label", "Copy options and Download Draft");
    moreBtn.setAttribute("aria-haspopup", "true");
    moreBtn.setAttribute("aria-expanded", "false");
    moreBtn.addEventListener("click", function (e) {
      e.stopPropagation();
      setCopyPop(copyPop.hidden);
    });
    acts.appendChild(hideBtn);
    var group = document.createElement("span");
    group.className = "ab-copy-group";
    group.appendChild(copyButton());
    group.appendChild(moreBtn);
    acts.appendChild(group);
    ph.appendChild(acts);

    // the menu: section ticks (always open here) and Download Draft
    copyPop = document.createElement("div");
    copyPop.className = "ab-pop ab-pop-right";
    copyPop.hidden = true;
    copyPop.setAttribute("role", "dialog");
    copyPop.setAttribute("aria-label", "Copy options");
    var head = document.createElement("strong");
    head.className = "ab-pop-title";
    head.textContent = "Include in the copy";
    copyPop.appendChild(head);
    var optsHead = opts.firstElementChild;
    if (optsHead && optsHead.id !== "body-copyOptions") optsHead.classList.add("ab-hide");
    var optsBody = el("body-copyOptions");
    if (optsBody) optsBody.style.display = "block";
    opts.classList.add("ab-copy-opts");
    copyPop.appendChild(opts);
    if (download) {
      download.classList.add("ab-download");
      copyPop.appendChild(download);
    }
    pp.insertBefore(copyPop, ph.nextSibling);
    origCopy.classList.add("ab-hide");
    block.classList.add("ab-hide");

    // with the preview hidden, the form bar offers Copy and Preview
    if (header) {
      var show = barButton("⟨ Preview", "Show the preview again");
      show.classList.add("ab-when-hidden");
      show.addEventListener("click", function () {
        setPreviewHidden(false);
      });
      var formCopy = copyButton("ab-when-hidden");
      var bar = header.querySelector(".ab-left");
      if (bar) {
        bar.appendChild(formCopy);
        bar.appendChild(show);
      }
    }
    try {
      if (localStorage.getItem(HIDE_KEY)) setPreviewHidden(true);
    } catch (e) {}

    document.addEventListener("click", function (e) {
      if (!copyPop.hidden && !copyPop.contains(e.target) && !moreBtn.contains(e.target)) setCopyPop(false);
    });
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && !copyPop.hidden) {
        setCopyPop(false);
        moreBtn.focus();
      }
      // Alt+C: Copy for eOffice (e.code: works with Malayalam keyboards too)
      if (e.altKey && !e.ctrlKey && !e.shiftKey && !e.metaKey && e.code === "KeyC") {
        e.preventDefault();
        copyNow();
      }
    });
  }

  /* ── ☰: the suite's menu ──
     Inside the suite (index.html) the title bar and the tabs are hidden on a
     draft tab; ☰ at the left of the form bar (or Alt+M) slides them down.
     The suite says whether they are hidden ("auto") and whether something
     on Home is due (a red dot on ☰). A click or Esc in the app closes them. */
  var menuBtn = null;
  var menuState = { auto: false, due: 0 };
  var inSuite = window.parent !== window;

  function suiteSend(action) {
    if (!inSuite) return;
    try {
      window.parent.postMessage({ type: "officesuite:menu", action: action }, "*");
    } catch (e) {}
  }

  function showMenuState() {
    if (!menuBtn) return;
    menuBtn.hidden = !menuState.auto;
    var dot = menuBtn.querySelector(".ab-menu-dot");
    dot.hidden = !menuState.due;
    menuBtn.title =
      "Menu: the suite's tabs and office profile (Alt+M)" +
      (menuState.due ? ". " + menuState.due + " schedule(s) or reminder(s) due on Home" : "");
  }

  function buildMenuButton() {
    if (!inSuite || !header || menuBtn) return;
    menuBtn = document.createElement("button");
    menuBtn.type = "button";
    menuBtn.className = "ab-btn ab-menu";
    menuBtn.setAttribute("aria-label", "Menu");
    menuBtn.innerHTML = '☰<span class="ab-menu-dot" hidden></span>';
    menuBtn.hidden = true;
    menuBtn.addEventListener("click", function (e) {
      e.stopPropagation();
      suiteSend("toggle");
    });
    header.insertBefore(menuBtn, header.firstChild);
    showMenuState();
    suiteSend("hello");
  }

  if (inSuite) {
    window.addEventListener("message", function (e) {
      var m = e.data;
      if (e.source !== window.parent || !m || m.type !== "officesuite:chrome") return;
      menuState = { auto: !!m.auto, due: +m.due || 0 };
      showMenuState();
    });
    // a click in the app, or Esc, slides the menu away; Alt+M opens or closes it
    document.addEventListener(
      "mousedown",
      function (e) {
        if (!menuBtn || !menuBtn.contains(e.target)) suiteSend("close");
      },
      true,
    );
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape") suiteSend("close");
      if (e.altKey && !e.ctrlKey && !e.shiftKey && !e.metaKey && e.code === "KeyM" && menuState.auto) {
        e.preventDefault();
        suiteSend("toggle");
      }
    });
  }

  // after the drafts bar (common/drafts.js) is in place
  window.addEventListener("load", function () {
    setTimeout(function () {
      build();
      buildPreview();
    }, 0);
  });
  // the template bar and its placeholder line come when the drafts are ready
  document.addEventListener("officedrafts:ready", function () {
    setTimeout(moveInfo, 0);
  });
})();
