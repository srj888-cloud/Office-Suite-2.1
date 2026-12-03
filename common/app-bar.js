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

  // after the drafts bar (common/drafts.js) is in place
  window.addEventListener("load", function () {
    setTimeout(build, 0);
  });
  // the template bar and its placeholder line come when the drafts are ready
  document.addEventListener("officedrafts:ready", function () {
    setTimeout(moveInfo, 0);
  });
})();
