/* ══════════════════════════════════════
   Mandaram font loaded from a file
   ══════════════════════════════════════
   Drafts are written in mandaram, but most computers do not have it.
   The font is not part of the suite (its glyphs are (c) C-DIT, Government
   of Kerala), so it is not put on the website. An office loads its own
   copy once in Settings → Header & Logo; it is kept in this browser
   (localStorage "mandaramFont", a data URL) and every page of the suite
   uses it. A computer that has mandaram installed needs nothing. */
var MLFont = (function () {
  var KEY = "mandaramFont";
  var SAMPLE = "മലയാളം ഭരണഭാഷ മാതൃഭാഷ";
  var face = null;
  var ctx = null;

  function width(font) {
    if (!ctx) ctx = document.createElement("canvas").getContext("2d");
    ctx.font = font;
    return ctx.measureText(SAMPLE).width;
  }

  // Is mandaram installed on this computer? Text in "mandaram, X" is as
  // wide as text in plain "X" only when mandaram is missing; two
  // different fallbacks make the test safe.
  function systemCheck() {
    try {
      return (
        width("40px mandaram, monospace") !== width("40px monospace") ||
        width("40px mandaram, serif") !== width("40px serif")
      );
    } catch (e) {
      return false;
    }
  }
  // Checked before a loaded copy is added, so it means the computer's own.
  var systemHas = systemCheck();

  function dataUrl() {
    try {
      return localStorage.getItem(KEY);
    } catch (e) {
      return null;
    }
  }

  function register() {
    if (!window.FontFace || !document.fonts) return Promise.resolve(false);
    if (face) {
      try {
        document.fonts.delete(face);
      } catch (e) {}
      face = null;
    }
    var data = dataUrl();
    if (!data) return Promise.resolve(false);
    face = new FontFace("mandaram", "url(" + data + ")");
    document.fonts.add(face);
    return face.load().then(
      function () {
        return true;
      },
      function () {
        return false;
      },
    );
  }

  // Read a .ttf / .otf file, check that it is a font, keep it, use it.
  function saveFile(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onerror = function () {
        reject(new Error("The file could not be read."));
      };
      reader.onload = function () {
        var url = reader.result;
        var test = new FontFace("mandaram-check", "url(" + url + ")");
        test.load().then(
          function () {
            try {
              localStorage.setItem(KEY, url);
            } catch (e) {
              reject(
                new Error(
                  "There is no room left in the browser for the font. Remove a large image (logo or header image) and try again.",
                ),
              );
              return;
            }
            register().then(function () {
              resolve();
            });
          },
          function () {
            reject(new Error("That file is not a font. Please choose Mandaram-Regular.ttf."));
          },
        );
      };
      reader.readAsDataURL(file);
    });
  }

  function remove() {
    try {
      localStorage.removeItem(KEY);
    } catch (e) {}
    return register();
  }

  // Another tab loaded or removed the font.
  window.addEventListener("storage", function (e) {
    if (e.key === KEY || e.key === null) register();
  });

  var ready = register();

  return {
    KEY: KEY,
    systemHas: function () {
      return systemHas;
    },
    loaded: function () {
      return !!dataUrl();
    },
    available: function () {
      return systemHas || !!dataUrl();
    },
    dataUrl: dataUrl,
    saveFile: saveFile,
    remove: remove,
    ready: ready,
  };
})();
