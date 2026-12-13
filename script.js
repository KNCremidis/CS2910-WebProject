(function () {
  "use strict";

  var MAX_BYTES = 10 * 1024 * 1024; // 10 MB upload limit

  var pageEl = document.getElementById("page");
  var titleEl = document.getElementById("pageTitle");
  var tabList = document.getElementById("tabList");
  var statusEl = document.getElementById("status");
  var countsEl = document.getElementById("counts");
  var fileInput = document.getElementById("fileInput");
  var workspace = document.getElementById("workspace");
  var dropHint = document.getElementById("dropHint");
  var blockType = document.getElementById("blockType");
  var fontName = document.getElementById("fontName");

  // Pages live only in memory, so they disappear when the tab is closed or reloaded.
  var pages = [];
  var current = 0;
  var statusTimer;

  function setStatus(message) {
    statusEl.textContent = message;
    clearTimeout(statusTimer);
    statusTimer = setTimeout(function () { statusEl.textContent = "Ready"; }, 6000);
  }

  function saveCurrent() {
    if (!pages[current]) return;
    pages[current].html = pageEl.innerHTML;
    pages[current].title = titleEl.value.trim() || "Untitled";
  }

  function renderTabs() {
    tabList.textContent = "";
    pages.forEach(function (page, i) {
      var tab = document.createElement("button");
      tab.type = "button";
      tab.textContent = page.title;
      tab.title = page.title;
      if (i === current) tab.setAttribute("aria-current", "page");
      tab.addEventListener("click", function () { showPage(i); });
      tabList.appendChild(tab);
    });
  }

  function showPage(index) {
    saveCurrent();
    current = index;
    pageEl.innerHTML = pages[current].html;
    titleEl.value = pages[current].title;
    renderTabs();
    updateCounts();
    workspace.scrollTop = 0;
  }

  function addPage(title, html) {
    saveCurrent();
    pages.push({ title: title, html: html || "<p><br></p>" });
    showPage(pages.length - 1);
  }

  function deletePage() {
    if (!window.confirm('Delete "' + pages[current].title + '"?')) return;
    pages.splice(current, 1);
    if (pages.length === 0) {
      pages.push({ title: "Page 1", html: "<p><br></p>" });
    }
    current = Math.min(current, pages.length - 1);
    pageEl.innerHTML = pages[current].html;
    titleEl.value = pages[current].title;
    renderTabs();
    updateCounts();
    setStatus("Page deleted");
  }

  function updateCounts() {
    var text = pageEl.innerText.trim();
    var words = text ? text.split(/\s+/).length : 0;
    countsEl.textContent = words + (words === 1 ? " word" : " words") +
      " \u00B7 " + text.length + (text.length === 1 ? " character" : " characters");
  }

  // ---- Importing .docx ----
  function importFile(file) {
    var name = file.name || "Document";
    var lower = name.toLowerCase();

    if (lower.endsWith(".doc") && !lower.endsWith(".docx")) {
      setStatus("Old .doc files can't be opened. In Word, choose Save As > .docx and try again.");
      return;
    }
    if (!lower.endsWith(".docx")) {
      setStatus("Only .docx files can be opened.");
      return;
    }
    if (file.size > MAX_BYTES) {
      setStatus("That file is over 10 MB. Try a smaller document.");
      return;
    }

    setStatus("Opening " + name + "...");
    file.arrayBuffer()
      .then(function (arrayBuffer) { return mammoth.convertToHtml({ arrayBuffer: arrayBuffer }); })
      .then(function (result) {
        addPage(name.replace(/\.docx$/i, ""), result.value || "<p><br></p>");
        var warnings = result.messages.length;
        setStatus(warnings
          ? "Added " + name + ". Some formatting couldn't be carried over (" + warnings + ")."
          : "Added " + name + " as a new page.");
      })
      .catch(function () {
        setStatus("Couldn't read " + name + ". Make sure it's a valid .docx file.");
      });
  }

  document.getElementById("openBtn").addEventListener("click", function () { fileInput.click(); });
  fileInput.addEventListener("change", function () {
    if (fileInput.files.length) importFile(fileInput.files[0]);
    fileInput.value = "";
  });

  // Drag and drop onto the workspace
  var dragDepth = 0;
  workspace.addEventListener("dragenter", function (e) {
    if (!e.dataTransfer || Array.prototype.indexOf.call(e.dataTransfer.types, "Files") === -1) return;
    e.preventDefault();
    dragDepth++;
    dropHint.hidden = false;
  });
  workspace.addEventListener("dragover", function (e) { e.preventDefault(); });
  workspace.addEventListener("dragleave", function () {
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) dropHint.hidden = true;
  });
  workspace.addEventListener("drop", function (e) {
    e.preventDefault();
    dragDepth = 0;
    dropHint.hidden = true;
    if (e.dataTransfer.files.length) importFile(e.dataTransfer.files[0]);
  });

  // ---- Toolbar ----
  document.querySelector(".toolbar").addEventListener("mousedown", function (e) {
    // Keep the text selection in the page when clicking a toolbar button.
    if (e.target.closest("button")) e.preventDefault();
  });
  document.querySelector(".toolbar").addEventListener("click", function (e) {
    var btn = e.target.closest("button");
    if (!btn) return;
    var cmd, value = null;
    if (btn.dataset.cmd) {
      cmd = btn.dataset.cmd;
    } else if (btn.dataset.fore) {
      cmd = "foreColor"; value = btn.dataset.fore;
    } else if (btn.dataset.hilite) {
      cmd = "hiliteColor"; value = btn.dataset.hilite;
    } else {
      return;
    }
    pageEl.focus();
    document.execCommand(cmd, false, value);
    updateCounts();
  });
  fontName.addEventListener("change", function () {
    pageEl.focus();
    document.execCommand("fontName", false, fontName.value);
  });
  blockType.addEventListener("change", function () {
    pageEl.focus();
    document.execCommand("formatBlock", false, blockType.value);
  });
  document.addEventListener("selectionchange", function () {
    if (document.activeElement !== pageEl) return;
    var block = String(document.queryCommandValue("formatBlock")).toUpperCase();
    blockType.value = /^H[1-3]$/.test(block) ? block : "P";

    // Show the font at the cursor if it is one of the four choices.
    var family = String(document.queryCommandValue("fontName")).split(",")[0]
      .replace(/["']/g, "").trim().toLowerCase();
    for (var i = 0; i < fontName.options.length; i++) {
      var first = fontName.options[i].value.split(",")[0].toLowerCase();
      if (first === family) { fontName.selectedIndex = i; return; }
    }
    fontName.selectedIndex = 0;
  });

  // ---- Page-level actions ----
  titleEl.addEventListener("input", function () {
    pages[current].title = titleEl.value.trim() || "Untitled";
    renderTabs();
  });
  document.getElementById("newBtn").addEventListener("click", function () {
    addPage("Page " + (pages.length + 1));
    pageEl.focus();
  });
  document.getElementById("deleteBtn").addEventListener("click", deletePage);

  document.getElementById("downloadBtn").addEventListener("click", function () {
    saveCurrent();
    var title = pages[current].title;
    var doc = "<!DOCTYPE html><html><head><meta charset=\"utf-8\"><title>" +
      title.replace(/</g, "&lt;") + "</title></head><body>" + pages[current].html + "</body></html>";
    var url = URL.createObjectURL(new Blob([doc], { type: "text/html" }));
    var a = document.createElement("a");
    a.href = url;
    a.download = title.replace(/[\\/:*?"<>|]+/g, "_") + ".html";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    setStatus("Downloaded " + a.download);
  });

  pageEl.addEventListener("input", updateCounts);

  // Pages aren't kept between visits, so warn before leaving if there is content.
  window.addEventListener("beforeunload", function (e) {
    saveCurrent();
    var hasContent = pages.some(function (p) {
      return p.html.replace(/<[^>]*>/g, "").trim().length > 0 || /<img|<table/i.test(p.html);
    });
    if (hasContent) { e.preventDefault(); e.returnValue = ""; }
  });

  // Apply colors, highlights and fonts as inline CSS rather than <font> tags.
  document.execCommand("styleWithCSS", false, true);

  // Start with one blank page.
  addPage("Page 1");
})();
