import { useState, useRef, useCallback, useMemo, useEffect } from "react";
import * as XLSX from "xlsx";
import { PublicClientApplication } from "@azure/msal-browser";

// MSAL (Microsoft Authentication Library) config for signing the user into
// their Microsoft account. "common" authority allows both personal and
// work/school accounts. Session is cached in localStorage so a page refresh
// doesn't force a re-login.
const msalConfig = {
  auth: {
    clientId: "0f2e6227-2e8e-4753-9794-a123ee460586",
    authority: "https://login.microsoftonline.com/common",
    redirectUri: window.location.origin,
  },
  cache: {
    cacheLocation: "localStorage",
    storeAuthStateInCookie: true,
  },
};

const msalInstance = new PublicClientApplication(msalConfig);

// Scopes requested at login — read/write mail (to create drafts) and basic
// profile info (to show who's signed in).
const loginRequest = {
  scopes: ["Mail.ReadWrite", "User.Read"],
};

// localStorage keys
const TEMPLATE_STORAGE_KEY = "emerged_saved_templates";
const SIGNATURES_STORAGE_KEY = "emerged_saved_signatures";

// Read the saved-templates library from localStorage. Defensive against
// missing/corrupt data (private browsing, cleared storage, manual tampering)
// so a bad value never crashes the app — it just falls back to an empty list.
function loadSavedTemplates() {
  try {
    const raw = localStorage.getItem(TEMPLATE_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

// Write the full templates array back to localStorage. Called after every
// add/update/delete so the library is always fully persisted (no partial diffs).
function persistSavedTemplates(templates) {
  try {
    localStorage.setItem(TEMPLATE_STORAGE_KEY, JSON.stringify(templates));
  } catch (err) {
    console.error("Could not save templates:", err);
  }
}

// Tracks whether the person has already been shown the onboarding tour once,
// so it only auto-launches on their very first sign-in and not every visit.
const ONBOARDING_STORAGE_KEY = "emerged_onboarding_seen";

function hasSeenOnboarding() {
  try {
    return localStorage.getItem(ONBOARDING_STORAGE_KEY) === "1";
  } catch {
    return false;
  }
}

function markOnboardingSeen() {
  try {
    localStorage.setItem(ONBOARDING_STORAGE_KEY, "1");
  } catch (err) {
    console.error("Could not save onboarding state:", err);
  }
}

// Each step names a wizard page (0 = Upload & Filter, 1 = Write Template)
// and a ref key to spotlight. fallbackRefKey is used when the primary
// target isn't mounted yet (e.g. the filter section only appears once
// filterable columns are detected).

const TOUR_STEPS = [
  {
    page: 0,
    refKey: "uploadZone",
    title: "Step 1: Upload your data file",
    body: "Upload a CSV or Excel file (.csv, .xlsx, .xls) with your recipients. The first row should be column headers, e.g. First_Name, Email, Degree.",
  },

  {
    page: 0,
    refKey: "filterSection",
    fallbackRefKey: "uploadZone", // because the filter section only appears after a file is uploaded and has filterable columns
    title: "Filter who gets the email",
    body: "If your file has columns like Degree, Major, Class or Group, filter dropdowns appear here automatically. Each dropdown narrows the one before it — leave any on \"All\" to include everyone at that level.",
  },

  // write template page
  {
    page: 1,
    refKey: "templateUpload",
    offsetX: -60, // i wanted to move this a bit more to the left
    title: "Upload a pre-designed template",
    body: "Already have a predesigned email designed in Outlook or another editor? Upload an HTML template here and E-merge-D will load it into the email editor for you.",
  },

  {
    page: 1,
    refKey: "insertFields",
    placement: "above", // put the box above so the user can see the fields in the editor
    title: "Insert personalised fields",
    body: "Click a field such as {{First_Name}} or {{Email}} to insert it into your email. When drafts are created, E-merge-D replaces each field with the matching value from your spreadsheet, so every recipient receives a personalised email.",
  },

  {
    page: 1,
    refKey: "toolbar",
    placement: "above",
    title: "Style your email",
    body: "Select text and use the toolbar to format your email. You can make text bold or italic, change colours, adjust alignment, create lists, add links, and insert images.",
  },

  {
    page: 1,
    refKey: "signatureBtn",
    placement: "above",
    title: "Add your signature",
    body: "Save your signature for future emails. Signatures can include formatting, links and images, and can be inserted into your email with a single click.",
  },

  {
    page: 1,
    refKey: "templateLibrary",
    title: "Reuse saved templates",
    body: "Save time by reusing email templates you've created before. Select a saved template here to load it into the editor and make any changes you need.",
  },

  {
    page: 1,
    refKey: "smartAttachments",
    placement: "above",
    title: "Attach a different file per recipient",
    body: "Build a filename pattern from spreadsheet fields and text — like First_Name + \"_\" + Last_Name + \"_Invite\" — then point to the folder holding those files. E-merge-D matches each recipient to their own file automatically.",
  },
  {
    page: 1,
    refKey: "attachmentUpload",
    title: "Attach the same file to everyone",
    body: "Got one file — a flyer, a form, an agenda — that every recipient should receive? Upload it here and it'll be added to every draft, on top of any per-recipient attachment.",
  },

  {
    page: 1,
    refKey: "categoryField",
    title: "Organise drafts with categories",
    body: "Choose an Outlook category for your drafts. Once saved, you can use the category in Outlook to easily identify and manage your mail merge emails.",
  },

  // preview page
  {
    page: 2,
    refKey: "previewControls",
    placement: "above",
    title: "Preview every recipient's email",
    body: "Preview each recipient's email before creating drafts. Use the Previous and Next buttons to move through recipients, or select someone directly from the dropdown list.",
  },

  // save to drafts page
  {
    page: 3,
    refKey: "saveDraftsBtn",
    title: "Create your Outlook drafts",
    body: "The summary above shows how many emails will be created and who will receive them. When you're ready, click Save Drafts to Outlook to generate all drafts. Once complete, open Outlook to review and send them.",
  },
];

// Same load/save pattern as templates above, but for the reusable
// signatures library (used from the ✒️ Signature dropdown in the editor).
function loadSavedSignatures() {
  try {
    const raw = localStorage.getItem(SIGNATURES_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function persistSavedSignatures(signatures) {
  try {
    localStorage.setItem(SIGNATURES_STORAGE_KEY, JSON.stringify(signatures));
  } catch (err) {
    console.error("Could not save signatures:", err);
  }
}

// Reads a CSV/XLSX/XLS file off disk and turns it into { headers, rows }.
// Uses the first row as column headers; defval:"" fills in blank cells so
// every row object has every header key, even if the source cell was empty.
function parseFile(file, callback) {
  const reader = new FileReader();
  reader.onload = (ev) => {
    const workbook = XLSX.read(ev.target.result, { type: "binary" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const data = XLSX.utils.sheet_to_json(sheet, { defval: "", blankrows: true });
    if (data.length === 0) return callback({ headers: [], rows: [] });
    const headers = Object.keys(data[0]);
    callback({ headers, rows: data.map((row, index) => ({ ...row, __sourceRow: index + 2 })) });
  };
  reader.readAsBinaryString(file);
}

// The core mail-merge substitution: swaps every {{Column_Name}} in a
// template string for that recipient's value from their row. If a column
// doesn't exist on the row, the placeholder is left as-is (rather than
// silently becoming blank) so it's obvious in the preview that something's
// misspelled or missing.
function merge(template, row) {
  if (!template) return "";
  return template.replace(/\{\{(\w+)\}\}/g, (_, key) => row[key] ?? `{{${key}}}`);
}

// Looks for a column whose header matches a common "attachment path" naming
// convention, so the per-recipient attachment dropdown can pre-select it
// automatically after a file is uploaded.
function detectAttachmentColumn(headers) {
  const candidates = ["attachment", "attachment_path", "attachments", "file", "file_path", "document"];
  return headers.find(h => candidates.includes(h.toLowerCase().replace(/\s+/g, "_"))) || null;
}

// Builds the full attachment list for one recipient: any per-recipient
// file(s) named in their spreadsheet column (semicolon-separated paths),
// plus every fixed attachment that goes out with every email.
function resolveAttachments(row, attachmentColumn, fixedFiles) {
  const result = [];
  if (attachmentColumn && row[attachmentColumn]) {
    const paths = String(row[attachmentColumn]).split(";").map(s => s.trim()).filter(Boolean);
    paths.forEach(p => result.push({ name: p.split(/[\/\\]/).pop(), path: p, source: "column" }));
  }
  fixedFiles.forEach(f => result.push({ name: f.name, file: f, source: "fixed" }));
  return result;
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result.split(",")[1]);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

async function buildGraphAttachments(attachments) {
  const result = [];
  for (const att of attachments) {
    if (!att.file) continue;
    const contentBytes = await fileToBase64(att.file);
    result.push({
      "@odata.type": "#microsoft.graph.fileAttachment",
      name: att.name,
      contentType: att.file.type || "application/octet-stream",
      contentBytes,
    });
  }
  return result;
}

// When someone uploads a full .html/.htm file as a template, we only want
// what's inside <body> — not the <head>, <html> wrapper, etc. — since that's
// what gets dropped into the editor and eventually the email's HTML body.
function extractBodyFromHtml(html) {
  const match = html.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
  return match ? match[1] : html;
}

// Flags templates that reference images via a local file path (e.g.
// "C:\Users\...\logo.png") rather than a URL or embedded data — those won't
// resolve once the email leaves the person's machine, so we warn about it.
function hasLocalImagePaths(html) {
  return /<img[^>]+src\s*=\s*["'](?!https?:|data:|cid:)[^"']+["']/i.test(html);
}

// Small rounded chip used to display one attachment's filename, with an
// optional × button to remove it (omit onRemove to make it read-only, as
// used in the Step 3 preview where attachments can't be edited).
function AttachmentPill({ name, onRemove }) {
  return (
    <div style={{ display: "inline-flex", alignItems: "center", gap: 6, background: "#f3f2f1", border: "1px solid #d2d0ce", borderRadius: 6, padding: "4px 10px", fontSize: 12 }}>
      <span style={{ color: "#5c2d91" }}>📎</span>
      <span style={{ color: "#323130", maxWidth: 200, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{name}</span>
      {onRemove && <button onClick={onRemove} style={{ background: "none", border: "none", color: "#605e5c", cursor: "pointer", fontSize: 14, lineHeight: 1, padding: "0 2px" }}>×</button>}
    </div>
  );
}

const STEPS = ["Upload & Filter", "Write Template", "Preview Emails", "Save to Drafts"];

// Shared inline-style helpers/constants for the app's Outlook-ish look.
// Kept as plain objects/functions (not a CSS file) since everything here is
// inline styles — btn() takes a variant so buttons stay visually consistent.
const btn = (variant = "primary") => ({
  padding: "8px 18px", borderRadius: 6, border: "1px solid", fontWeight: 600,
  fontSize: 13, cursor: "pointer", display: "inline-flex", alignItems: "center",
  gap: 6, fontFamily: "inherit",
  ...(variant === "primary" ? { background: "#107c10", borderColor: "#107c10", color: "#fff" }
    : variant === "blue" ? { background: "#0078d4", borderColor: "#0078d4", color: "#fff" }
    : variant === "ghost" ? { background: "transparent", borderColor: "#d2d0ce", color: "#605e5c" }
    : { background: "transparent", borderColor: "#d2d0ce", color: "#323130" }),
});

const inputStyle = {
  background: "#ffffff", border: "1px solid #d2d0ce", borderRadius: 6,
  color: "#323130", padding: "8px 12px", fontSize: 13, width: "100%",
  outline: "none", fontFamily: "inherit",
};

const card = {
  background: "#ffffff", border: "1px solid #d2d0ce",
  borderRadius: 10, padding: 24, marginBottom: 20,
};

const labelStyle = {
  fontSize: 12, color: "#deecf9", marginBottom: 6, display: "block", fontWeight: 500,
};

const th = {
  textAlign: "left", padding: "8px 12px", borderBottom: "1px solid #d2d0ce",
  color: "#605e5c", fontSize: 11, fontWeight: 600, letterSpacing: "0.5px", textTransform: "uppercase",
};

const td = {
  padding: "10px 12px", borderBottom: "1px solid #edebe9", color: "#323130", verticalAlign: "top",
};

// ---------------------------------------------------------------------------
// Rich text editor (Outlook-style toolbar, contenteditable based)
//
// Optionally renders a "Signature" dropdown in the toolbar (enableSignatures)
// that lists saved signatures for one-click insert at the cursor, plus a
// "Create new signature..." entry that hands off to the parent (used to open
// the signature-builder modal, which itself renders a RichEditor with
// enableSignatures={false} to avoid nesting the picker inside itself).
// ---------------------------------------------------------------------------
function RichEditor({ html, onChange, editorRef, onFocus, signatures = [], onInsertSignature, onCreateSignature, onDeleteSignature, enableSignatures = false, minHeight = 280, toolbarRef, signatureButtonRef }) {
  const innerRef = useRef(null);
  const savedSelection = useRef(null);
  const [sigMenuOpen, setSigMenuOpen] = useState(false);
  const sigMenuRef = useRef(null);
  const imageFileRef = useRef(null);

  useEffect(() => {
    if (innerRef.current && innerRef.current.innerHTML !== html) {
      innerRef.current.innerHTML = html || "";
    }
  }, [html]);

  useEffect(() => {
    if (editorRef) editorRef.current = innerRef.current;
  }, [editorRef]);

  useEffect(() => {
    if (!sigMenuOpen) return;
    const handler = (e) => {
      if (sigMenuRef.current && !sigMenuRef.current.contains(e.target)) setSigMenuOpen(false);
    };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, [sigMenuOpen]);

  const saveSelection = () => {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && innerRef.current && innerRef.current.contains(sel.anchorNode)) {
      savedSelection.current = sel.getRangeAt(0).cloneRange();
    }
  };

  const restoreSelection = () => {
    if (!savedSelection.current || !innerRef.current) return false;
    innerRef.current.focus();
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(savedSelection.current);
    return true;
  };

  const exec = (cmd, value = null) => {
    restoreSelection();
    document.execCommand(cmd, false, value);
    if (innerRef.current) onChange(innerRef.current.innerHTML);
  };

  const applyFont = (fontFamily) => {
    if (!restoreSelection()) {
      innerRef.current && innerRef.current.focus();
    }
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);

    if (range.collapsed) {
      const span = document.createElement("span");
      span.style.fontFamily = fontFamily;
      span.appendChild(document.createTextNode("\u200B"));
      range.insertNode(span);
      const newRange = document.createRange();
      newRange.setStart(span.firstChild, 1);
      newRange.collapse(true);
      sel.removeAllRanges();
      sel.addRange(newRange);
    } else {
      const span = document.createElement("span");
      span.style.fontFamily = fontFamily;
      span.appendChild(range.extractContents());
      range.insertNode(span);
      const newRange = document.createRange();
      newRange.selectNodeContents(span);
      sel.removeAllRanges();
      sel.addRange(newRange);
    }
    if (innerRef.current) onChange(innerRef.current.innerHTML);
  };

  const applySize = (size) => {
    if (!restoreSelection()) {
      innerRef.current && innerRef.current.focus();
    }
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);

    if (range.collapsed) {
      const span = document.createElement("span");
      span.style.fontSize = size;
      span.appendChild(document.createTextNode("\u200B"));
      range.insertNode(span);
      const newRange = document.createRange();
      newRange.setStart(span.firstChild, 1);
      newRange.collapse(true);
      sel.removeAllRanges();
      sel.addRange(newRange);
    } else {
      const span = document.createElement("span");
      span.style.fontSize = size;
      span.appendChild(range.extractContents());
      range.insertNode(span);
      const newRange = document.createRange();
      newRange.selectNodeContents(span);
      sel.removeAllRanges();
      sel.addRange(newRange);
    }
    if (innerRef.current) onChange(innerRef.current.innerHTML);
  };

  const handleInput = () => {
    if (innerRef.current) onChange(innerRef.current.innerHTML);
  };

  // Opens the OS file picker so the person can grab a photo straight off
  // their machine — read as base64 and embedded directly into the HTML.
  const openImagePicker = () => {
    saveSelection();
    imageFileRef.current && imageFileRef.current.click();
  };

  const handleImageFile = (e) => {
    const file = e.target.files[0];
    e.target.value = "";
    if (!file) return;
    if (!file.type.startsWith("image/")) {
      alert("Please pick an image file.");
      return;
    }
    const reader = new FileReader();
    reader.onload = (ev) => {
      const dataUrl = ev.target.result;
      // Load it once to get its natural size, so the initial box isn't 0x0
      // and starts at a sensible width instead of the image's full pixel size.
      const probe = new Image();
      probe.onload = () => {
        const maxStartWidth = 320;
        let w = probe.naturalWidth || maxStartWidth;
        let h = probe.naturalHeight || maxStartWidth;
        if (w > maxStartWidth) {
          h = Math.round(h * (maxStartWidth / w));
          w = maxStartWidth;
        }
        if (!restoreSelection()) {
          innerRef.current && innerRef.current.focus();
        }
        // Wrap the image in a non-editable, resizable box. contenteditable="false"
        // keeps it as a single atomic unit (selectable/deletable, not text-editable)
        // inside the editor, while `resize: both` gives it a native drag handle in
        // the bottom-right corner. The img fills the box, so dragging the handle
        // resizes the visible image.
        const html =
          `<span contenteditable="false" style="display:inline-block;resize:both;overflow:hidden;` +
          `width:${w}px;height:${h}px;max-width:100%;min-width:24px;min-height:24px;` +
          `line-height:0;vertical-align:bottom;">` +
          `<img src="${dataUrl}" draggable="false" style="width:100%;height:100%;display:block;pointer-events:none;" />` +
          `</span>&nbsp;`;
        document.execCommand("insertHTML", false, html);
        if (innerRef.current) onChange(innerRef.current.innerHTML);
      };
      probe.src = dataUrl;
    };
    reader.readAsDataURL(file);
  };

  const insertSignatureHtml = (htmlToInsert) => {
    if (!restoreSelection()) {
      innerRef.current && innerRef.current.focus();
    }
    document.execCommand("insertHTML", false, htmlToInsert);
    if (innerRef.current) onChange(innerRef.current.innerHTML);
  };

  const ToolbarBtn = ({ onClick, children, title }) => (
    <button
      type="button"
      title={title}
      onMouseDown={(e) => { e.preventDefault(); onClick(); }}
      style={{
        background: "transparent", border: "1px solid transparent",
        color: "#323130", padding: "4px 8px", borderRadius: 4,
        cursor: "pointer", fontSize: 13, fontWeight: 600, minWidth: 28,
      }}
      onMouseEnter={(e) => e.currentTarget.style.background = "#edebe9"}
      onMouseLeave={(e) => e.currentTarget.style.background = "transparent"}
    >
      {children}
    </button>
  );

  const Divider = () => <div style={{ width: 1, alignSelf: "stretch", background: "#d2d0ce", margin: "0 4px" }} />;

  return (
    <div style={{ border: "1px solid #d2d0ce", borderRadius: 6, background: "#ffffff", overflow: "hidden" }}>
      <div ref={toolbarRef} style={{ display: "flex", alignItems: "center", flexWrap: "wrap", gap: 2, padding: "6px 8px", background: "#f3f2f1", borderBottom: "1px solid #d2d0ce" }}>
        <select
          onMouseDown={(e) => { saveSelection(); }}
          onChange={(e) => { applyFont(e.target.value); e.target.value = ""; }}
          defaultValue=""
          style={{ background: "#ffffff", color: "#323130", border: "1px solid #d2d0ce", borderRadius: 4, padding: "3px 6px", fontSize: 12, cursor: "pointer" }}
        >
          <option value="" disabled>Font</option>
          <option value="Arial">Arial</option>
          <option value="Calibri">Calibri</option>
          <option value="Georgia">Georgia</option>
          <option value="Helvetica">Helvetica</option>
          <option value="Times New Roman">Times New Roman</option>
          <option value="Verdana">Verdana</option>
          <option value="Courier New">Courier New</option>
        </select>

        <select
          onMouseDown={(e) => { saveSelection(); }}
          onChange={(e) => { applySize(e.target.value); e.target.value = ""; }}
          defaultValue=""
          style={{ background: "#ffffff", color: "#323130", border: "1px solid #d2d0ce", borderRadius: 4, padding: "3px 6px", fontSize: 12, cursor: "pointer" }}
        >
          <option value="" disabled>Size</option>
          <option value="10px">10</option>
          <option value="12px">12</option>
          <option value="14px">14</option>
          <option value="16px">16</option>
          <option value="18px">18</option>
          <option value="20px">20</option>
          <option value="24px">24</option>
          <option value="28px">28</option>
          <option value="32px">32</option>
          <option value="40px">40</option>
        </select>

        <Divider />

        <ToolbarBtn title="Bold" onClick={() => exec("bold")}><b>B</b></ToolbarBtn>
        <ToolbarBtn title="Italic" onClick={() => exec("italic")}><i>I</i></ToolbarBtn>
        <ToolbarBtn title="Underline" onClick={() => exec("underline")}><u>U</u></ToolbarBtn>
        <ToolbarBtn title="Strikethrough" onClick={() => exec("strikeThrough")}><s>S</s></ToolbarBtn>

        <Divider />

        <input
          type="color"
          title="Text colour"
          onMouseDown={(e) => { e.stopPropagation(); saveSelection(); }}
          onChange={(e) => exec("foreColor", e.target.value)}
          style={{ width: 26, height: 26, padding: 0, border: "1px solid #d2d0ce", background: "transparent", borderRadius: 4, cursor: "pointer" }}
        />

        <Divider />

        <ToolbarBtn title="Bullet list" onClick={() => exec("insertUnorderedList")}>•</ToolbarBtn>
        <ToolbarBtn title="Numbered list" onClick={() => exec("insertOrderedList")}>1.</ToolbarBtn>

        <Divider />

        <ToolbarBtn title="Align left" onClick={() => exec("justifyLeft")}>⯇</ToolbarBtn>
        <ToolbarBtn title="Align center" onClick={() => exec("justifyCenter")}>≡</ToolbarBtn>
        <ToolbarBtn title="Align right" onClick={() => exec("justifyRight")}>⯈</ToolbarBtn>

        <Divider />

        <ToolbarBtn title="Insert link" onClick={() => {
          const url = prompt("Link URL:");
          if (url) exec("createLink", url);
        }}>🔗</ToolbarBtn>

        <ToolbarBtn title="Insert image from your computer" onClick={openImagePicker}>🖼</ToolbarBtn>
        <input
          ref={imageFileRef}
          type="file"
          accept="image/*"
          style={{ display: "none" }}
          onChange={handleImageFile}
        />

        <ToolbarBtn title="Remove formatting" onClick={() => exec("removeFormat")}>⌫</ToolbarBtn>

        {enableSignatures && (
          <>
            <Divider />
            <div
              ref={(el) => { sigMenuRef.current = el; if (signatureButtonRef) signatureButtonRef.current = el; }}
              style={{ position: "relative" }}
            >
              <button
                type="button"
                title="Insert signature"
                onMouseDown={(e) => { e.preventDefault(); saveSelection(); setSigMenuOpen(o => !o); }}
                style={{
                  background: sigMenuOpen ? "#edebe9" : "transparent", border: "1px solid transparent",
                  color: "#323130", padding: "4px 8px", borderRadius: 4,
                  cursor: "pointer", fontSize: 13, fontWeight: 600,
                  display: "inline-flex", alignItems: "center", gap: 4,
                }}
                onMouseEnter={(e) => { if (!sigMenuOpen) e.currentTarget.style.background = "#edebe9"; }}
                onMouseLeave={(e) => { if (!sigMenuOpen) e.currentTarget.style.background = "transparent"; }}
              >
                Signature ▾
              </button>

              {sigMenuOpen && (
                <div style={{
                  position: "absolute", top: "calc(100% + 4px)", left: 0, zIndex: 50,
                  background: "#ffffff", border: "1px solid #d2d0ce", borderRadius: 8,
                  boxShadow: "0 4px 14px rgba(0,0,0,0.15)", minWidth: 220, overflow: "hidden",
                }}>
                  {signatures.length === 0 && (
                    <div style={{ padding: "12px 14px", fontSize: 12, color: "#605e5c", fontStyle: "italic" }}>
                      No signatures yet.
                    </div>
                  )}
                  {signatures.map(sig => (
                    <div
                      key={sig.id}
                      style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8 }}
                      onMouseEnter={(e) => e.currentTarget.style.background = "#deecf9"}
                      onMouseLeave={(e) => e.currentTarget.style.background = "transparent"}
                    >
                      <button
                        type="button"
                        onMouseDown={(e) => { e.preventDefault(); insertSignatureHtml(sig.html); setSigMenuOpen(false); }}
                        style={{
                          flex: 1, textAlign: "left", background: "transparent", border: "none",
                          padding: "9px 14px", fontSize: 13, color: "#323130", cursor: "pointer", fontFamily: "inherit",
                          overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap",
                        }}
                      >
                        {sig.name}
                      </button>
                      {onDeleteSignature && (
                        <button
                          type="button"
                          title="Delete signature"
                          onMouseDown={(e) => { e.preventDefault(); onDeleteSignature(sig.id); }}
                          style={{ background: "none", border: "none", color: "#a19f9d", cursor: "pointer", fontSize: 14, padding: "0 12px", lineHeight: 1 }}
                          onMouseEnter={(e) => e.currentTarget.style.color = "#d13438"}
                          onMouseLeave={(e) => e.currentTarget.style.color = "#a19f9d"}
                        >
                          ×
                        </button>
                      )}
                    </div>
                  ))}
                  <div style={{ borderTop: "1px solid #edebe9" }}>
                    <button
                      type="button"
                      onMouseDown={(e) => { e.preventDefault(); setSigMenuOpen(false); onCreateSignature && onCreateSignature(); }}
                      style={{
                        width: "100%", textAlign: "left", background: "transparent", border: "none",
                        padding: "9px 14px", fontSize: 13, color: "#0078d4", cursor: "pointer", fontFamily: "inherit", fontWeight: 600,
                      }}
                      onMouseEnter={(e) => e.currentTarget.style.background = "#deecf9"}
                      onMouseLeave={(e) => e.currentTarget.style.background = "transparent"}
                    >
                      + Create new signature
                    </button>
                  </div>
                </div>
              )}
            </div>
          </>
        )}
      </div>

      <div
        ref={innerRef}
        contentEditable
        suppressContentEditableWarning
        onInput={handleInput}
        onKeyUp={saveSelection}
        onMouseUp={saveSelection}
        onFocus={onFocus}
        data-field="body"
        style={{
          minHeight, maxHeight: 600, overflow: "auto",
          padding: "14px 16px", color: "#323130", outline: "none",
          fontSize: 14, lineHeight: 1.6,
        }}
      />
    </div>
  );
}

// ---------------------------------------------------------------------------
// Signature creation modal — its own name field + a full RichEditor toolbar.
// Save is disabled until a name is given.
// ---------------------------------------------------------------------------
function SignatureModal({ onClose, onSave }) {
  const [name, setName] = useState("");
  const [body, setBody] = useState("");
  const nameRef = useRef();

  useEffect(() => {
    nameRef.current && nameRef.current.focus();
  }, []);

  const canSave = name.trim().length > 0;

  const handleSave = () => {
    if (!canSave) return;
    onSave({ name: name.trim(), html: body });
  };

  return (
    <div
      style={{
        position: "fixed", inset: 0, background: "rgba(0,0,0,0.45)",
        display: "flex", alignItems: "center", justifyContent: "center",
        zIndex: 1000, padding: 20,
      }}
      onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}
    >
      <div
        style={{
          background: "#ffffff", borderRadius: 10, width: "100%", maxWidth: 640,
          maxHeight: "90vh", overflow: "auto", padding: 24,
          fontFamily: "'Segoe UI', system-ui, sans-serif", color: "#323130",
          boxShadow: "0 10px 40px rgba(0,0,0,0.25)",
        }}
      >
        <div style={{ fontSize: 16, fontWeight: 700, marginBottom: 16 }}>Create Signature</div>

        <div style={{ marginBottom: 16 }}>
          <label style={{ ...labelStyle, color: "#605e5c" }}>Signature name <span style={{ color: "#d13438" }}>*</span></label>
          <input
            ref={nameRef}
            style={inputStyle}
            value={name}
            onChange={(e) => setName(e.target.value)}
            placeholder="e.g. Standard sign-off"
          />
        </div>

        <div style={{ marginBottom: 20 }}>
          <label style={{ ...labelStyle, color: "#605e5c" }}>Signature content</label>
          <RichEditor
            html={body}
            onChange={setBody}
            enableSignatures={false}
            minHeight={160}
          />
          <div style={{ fontSize: 11, color: "#605e5c", marginTop: 8 }}>
            Tip: inserted images can be resized — click one and drag its bottom-right corner.
          </div>
        </div>

        <div style={{ display: "flex", justifyContent: "flex-end", gap: 10 }}>
          <button style={btn("ghost")} onClick={onClose}>Cancel</button>
          <button
            style={{ ...btn(canSave ? "primary" : "ghost"), opacity: canSave ? 1 : 0.5, cursor: canSave ? "pointer" : "not-allowed" }}
            onClick={handleSave}
            disabled={!canSave}
            title={canSave ? "" : "Give your signature a name first"}
          >
            Save signature
          </button>
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Onboarding tour — a small callout box attached to a target element
// (Canva/Slack style): just a tooltip card with a little pointer arrow and
// Back/Next/Skip controls. No dimming, no outline — the rest of the page
// stays fully visible and clickable. When `rect` is null (target not
// mounted yet, e.g. filters before a file's uploaded) it falls back to a
// floating, arrow-less card near the top of the page.
// ---------------------------------------------------------------------------
function OnboardingTour({ stepIndex, totalSteps, title, body, rect, onNext, onBack, onSkip, offsetX = 0, placement }) {
  const CARD_WIDTH = 300;
  const MARGIN = 16;
  const ARROW_SIZE = 8;
  const isFirst = stepIndex === 0;
  const isLast = stepIndex === totalSteps - 1;

  let cardLeft, topPx, bottomPx, placeAbove = false, arrowLeft = null;
  const GAP = ARROW_SIZE + 4;

  if (rect) {
    cardLeft = rect.left + offsetX;
    if (cardLeft + CARD_WIDTH > window.innerWidth - MARGIN) cardLeft = window.innerWidth - CARD_WIDTH - MARGIN;
    if (cardLeft < MARGIN) cardLeft = MARGIN;

    if (placement === "above") {
      // Forced above — only fall back to below if there's truly no room up top.
      placeAbove = rect.top > 220;
    } else if (placement === "below") {
      placeAbove = false;
    } else {
      const spaceBelow = window.innerHeight - (rect.top + rect.height);
      placeAbove = spaceBelow < 220 && rect.top > 220;
    }

    if (placeAbove) {
      bottomPx = window.innerHeight - rect.top + GAP;
    } else {
      topPx = rect.top + rect.height + GAP;
    }

    const targetCenterX = rect.left + rect.width / 2;
    arrowLeft = Math.min(Math.max(targetCenterX - cardLeft, 20), CARD_WIDTH - 20);
  } else {
    cardLeft = Math.max(MARGIN, window.innerWidth / 2 - CARD_WIDTH / 2);
    topPx = 140;
  }

  return (
    <div style={{ position: "fixed", inset: 0, zIndex: 900, pointerEvents: "none" }}>
      <div
        style={{
          position: "fixed",
          top: placeAbove ? undefined : topPx,
          bottom: placeAbove ? bottomPx : undefined,
          left: cardLeft,
          width: CARD_WIDTH,
          background: "#ffffff",
          borderRadius: 10,
          border: "1px solid #d2d0ce",
          boxShadow: "0 8px 20px rgba(0,0,0,0.16)",
          padding: 18,
          fontFamily: "'Segoe UI', system-ui, sans-serif",
          color: "#323130",
          pointerEvents: "auto",
          transition: "all 0.2s ease",
        }}
      >
        {rect && !placeAbove && (
          <div style={{
            position: "absolute", top: -ARROW_SIZE, left: arrowLeft - ARROW_SIZE,
            width: 0, height: 0,
            borderLeft: `${ARROW_SIZE}px solid transparent`,
            borderRight: `${ARROW_SIZE}px solid transparent`,
            borderBottom: `${ARROW_SIZE}px solid #ffffff`,
            filter: "drop-shadow(0 -2px 1px rgba(0,0,0,0.06))",
          }} />
        )}
        {rect && placeAbove && (
          <div style={{
            position: "absolute", bottom: -ARROW_SIZE, left: arrowLeft - ARROW_SIZE,
            width: 0, height: 0,
            borderLeft: `${ARROW_SIZE}px solid transparent`,
            borderRight: `${ARROW_SIZE}px solid transparent`,
            borderTop: `${ARROW_SIZE}px solid #ffffff`,
            filter: "drop-shadow(0 2px 1px rgba(0,0,0,0.06))",
          }} />
        )}

        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
          <span style={{ fontSize: 11, fontWeight: 700, color: "#0078d4", letterSpacing: "0.5px", textTransform: "uppercase" }}>
            Step {stepIndex + 1} of {totalSteps}
          </span>
          <button
            onClick={onSkip}
            title="Skip tour"
            style={{ background: "none", border: "none", color: "#a19f9d", cursor: "pointer", fontSize: 16, padding: 0, lineHeight: 1 }}
            onMouseEnter={(e) => e.currentTarget.style.color = "#d13438"}
            onMouseLeave={(e) => e.currentTarget.style.color = "#a19f9d"}
          >
            ×
          </button>
        </div>
        <div style={{ fontSize: 14, fontWeight: 700, marginBottom: 6 }}>{title}</div>
        <div style={{ fontSize: 13, color: "#605e5c", lineHeight: 1.5, marginBottom: 16 }}>{body}</div>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <button
            onClick={onBack}
            disabled={isFirst}
            style={{ ...btn("ghost"), fontSize: 12, padding: "5px 12px", opacity: isFirst ? 0.4 : 1, cursor: isFirst ? "not-allowed" : "pointer" }}
          >
            ← Back
          </button>
          <button onClick={onNext} style={{ ...btn("blue"), fontSize: 12, padding: "5px 14px" }}>
            {isLast ? "Done" : "Next →"}
          </button>
        </div>
      </div>
    </div>
  );
}

// Inserts plain text at the current cursor position inside a contentEditable
// element (used for dropping {{field}} placeholders into the rich text
// body). Falls back to appending at the end if there's no active selection
// inside the editor.
function insertTextAtCursor(editor, text) {
  editor.focus();
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0) {
    editor.innerHTML += text;
    return;
  }
  const range = sel.getRangeAt(0);
  range.deleteContents();
  range.insertNode(document.createTextNode(text));
  range.collapse(false);
  sel.removeAllRanges();
  sel.addRange(range);
}

export default function App() {
  // --- Sign-in / auth state --------------------------------------------
  const [ready, setReady] = useState(false);     // MSAL has finished its initial redirect check
  const [account, setAccount] = useState(null);  // the signed-in Microsoft account, or null

  // --- Wizard progress -----------------------------------------------------
  const [step, setStep] = useState(0); // current page: 0 Upload&Filter, 1 Write Template, 2 Preview, 3 Save

  // --- Step 0: recipient data + filters ------------------------------------
  const [headers, setHeaders] = useState([]);       // column names from the uploaded file
  const [allRows, setAllRows] = useState([]);        // every row from the uploaded file, unfiltered
  const [fileName, setFileName] = useState("");      // display name of the uploaded recipient file
  const [filters, setFilters] = useState([]);        // cascading filter selections, one per filterable column

  // --- Step 1: email template ----------------------------------------------
  const [category, setCategory] = useState("");      // Outlook category applied to every generated draft
  const [template, setTemplate] = useState({
    subject: "Hi {{First_Name}}",
    body: "Hi {{First_Name}},<br><br>This is a personalised message for you.<br><br>Regards,<br>QUT Teaching Team",
    cc: "", bcc: "", replyTo: "",
  });
  const [templateFileName, setTemplateFileName] = useState(""); // name of the active template, if any
  const [templateWarning, setTemplateWarning] = useState(null); // e.g. "this template uses local image paths"
  const [savedTemplates, setSavedTemplates] = useState([]);     // the saved-templates library (from localStorage)
  const [activeTemplateId, setActiveTemplateId] = useState(null); // which saved template (if any) is currently loaded

  // Refs to the actual DOM/editable elements for subject/cc/bcc/replyTo/body,
  // so insertField() can drop a {{placeholder}} wherever the cursor last was.
  const fileRef = useRef();
  const richEditorRef = useRef(null);
  const subjectRef = useRef();
  const ccRef = useRef();
  const bccRef = useRef();
  const replyToRef = useRef();
  const lastFocusedRef = useRef(null); // remembers which of the above was last focused
  const templateFileRef = useRef();

  // --- Step 1: attachments --------------------------------------------------
  const [attachmentColumn, setAttachmentColumn] = useState(null);
  const [fixedFiles, setFixedFiles] = useState([]);
  const fixedFileRef = useRef();

  // Smart per-recipient attachments — each entry has:
  // parts: [{type:"field"|"text", value:string}], extension:string, folderFiles:File[]
  const [smartAttachments, setSmartAttachments] = useState([
    { parts: [{ type: "field", value: "" }], extension: "pdf", folderFiles: [] }
  ]);
  const smartFolderRefs = useRef([]);

  const addSmartAttachment = () =>
    setSmartAttachments(prev => [...prev, { parts: [{ type: "field", value: "" }], extension: "pdf", folderFiles: [] }]);

  const removeSmartAttachment = (idx) =>
    setSmartAttachments(prev => prev.filter((_, i) => i !== idx));

  const addSmartPart = (attIdx, type) =>
    setSmartAttachments(prev => prev.map((att, i) => i !== attIdx ? att : {
      ...att, parts: [...att.parts, { type, value: "" }]
    }));

  const removeSmartPart = (attIdx, partIdx) =>
    setSmartAttachments(prev => prev.map((att, i) => i !== attIdx ? att : {
      ...att, parts: att.parts.filter((_, pi) => pi !== partIdx)
    }));

  const updateSmartPart = (attIdx, partIdx, value) =>
    setSmartAttachments(prev => prev.map((att, i) => i !== attIdx ? att : {
      ...att, parts: att.parts.map((p, pi) => pi !== partIdx ? p : { ...p, value })
    }));

  const updateSmartExtension = (attIdx, value) =>
    setSmartAttachments(prev => prev.map((att, i) => i !== attIdx ? att : { ...att, extension: value }));

  const handleSmartFolder = (attIdx, e) => {
    const files = Array.from(e.target.files || []);
    setSmartAttachments(prev => prev.map((att, i) => i !== attIdx ? att : { ...att, folderFiles: files }));
    e.target.value = "";
  };

  const resolveSmartFilename = (att, row) =>
    att.parts.map(p => p.type === "text" ? p.value : (p.value ? (row[p.value] || "") : "")).join("") + "." + att.extension;

  const resolveSmartAttachments = (row) => {
  const result = [];
  for (const att of smartAttachments) {
    if (!att.parts.some(p => p.value)) continue;
    const filename = resolveSmartFilename(att, row);
    if (!filename.replace("." + att.extension, "").trim()) continue;
    const matched = att.folderFiles.find(f => f.name.toLowerCase() === filename.toLowerCase());
    if (!matched) continue; // ← skip entries with no matching file — nothing to actually send
    result.push({ name: filename, file: matched, source: "smart" });
  }
  return result;
}

  // --- Step 2: preview -------------------------------------------------------
  const [previewIdx, setPreviewIdx] = useState(0); // which recipient is currently shown in the preview

  // --- Step 3: saving to Outlook ----------------------------------------------
  const [drafts, setDrafts] = useState([]);         // per-recipient draft results + status, once saving starts
  const [saving, setSaving] = useState(false);       // true while the save loop is actively running
  const [savedCount, setSavedCount] = useState(0);   // how many drafts have completed so far (progress bar)
  const [saveError, setSaveError] = useState(null);  // most recent save error, if any

  // Signature library + create-signature modal
  const [savedSignatures, setSavedSignatures] = useState([]);   // saved signatures (from localStorage)
  const [signatureModalOpen, setSignatureModalOpen] = useState(false); // whether the "create signature" modal is open

  // --- Onboarding tour -----------------------------------------------------
  const templateUploadRef = useRef(null);
  const templateLibraryRef = useRef(null);
  const attachmentUploadRef = useRef(null);
  const smartAttachmentsRef = useRef(null);
  const categoryFieldRef = useRef(null);
  const previewControlsRef = useRef(null);
  const saveDraftsBtnRef = useRef(null);
  const uploadZoneRef = useRef(null);
  const filterSectionRef = useRef(null);
  const insertFieldsRef = useRef(null);
  const toolbarSpotlightRef = useRef(null);
  const signatureBtnRef = useRef(null);
  const tourTargetRefs = {
    uploadZone: uploadZoneRef,
    filterSection: filterSectionRef,
    insertFields: insertFieldsRef,
    toolbar: toolbarSpotlightRef,
    signatureBtn: signatureBtnRef,
    templateUpload: templateUploadRef,
    templateLibrary: templateLibraryRef,
    attachmentUpload: attachmentUploadRef,
    smartAttachments: smartAttachmentsRef,
    categoryField: categoryFieldRef,
    previewControls: previewControlsRef,
    saveDraftsBtn: saveDraftsBtnRef,
  };
  const [tourActive, setTourActive] = useState(false);
  const [tourStepIdx, setTourStepIdx] = useState(0);
  const [tourRect, setTourRect] = useState(null);
  const tourSyncingRef = useRef(false);

  // Load saved templates + signatures from localStorage once, on first mount.
  useEffect(() => {
    setSavedTemplates(loadSavedTemplates());
    setSavedSignatures(loadSavedSignatures());
  }, []);

  // Auto-launch the onboarding tour the first time someone signs in
  useEffect(() => {
    if (ready && account && !hasSeenOnboarding()) {
      setTourStepIdx(0);
      setTourActive(true);
    }
  }, [ready, account]);

  // Sync #1: tour step index -> wizard page. Fires when the tour panel's
  // own Next/Back (or the arrow keys) move to a step that lives on a
  // different page, so the wizard page follows the tour.
  useEffect(() => {
    if (!tourActive) return;
    const stepDef = TOUR_STEPS[tourStepIdx];
    if (!stepDef) return;
    if (step !== stepDef.page) {
      tourSyncingRef.current = true;
      setStep(stepDef.page);
    }
  }, [tourActive, tourStepIdx]);

  // Sync #2: wizard page -> tour step index. Fires when the page's own
  // Back/Next buttons (or the stepper) change the page directly, so the
  // tour panel jumps to that page's first step instead of snapping the
  // page back to wherever the tour was.
  useEffect(() => {
    if (!tourActive) return;
    if (tourSyncingRef.current) {
      // This page change was caused by Sync #1 above, not a manual click —
      // ignore it so the two effects don't fight each other.
      tourSyncingRef.current = false;
      return;
    }
    const idx = TOUR_STEPS.findIndex(s => s.page === step);
    if (idx !== -1 && idx !== tourStepIdx) {
      setTourStepIdx(idx);
    }
  }, [step]);

  // Measure the current tour step's target element, but only once the page
  // and the tour step agree on where we should be. When a new step's
  // target isn't comfortably on screen (e.g. it's further down the page
  // than the previous step's target), scroll it into view first — just
  // once per step, not on every resize/scroll tick — then keep measuring
  // as that scroll animates and afterwards.
  useEffect(() => {
    if (!tourActive) return;
    const stepDef = TOUR_STEPS[tourStepIdx];
    if (!stepDef || step !== stepDef.page) return;

    const getTarget = () => {
      let target = tourTargetRefs[stepDef.refKey]?.current;
      if (!target && stepDef.fallbackRefKey) target = tourTargetRefs[stepDef.fallbackRefKey]?.current;
      return target;
    };

    const measure = () => {
      const target = getTarget();
      if (target) {
        const r = target.getBoundingClientRect();
        setTourRect({ top: r.top, left: r.left, width: r.width, height: r.height });
      } else {
        setTourRect(null);
      }
    };

    const scrollIntoViewIfNeeded = () => {
      const target = getTarget();
      if (!target) return;
      const r = target.getBoundingClientRect();
      const buffer = 40;
      const inView = r.top >= buffer && r.bottom <= window.innerHeight - buffer;
      if (!inView) {
        target.scrollIntoView({ behavior: "smooth", block: "center" });
      }
    };

    const raf = requestAnimationFrame(() => requestAnimationFrame(() => {
      scrollIntoViewIfNeeded();
      measure();
    }));
    window.addEventListener("resize", measure);
    window.addEventListener("scroll", measure, true);
    return () => {
      cancelAnimationFrame(raf);
      window.removeEventListener("resize", measure);
      window.removeEventListener("scroll", measure, true);
    };
  }, [tourActive, tourStepIdx, step]);

  const tourNext = () => {
    if (tourStepIdx >= TOUR_STEPS.length - 1) {
      setTourActive(false);
      markOnboardingSeen();
    } else {
      setTourStepIdx(i => i + 1);
    }
  };

  const tourBack = () => setTourStepIdx(i => Math.max(0, i - 1));

  const tourSkip = () => {
    setTourActive(false);
    markOnboardingSeen();
  };

  // Start the tour at whichever step is first for the page the user is
  // currently on, rather than always jumping back to the very beginning.
  const startTour = () => {
    const idx = TOUR_STEPS.findIndex(s => s.page === step);
    setTourStepIdx(idx === -1 ? 0 : idx);
    setTourActive(true);
  };

  // Left/Right arrow keys drive the tour the same way clicking Back/Next
  // does — but not while the person is actually typing in a field.
  useEffect(() => {
    if (!tourActive) return;
    const handleKeyDown = (e) => {
      if (e.key !== "ArrowLeft" && e.key !== "ArrowRight") return;
      const active = document.activeElement;
      const isEditable = active && (
        active.tagName === "INPUT" ||
        active.tagName === "TEXTAREA" ||
        active.tagName === "SELECT" ||
        active.isContentEditable
      );
      if (isEditable) return;
      e.preventDefault();
      if (e.key === "ArrowRight") tourNext();
      else tourBack();
    };
    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [tourActive, tourStepIdx]);

  // On mount: finish initializing MSAL, then check whether we're returning
  // from a login redirect (handleRedirectPromise) or already have a cached
  // account from a previous session. Either way, `ready` flips to true once
  // this check is done so the app can stop showing the loading screen.
  useEffect(() => {
    msalInstance.initialize().then(() => {
      msalInstance.handleRedirectPromise()
        .then((response) => {
          if (response && response.account) {
            // Just came back from a successful login redirect.
            msalInstance.setActiveAccount(response.account);
            setAccount(response.account);
            // Strip the auth response params out of the URL so they aren't
            // left sitting in the address bar / browser history.
            window.history.replaceState({}, document.title, window.location.pathname);
          } else {
            // Not a fresh redirect — see if there's already a signed-in
            // account cached from before (e.g. a page refresh).
            const accounts = msalInstance.getAllAccounts();
            if (accounts.length > 0) {
              msalInstance.setActiveAccount(accounts[0]);
              setAccount(accounts[0]);
            }
          }
          setReady(true);
        })
        .catch((error) => {
          console.error("Redirect error:", error);
          setReady(true);
        });
    });
  }, []);

  // Kicks off the Microsoft sign-in flow via a full-page redirect (rather
  // than a popup, which browsers are more likely to block).
  const signIn = async () => {
    try {
      await msalInstance.loginRedirect({
        scopes: ["Mail.ReadWrite", "User.Read"],
        prompt: "select_account",
      });
    } catch (e) {
      console.error("Login error:", e);
    }
  };

  const signOut = () => {
    msalInstance.logoutRedirect();
    setAccount(null);
  };

  // Gets a fresh access token for calling Microsoft Graph. Tries silently
  // first (using the cached session, no user interaction); if that fails
  // (e.g. the token expired and needs re-consent) it falls back to a
  // redirect-based re-auth. Returns null in the redirect case since the
  // page is about to navigate away anyway.
  const getToken = async () => {
    try {
      const response = await msalInstance.acquireTokenSilent({
        ...loginRequest,
        account,
      });
      return response.accessToken;
    } catch {
      await msalInstance.acquireTokenRedirect({
        ...loginRequest,
        account,
      });
      return null;
    }
  };

  // Which columns are worth offering as filters: a column only qualifies if
  // it has more than one distinct value (otherwise filtering by it does
  // nothing) and isn't "basically unique per row" like an ID or full name
  // (the 80% threshold), where filtering wouldn't meaningfully narrow anyone
  // down and the dropdown would just be an unusably long list.
  const validation = useMemo(
    () => validateRecipientRows(headers, allRows, template),
    [headers, allRows, template]
  );
  const validRows = validation.validRows;

  const filterColumns = useMemo(() => {
    if (!headers.length || !validRows.length) return [];

    return headers.filter(h => {
      const values = validRows.map(r => r[h]).filter(v => v && String(v).trim());
      const unique = new Set(values);

      return unique.size > 1 && unique.size < validRows.length * 0.8;
    });
  }, [headers, validRows]);

  // Applies every active filter (in order) to the full recipient list. Each
  // filter level narrows the previous level's results — this is what
  // ultimately decides who actually gets an email.
  const filteredRows = useMemo(() => {
    let rows = validRows;
    for (const f of filters) {
      if (f && f.value && f.value !== "__ALL__") {
        rows = rows.filter(r => String(r[f.column]) === f.value);
      }
    }
    return rows;
  }, [validRows, filters]);

  // Computes the dropdown options available for one filter "level", given
  // whatever's already been selected in the levels before it — this is what
  // makes the filters cascade (e.g. picking a Degree narrows the Majors shown).
  const getOptionsForLevel = useCallback((levelIndex) => {
    let rows = validRows;
    for (let i = 0; i < levelIndex; i++) {
      const f = filters[i];
      if (f && f.value && f.value !== "__ALL__") {
        rows = rows.filter(r => String(r[f.column]) === f.value);
      }
    }
    const col = filterColumns[levelIndex];
    if (!col) return [];
    const vals = [...new Set(rows.map(r => String(r[col])).filter(v => v && v.trim()))];
    return vals.sort();
  }, [validRows, filters, filterColumns]);

  // Updates one filter level's selection and resets every level after it
  // back to "All" — changing a higher-level filter (e.g. Degree) shouldn't
  // leave a now-stale lower-level selection (e.g. a Major that no longer
  // applies) silently in effect.
  const handleFilterChange = (levelIndex, value) => {
    setFilters(prev => {
      const next = [...prev];
      next[levelIndex] = { column: filterColumns[levelIndex], value };
      for (let i = levelIndex + 1; i < filterColumns.length; i++) {
        next[i] = { column: filterColumns[i], value: "__ALL__" };
      }
      return next;
    });
    setPreviewIdx(0);
  };

  // Handles the Step 0 file upload: parses the CSV/Excel file, resets any
  // filters/preview position from a previous upload, and tries to
  // auto-detect an attachment column for Step 1.
  const handleFile = useCallback((e) => {
    const file = e.target.files[0];
    if (!file) return;
    setFileName(file.name);
    parseFile(file, ({ headers: h, rows: r }) => {
      setHeaders(h); setAllRows(r); setFilters([]); setPreviewIdx(0);
      setAttachmentColumn(detectAttachmentColumn(h));
    });
  }, []);

  // Handle HTML template file upload — also auto-save it to the library
  const handleTemplateFile = useCallback((e) => {
    const file = e.target.files[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".html") && !file.name.toLowerCase().endsWith(".htm")) {
      setTemplateWarning("Please upload a .html or .htm file.");
      e.target.value = "";
      return;
    }
    const reader = new FileReader();
    reader.onload = (ev) => {
      const raw = ev.target.result;
      const bodyContent = extractBodyFromHtml(raw);
      setTemplate(t => ({ ...t, body: bodyContent }));
      setTemplateFileName(file.name);

      // auto-save uploaded template to library (if not duplicate)
      const newTemplate = {
        id: Date.now().toString(),
        name: file.name.replace(/\.html?$/i, ""),
        body: bodyContent,
        subject: "",
        createdAt: new Date().toISOString(),
      };
      setSavedTemplates(prev => {
        // skip if a template with the same name already exists
        if (prev.some(t => t.name === newTemplate.name)) return prev;
        const updated = [newTemplate, ...prev];
        persistSavedTemplates(updated);
        return updated;
      });
      setActiveTemplateId(newTemplate.id);

      if (hasLocalImagePaths(bodyContent)) {
        setTemplateWarning("Heads up — your template references images using local file paths. These won't show in the final Outlook email. Replace them with image URLs (http://...) or base64-embedded images.");
      } else {
        setTemplateWarning(null);
      }
    };
    reader.readAsText(file);
    e.target.value = "";
  }, []);

  // Load a template from the library into the editor
  const loadTemplate = (tpl) => {
    setTemplate(t => ({
      ...t,
      body: tpl.body,
      subject: tpl.subject || t.subject,
    }));
    setTemplateFileName(tpl.name);
    setActiveTemplateId(tpl.id);
    setTemplateWarning(hasLocalImagePaths(tpl.body)
      ? "Heads up — this template references images using local file paths. These won't show in the final Outlook email."
      : null);
  };

  // Save the current editor content as a new named template
  const saveCurrentAsTemplate = () => {
    const name = prompt("Name this template:");
    if (!name || !name.trim()) return;
    const trimmed = name.trim();
    const newTemplate = {
      id: Date.now().toString(),
      name: trimmed,
      body: template.body,
      subject: template.subject,
      createdAt: new Date().toISOString(),
    };
    setSavedTemplates(prev => {
      // overwrite by name if exists
      const filtered = prev.filter(t => t.name !== trimmed);
      const updated = [newTemplate, ...filtered];
      persistSavedTemplates(updated);
      return updated;
    });
    setActiveTemplateId(newTemplate.id);
    setTemplateFileName(trimmed);
  };

  // Update an existing template with the current editor content
  const updateActiveTemplate = () => {
    if (!activeTemplateId) return;
    setSavedTemplates(prev => {
      const updated = prev.map(t =>
        t.id === activeTemplateId
          ? { ...t, body: template.body, subject: template.subject, updatedAt: new Date().toISOString() }
          : t
      );
      persistSavedTemplates(updated);
      return updated;
    });
  };

  // Delete a template from the library
  const deleteTemplate = (id) => {
    if (!confirm("Delete this template? This can't be undone.")) return;
    setSavedTemplates(prev => {
      const updated = prev.filter(t => t.id !== id);
      persistSavedTemplates(updated);
      return updated;
    });
    if (activeTemplateId === id) {
      setActiveTemplateId(null);
      setTemplateFileName("");
    }
  };

  const clearTemplate = () => {
    setTemplate(t => ({ ...t, body: "" }));
    setTemplateFileName("");
    setActiveTemplateId(null);
    setTemplateWarning(null);
  };

  // Save a newly-created signature from the modal into the library
  const saveNewSignature = ({ name, html }) => {
    const newSignature = {
      id: Date.now().toString(),
      name,
      html,
      createdAt: new Date().toISOString(),
    };
    setSavedSignatures(prev => {
      const updated = [newSignature, ...prev];
      persistSavedSignatures(updated);
      return updated;
    });
    setSignatureModalOpen(false);
  };

  // Delete a signature from the library
  const deleteSignature = (id) => {
    if (!confirm("Delete this signature? This can't be undone.")) return;
    setSavedSignatures(prev => {
      const updated = prev.filter(s => s.id !== id);
      persistSavedSignatures(updated);
      return updated;
    });
  };

  // Inserts a {{field}} placeholder into whichever field (subject, cc, bcc,
  // replyTo, or the rich text body) was last focused. Plain <input> fields
  // use their native selectionStart/End; the contentEditable body uses the
  // DOM-selection-based insertTextAtCursor helper instead, since inputs
  // don't have a real cursor position of their own once focus moves away.
  const insertField = (field) => {
    const target = lastFocusedRef.current;
    if (!target) return;
    const key = target.dataset.field;

    if (key === "body" && target === richEditorRef.current) {
      insertTextAtCursor(target, `{{${field}}}`);
      setTemplate(t => ({ ...t, body: target.innerHTML }));
      return;
    }

    const start = target.selectionStart;
    const end = target.selectionEnd;
    const current = template[key] ?? "";
    const newVal = current.slice(0, start) + `{{${field}}}` + current.slice(end);
    setTemplate(t => ({ ...t, [key]: newVal }));
    setTimeout(() => { target.focus(); target.selectionStart = target.selectionEnd = start + field.length + 4; }, 0);
  };

  // Adds newly-picked fixed attachment files, skipping any whose filename
  // already exists in the list (so re-selecting the same file twice doesn't
  // duplicate it).
  const handleFixedFiles = (e) => {
    const files = Array.from(e.target.files);
    setFixedFiles(prev => {
      const existingNames = new Set(prev.map(f => f.name));
      return [...prev, ...files.filter(f => !existingNames.has(f.name))];
    });
    e.target.value = "";
  };

  const removeFixedFile = (name) => setFixedFiles(prev => prev.filter(f => f.name !== name));

  // The recipient currently shown in the Step 2 preview, with every template
  // field merged with their actual data — this is what the person sees
  // before committing to creating real Outlook drafts.
  const currentRow = filteredRows[previewIdx] || {};
  const previewSubject = merge(template.subject, currentRow);
  const previewBodyHtml = merge(template.body, currentRow);
  const previewCc = merge(template.cc, currentRow);
  const previewBcc = merge(template.bcc, currentRow);
  const previewReplyTo = merge(template.replyTo, currentRow);

  // Human-readable summary of the active filters, e.g. "Degree: IT → Major:
  // Software" — shown in the top bar and the Step 3 summary.
  const filterSummary = filters
    .filter(f => f && f.value && f.value !== "__ALL__")
    .map(f => `${f.column}: ${f.value}`)
    .join(" → ");

  const saveDrafts = async () => {
    setSaving(true);
    setSavedCount(0);
    setSaveError(null);
    const token = await getToken();
    if (!token) {
      setSaving(false);
      return;
    }

    const results = filteredRows.map(row => ({
      to: row[validation.emailHeader] || "unknown",
      subject: merge(template.subject, row),
      body: merge(template.body, row),
      cc: merge(template.cc, row),
      bcc: merge(template.bcc, row),
      replyTo: merge(template.replyTo, row),
      attachments: [...resolveSmartAttachments(row), ...resolveAttachments(row, attachmentColumn, fixedFiles)],
      status: "pending",
    }));
    setDrafts(results.map(r => ({ ...r })));

    for (let i = 0; i < results.length; i++) {
      try {
        const r = results[i];
        const message = {
          subject: r.subject,
          body: { contentType: "HTML", content: r.body },
          toRecipients: [{ emailAddress: { address: r.to } }],
          categories: category ? [category] : [],
        };
        if (r.cc && r.cc.trim()) {
          message.ccRecipients = r.cc.split(",").map(e => ({ emailAddress: { address: e.trim() } }));
        }
        if (r.bcc && r.bcc.trim()) {
          message.bccRecipients = r.bcc.split(",").map(e => ({ emailAddress: { address: e.trim() } }));
        }
        if (r.replyTo && r.replyTo.trim()) {
          message.replyTo = r.replyTo.split(",").map(e => ({ emailAddress: { address: e.trim() } }));
        }
        
        // Step 1 — create the draft without attachments
        const res = await fetch("https://graph.microsoft.com/v1.0/me/messages", {
          method: "POST",
          headers: {
            "Authorization": `Bearer ${token}`,
            "Content-Type": "application/json",
          },
          body: JSON.stringify(message),
        });
        if (!res.ok) {
          const errText = await res.text();
          throw new Error(`HTTP ${res.status}: ${errText}`);
        }
        const createdMessage = await res.json();
        const messageId = createdMessage.id;

        // Step 2 — upload each attachment separately (avoids 4MB inline limit)
        if (r.attachments && r.attachments.length > 0) {
          for (const att of r.attachments) {
            if (!att.file) continue;
            const contentBytes = await fileToBase64(att.file);
            const attRes = await fetch(
              `https://graph.microsoft.com/v1.0/me/messages/${messageId}/attachments`,
              {
                method: "POST",
                headers: {
                  "Authorization": `Bearer ${token}`,
                  "Content-Type": "application/json",
                },
                body: JSON.stringify({
                  "@odata.type": "#microsoft.graph.fileAttachment",
                  name: att.name,
                  contentType: att.file.type || "application/octet-stream",
                  contentBytes,
                }),
              }
            );
            if (!attRes.ok) {
              const attErr = await attRes.text();
              throw new Error(`Attachment "${att.name}" failed: HTTP ${attRes.status}: ${attErr}`);
            }
          }
        }

        setDrafts(prev => prev.map((d, idx) => idx === i ? { ...d, status: "saved" } : d));
        setSavedCount(i + 1);


      } catch (err) {
        setDrafts(prev => prev.map((d, idx) => idx === i ? { ...d, status: "error", error: err.message } : d));
        setSaveError(`Failed on recipient ${i + 1}: ${err.message}`);
      }
      await new Promise(r => setTimeout(r, 200));
    }
    setSaving(false);
  };

  const canNext = () => {
    if (step === 0) return filteredRows.length > 0;
    if (step === 1) return template.subject.trim() && template.body.trim();
    return true;
  };

  if (!ready) {
    return (
      <div style={{ minHeight: "100vh", background: "#faf9f8", display: "flex", alignItems: "center", justifyContent: "center", color: "#323130", fontFamily: "'Segoe UI', system-ui, sans-serif" }}>
        Loading...
      </div>
    );
  }

  if (!account) {
    return (
      <div style={{ minHeight: "100vh", width: "100%", background: "#faf9f8", color: "#323130", fontFamily: "'Segoe UI', system-ui, sans-serif", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 24 }}>
        <div style={{ fontSize: 48 }}>✉</div>
        <div style={{ fontWeight: 700, fontSize: 28, color: "#0078d4" }}>E-merge-D</div>
        <div style={{ color: "#605e5c", fontSize: 14, maxWidth: 400, textAlign: "center" }}>
          Sign in with your Microsoft account to create personalised draft emails in Outlook.
        </div>
        <button style={{ ...btn("blue"), fontSize: 15, padding: "12px 28px" }} onClick={signIn}>
          🔐 Sign in with Microsoft
        </button>
      </div>
    );
  }

  return (
    <div style={{ minHeight: "100vh", width: "100%", background: "#ffffff", color: "#323130", fontFamily: "'Segoe UI', system-ui, sans-serif", fontSize: 14 }}>

      {/* TOP BAR */}
      <div style={{ background: "#0078d4", borderBottom: "1px solid #005a9e", padding: "0 24px", display: "flex", alignItems: "center", gap: 16, height: 52 }}>
        <div style={{ fontWeight: 700, fontSize: 16, color: "#ffffff", display: "flex", alignItems: "center", gap: 8 }}>
          <span>✉</span> E-merge-D
          <span style={{ background: "#ffffff", color: "#0078d4", fontSize: 10, fontWeight: 600, padding: "2px 7px", borderRadius: 20 }}>PROTOTYPE</span>
        </div>
        <div style={{ flex: 1 }} />
        {allRows.length > 0 && (
          <span style={{ fontSize: 12, color: "#deecf9" }}>
            Sending to <span style={{ color: "#ffffff", fontWeight: 600 }}>{filteredRows.length}</span> of {allRows.length} recipients
            {filterSummary && <span style={{ color: "#deecf9" }}> — {filterSummary}</span>}
          </span>
        )}
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <span style={{ fontSize: 12, color: "#605e5c" }}>
            Signed in as <span style={{ color: "#ffffff" }}>{account.username}</span>
          </span>
          <button style={{ ...btn("ghost"), fontSize: 12, padding: "4px 10px", color: "#fff", borderColor: "#ffffff88" }} onClick={startTour}>Take a tour</button>
          <button style={{ ...btn("ghost"), fontSize: 12, padding: "4px 10px", color: "#fff", borderColor: "#ffffff88" }} onClick={signOut}>Sign out</button>
        </div>
      </div>

      {/* STEPPER */}
      <div style={{ display: "flex", alignItems: "center", padding: "20px 32px 0", marginBottom: 24, background: "#faf9f8" }}>
        {STEPS.map((lbl, i) => (
          <div key={i} style={{ display: "flex", alignItems: "center", flex: i < STEPS.length - 1 ? 1 : 0 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 8, cursor: step > i ? "pointer" : "default" }} onClick={() => step > i && setStep(i)}>
              <div style={{
                width: 28, height: 28, borderRadius: "50%",
                border: `2px solid ${step > i ? "#107c10" : step === i ? "#0078d4" : "#d2d0ce"}`,
                background: step > i ? "#107c10" : step === i ? "#0078d4" : "transparent",
                color: step > i || step === i ? "#fff" : "#605e5c",
                display: "flex", alignItems: "center", justifyContent: "center",
                fontSize: 12, fontWeight: 700, flexShrink: 0,
              }}>
                {step > i ? "✓" : i + 1}
              </div>
              <span style={{ fontSize: 12, fontWeight: step === i ? 600 : 400, color: step > i ? "#107c10" : step === i ? "#0078d4" : "#605e5c", whiteSpace: "nowrap" }}>
                {lbl}
              </span>
            </div>
            {i < STEPS.length - 1 && <div style={{ flex: 1, height: 2, background: step > i ? "#107c10" : "#edebe9", margin: "0 8px" }} />}
          </div>
        ))}
      </div>

      <div style={{ padding: 0, width: "100%" }}>

        {/* STEP 0 */}
        {step === 0 && (
          <>
            <div style={card}>
              <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 16 }}>Upload Recipient Data</div>
              <div style={{ padding: "10px 14px", borderRadius: 6, border: "1px solid #0078d455", background: "#deecf9", color: "#0078d4", fontSize: 13, marginBottom: 20 }}>
                Upload a CSV or Excel file. If your file has columns named <code>Degree</code>, <code>Major</code>, <code>Class</code>, or <code>Group</code> the filter dropdowns will appear automatically.
              </div>
              <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }} onChange={handleFile} />
              <div
                ref={uploadZoneRef}
                onClick={() => fileRef.current.click()}
                onMouseEnter={e => e.currentTarget.style.borderColor = "#0078d4"}
                onMouseLeave={e => e.currentTarget.style.borderColor = "#d2d0ce"}
                style={{ border: "2px dashed #d2d0ce", borderRadius: 8, padding: "32px 24px", textAlign: "center", cursor: "pointer", color: "#605e5c", marginBottom: 16, transition: "border-color 0.2s" }}
              >
                <div style={{ fontSize: 28, marginBottom: 8 }}>📄</div>
                <div style={{ fontWeight: 600, color: "#323130", marginBottom: 4 }}>{fileName || "Click to upload CSV or Excel"}</div>
                <div style={{ fontSize: 12 }}>Supports .csv, .xlsx, .xls</div>
              </div>
              {allRows.length > 0 && (
                <div>
                  <div style={{ padding: "10px 14px", borderRadius: 6, border: "1px solid #107c1055", background: "#dff6dd", color: "#107c10", fontSize: 13, display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center" }}>
                    <span>✓ Loaded {allRows.length} rows — columns:</span>
                    {headers.map(h => (
                      <span key={h} style={{ background: "#107c1022", color: "#107c10", border: "1px solid #107c1044", borderRadius: 20, padding: "2px 8px", fontSize: 11, fontWeight: 600 }}>{h}</span>
                    ))}
                  </div>
                </div>
              )}
            </div>

            {allRows.length > 0 && (
              <div style={card}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12, marginBottom: 14, flexWrap: "wrap" }}>
                  <div>
                    <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 4 }}>Recipient Validation</div>
                    <div style={{ fontSize: 12, color: "#605e5c" }}>Invalid rows are excluded automatically. Validation updates when template placeholders change.</div>
                  </div>
                  <button style={btn("ghost")} onClick={() => downloadValidationReport(fileName, headers, allRows, validation)}>
                    ↓ Export validation report
                  </button>
                </div>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(120px, 1fr))", gap: 10, marginBottom: 16 }}>
                  {[
                    ["Total rows", allRows.length, "#0078d4", "#deecf9"],
                    ["Valid recipients", validRows.length, "#107c10", "#dff6dd"],
                    ["Excluded rows", validation.errorRows, "#d13438", "#fde7e9"],
                    ["Rows with warnings", validation.warningRows, "#8a5d00", "#fff4ce"],
                  ].map(([label, value, color, background]) => (
                    <div key={label} style={{ border: `1px solid ${color}44`, background, borderRadius: 8, padding: "12px 14px" }}>
                      <div style={{ color, fontSize: 22, fontWeight: 700 }}>{value}</div>
                      <div style={{ color, fontSize: 12, fontWeight: 600 }}>{label}</div>
                    </div>
                  ))}
                </div>
                {validation.issues.length === 0 ? (
                  <div style={{ padding: "10px 14px", borderRadius: 6, border: "1px solid #107c1055", background: "#dff6dd", color: "#107c10", fontSize: 13 }}>
                    ✓ No validation issues were found.
                  </div>
                ) : (
                  <div style={{ overflowX: "auto", maxHeight: 330, overflowY: "auto", border: "1px solid #edebe9", borderRadius: 6 }}>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                      <thead><tr><th style={th}>Row</th><th style={th}>Severity</th><th style={th}>Field</th><th style={th}>Issue</th><th style={th}>Recommended action</th></tr></thead>
                      <tbody>
                        {validation.issues.map((issue, index) => (
                          <tr key={`${issue.sourceRow}-${issue.code}-${issue.field}-${index}`}>
                            <td style={td}>{issue.sourceRow}</td>
                            <td style={{ ...td, color: issue.severity === "Error" ? "#d13438" : "#8a5d00", fontWeight: 600 }}>{issue.severity}</td>
                            <td style={td}>{issue.field}</td>
                            <td style={td}>{issue.message}</td>
                            <td style={td}>{issue.action}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {filterColumns.length > 0 && (
              <div style={card} ref={filterSectionRef}>
                <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 6 }}>Filter Recipients</div>
                <div style={{ fontSize: 12, color: "#605e5c", marginBottom: 20 }}>
                  Narrow down who gets this email. Each dropdown filters the one before it. Leave on "All" to include everyone at that level.
                </div>
                <div style={{ display: "grid", gridTemplateColumns: `repeat(${filterColumns.length}, 1fr)`, gap: 16, marginBottom: 20 }}>
                  {filterColumns.map((col, levelIndex) => {
                    const options = getOptionsForLevel(levelIndex);
                    const currentVal = filters[levelIndex]?.value || "__ALL__";
                    const isDisabled = levelIndex > 0 && (!filters[levelIndex - 1]?.value || filters[levelIndex - 1]?.value === "__ALL__");
                    return (
                      <div key={col}>
                        <label style={labelStyle}>{col}{levelIndex === 0 && <span style={{ color: "#a19f9d", marginLeft: 4 }}>(start here)</span>}</label>
                        <select
                          style={{ ...inputStyle, opacity: isDisabled ? 0.35 : 1, cursor: isDisabled ? "not-allowed" : "pointer" }}
                          value={currentVal}
                          disabled={isDisabled}
                          onChange={e => handleFilterChange(levelIndex, e.target.value)}
                        >
                          <option value="__ALL__">All {col}s ({options.length})</option>
                          {options.map(opt => <option key={opt} value={opt}>{opt}</option>)}
                        </select>
                      </div>
                    );
                  })}
                </div>
                <div style={{ padding: "12px 16px", borderRadius: 8, background: filteredRows.length === 0 ? "#fde7e9" : "#dff6dd", border: `1px solid ${filteredRows.length === 0 ? "#d1343844" : "#107c1044"}`, display: "flex", alignItems: "center", justifyContent: "space-between" }}>
                  <div>
                    <span style={{ fontWeight: 600, fontSize: 14, color: filteredRows.length === 0 ? "#d13438" : "#107c10" }}>
                      {filteredRows.length} recipient{filteredRows.length !== 1 ? "s" : ""} selected
                    </span>
                    {filterSummary && <span style={{ color: "#605e5c", fontSize: 12, marginLeft: 10 }}>{filterSummary}</span>}
                  </div>
                  {filters.some(f => f && f.value && f.value !== "__ALL__") && (
                    <button style={{ ...btn("ghost"), fontSize: 12, padding: "4px 12px" }} onClick={() => setFilters([])}>Clear filters</button>
                  )}
                </div>
              </div>
            )}

            {filteredRows.length > 0 && (
              <div style={card}>
                <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 16 }}>Recipients ({filteredRows.length})</div>
                <div style={{ overflowX: "auto" }}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                    <thead><tr>{headers.map(h => <th key={h} style={th}>{h}</th>)}</tr></thead>
                    <tbody>
                      {filteredRows.slice(0, 8).map((row, i) => (
                        <tr key={i}>{headers.map(h => <td key={h} style={td}>{row[h]}</td>)}</tr>
                      ))}
                      {filteredRows.length > 8 && (
                        <tr><td colSpan={headers.length} style={{ ...td, color: "#605e5c", fontStyle: "italic" }}>+ {filteredRows.length - 8} more...</td></tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </>
        )}

        {/* STEP 1 */}
        {step === 1 && (
          <>
            {/* TEMPLATE LIBRARY */}
            <div style={card} ref={templateLibraryRef}>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 6, flexWrap: "wrap", gap: 8 }}>
                <div style={{ fontSize: 14, fontWeight: 600 }}>HTML Templates</div>
                <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                  <button ref={templateUploadRef}style={btn("blue")} onClick={() => templateFileRef.current.click()}>
                    Upload HTML
                  </button>
                  <button style={btn("ghost")} onClick={saveCurrentAsTemplate}>
                    Save current as template
                  </button>
                  {activeTemplateId && (
                    <button style={btn("ghost")} onClick={updateActiveTemplate} title="Update the currently loaded template with your changes">
                      Update active
                    </button>
                  )}
                </div>
              </div>
              <div style={{ fontSize: 12, color: "#605e5c", marginBottom: 16 }}>
                Upload a pre-designed HTML template, save the current editor content, or load one of your saved templates below. Use <code style={{ fontFamily: "monospace" }}>{`{{Column_Name}}`}</code> placeholders anywhere.
              </div>
              
              <input ref={templateFileRef} type="file" accept=".html,.htm" style={{ display: "none" }} onChange={handleTemplateFile} />
              

              {/* current template status */}
              {templateFileName && (
                <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap", marginBottom: 14 }}>
                  <span style={{ color: "#107c10", fontSize: 13 }}>✓ Active template: <strong>{templateFileName}</strong></span>
                  <button style={{ ...btn("ghost"), fontSize: 12, padding: "4px 12px" }} onClick={clearTemplate}>Clear template</button>
                </div>
              )}

              {templateWarning && (
                <div style={{ padding: "10px 14px", borderRadius: 6, border: "1px solid #ca501055", background: "#fef0e3", color: "#ca5010", fontSize: 13, marginBottom: 14 }}>
                  ⚠️ {templateWarning}
                </div>
              )}

              {/* saved templates list */}
              {savedTemplates.length > 0 && (
                <div>
                  <div style={{ ...labelStyle, marginBottom: 10 }}>Saved templates ({savedTemplates.length})</div>
                  <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(240px, 1fr))", gap: 10 }}>
                    {savedTemplates.map(tpl => {
                      const isActive = tpl.id === activeTemplateId;
                      return (
                        <div key={tpl.id}
                          style={{
                            background: isActive ? "#dff6dd" : "#faf9f8",
                            border: `1px solid ${isActive ? "#107c1088" : "#d2d0ce"}`,
                            borderRadius: 8,
                            padding: "12px 14px",
                            display: "flex",
                            flexDirection: "column",
                            gap: 8,
                          }}>
                          <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", gap: 8 }}>
                            <div style={{ minWidth: 0, flex: 1 }}>
                              <div style={{ fontWeight: 600, fontSize: 13, color: isActive ? "#107c10" : "#323130", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                                {isActive && "✓ "}{tpl.name}
                              </div>
                              <div style={{ fontSize: 11, color: "#605e5c", marginTop: 2 }}>
                                {new Date(tpl.updatedAt || tpl.createdAt).toLocaleDateString()}
                              </div>
                            </div>
                            <button
                              onClick={() => deleteTemplate(tpl.id)}
                              title="Delete template"
                              style={{ background: "none", border: "none", color: "#605e5c", cursor: "pointer", fontSize: 16, padding: 0, lineHeight: 1 }}
                              onMouseEnter={e => e.currentTarget.style.color = "#d13438"}
                              onMouseLeave={e => e.currentTarget.style.color = "#605e5c"}
                            >
                              ×
                            </button>
                          </div>
                          <button
                            style={{ ...btn(isActive ? "ghost" : "blue"), fontSize: 12, padding: "5px 12px", justifyContent: "center" }}
                            onClick={() => loadTemplate(tpl)}
                            disabled={isActive}
                          >
                            {isActive ? "Currently loaded" : "Load template"}
                          </button>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {savedTemplates.length === 0 && (
                
                <div style={{ padding: "16px 14px", borderRadius: 6, border: "1px dashed #d2d0ce", background: "#faf9f8", color: "#605e5c", fontSize: 12, textAlign: "center" }}>
                  No saved templates yet. Upload an HTML file or click "Save current as template" to start building your library.
                </div>
              )}
            </div>

            {/* EMAIL COMPOSER */}
            <div style={card}>
              <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 16 }}>Email Composer</div>

              <div style={{ marginBottom: 16 }}>
                <span ref={insertFieldsRef} style={{ ...labelStyle, display: "inline", marginRight: 8 }}>Insert field:</span>
                {headers.map(h => (
                  <span key={h} onClick={() => insertField(h)}
                    onMouseEnter={e => e.currentTarget.style.background = "#deecf9"}
                    onMouseLeave={e => e.currentTarget.style.background = "#deecf9"}
                    style={{ display: "inline-block", background: "#deecf9", border: "1px solid #0078d455", color: "#0078d4", borderRadius: 4, padding: "2px 8px", fontSize: 12, fontFamily: "monospace", cursor: "pointer", margin: "2px", userSelect: "none", transition: "background 0.1s" }}>
                    {`{{${h}}}`}
                  </span>
                ))}
              </div>

              <div style={{ marginBottom: 16 }}>
                <label style={labelStyle}>Subject line</label>
                <input ref={subjectRef} data-field="subject" style={inputStyle} value={template.subject} onChange={e => setTemplate(t => ({ ...t, subject: e.target.value }))} onFocus={() => lastFocusedRef.current = subjectRef.current} placeholder="e.g. Hi {{First_Name}} — class update" />
              </div>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 12, marginBottom: 16 }}>
                {[["cc", "Cc"], ["bcc", "Bcc"], ["replyTo", "ReplyTo"]].map(([key, lbl]) => (
                  <div key={key}>
                    <label style={labelStyle}>{lbl} <span style={{ color: "#a19f9d" }}>(column or fixed email)</span></label>
                    <input
                      ref={key === "cc" ? ccRef : key === "bcc" ? bccRef : replyToRef}
                      data-field={key}
                      style={inputStyle}
                      value={template[key]}
                      onChange={e => setTemplate(t => ({ ...t, [key]: e.target.value }))}
                      onFocus={() => lastFocusedRef.current = (key === "cc" ? ccRef : key === "bcc" ? bccRef : replyToRef).current}
                      placeholder={`{{Cc}} or fixed@qut.edu.au`}
                    />
                  </div>
                ))}
              </div>

              <div>
                <label style={labelStyle}>Email body</label>
                <RichEditor
                  html={template.body}
                  onChange={(newHtml) => setTemplate(t => ({ ...t, body: newHtml }))}
                  editorRef={richEditorRef}
                  onFocus={() => lastFocusedRef.current = richEditorRef.current}
                  enableSignatures
                  signatures={savedSignatures}
                  onCreateSignature={() => setSignatureModalOpen(true)}
                  onDeleteSignature={deleteSignature}
                  toolbarRef={toolbarSpotlightRef}
                  signatureButtonRef={signatureBtnRef}
                />
                <div style={{ fontSize: 11, color: "#605e5c", marginTop: 8 }}>
                </div>
              </div>
            </div>

            {/* ATTACHMENTS */}
            <div style={{ background: "#ffffff", border: "1px solid #d2d0ce", borderRadius: 10, padding: 24, marginBottom: 20 }}>
              <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 4 }}>Attachments</div>
              <div style={{ fontSize: 12, color: "#605e5c", marginBottom: 20 }}>
                Build per-recipient attachments using a filename template made of spreadsheet fields and custom text, then select the folder containing those files. Fixed attachments go to every recipient.
              </div>

              {/* PER-RECIPIENT SMART ATTACHMENTS */}
              <div ref={smartAttachmentsRef} style={{ marginBottom: 24 }}>
                <div style={{ fontSize: 13, fontWeight: 600, color: "#323130", marginBottom: 12 }}>Per-recipient attachments</div>
                {smartAttachments.map((att, attIdx) => {
                  const previewRow = filteredRows[previewIdx] || {};
                  const previewFilename = resolveSmartFilename(att, previewRow);
                  const matched = att.folderFiles.find(f => f.name.toLowerCase() === previewFilename.toLowerCase());
                  return (
                    <div key={attIdx} style={{ background: "#faf9f8", border: "1px solid #d2d0ce", borderRadius: 8, padding: 16, marginBottom: 12 }}>
                      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
                        <span style={{ fontSize: 12, fontWeight: 600, color: "#605e5c" }}>Attachment {attIdx + 1}</span>
                        {smartAttachments.length > 1 && (
                          <button onClick={() => removeSmartAttachment(attIdx)}
                            style={{ background: "none", border: "none", color: "#605e5c", cursor: "pointer", fontSize: 13 }}
                            onMouseEnter={e => e.currentTarget.style.color = "#d13438"}
                            onMouseLeave={e => e.currentTarget.style.color = "#605e5c"}>× Remove</button>
                        )}
                      </div>

                      {/* Filename builder */}
                      <div style={{ marginBottom: 12 }}>
                        <label style={{ fontSize: 12, color: "#605e5c", marginBottom: 6, display: "block", fontWeight: 500 }}>
                          Filename template — add fields from your spreadsheet and/or custom text in order
                        </label>
                        <div style={{ display: "flex", flexWrap: "wrap", gap: 6, alignItems: "center", marginBottom: 8 }}>
                          {att.parts.map((part, partIdx) => (
                            <div key={partIdx} style={{ display: "inline-flex", alignItems: "center", gap: 4, background: "#ffffff", border: `1px solid ${part.type === "field" ? "#0078d455" : "#d2d0ce"}`, borderRadius: 6, padding: "3px 8px" }}>
                              {part.type === "field" ? (
                                <select value={part.value} onChange={e => updateSmartPart(attIdx, partIdx, e.target.value)}
                                  style={{ background: "transparent", border: "none", color: "#0078d4", fontFamily: "monospace", fontSize: 12, outline: "none", cursor: "pointer", minWidth: 120 }}>
                                  <option value="">— field —</option>
                                  {headers.map(h => <option key={h} value={h}>{h}</option>)}
                                </select>
                              ) : (
                                <input value={part.value} onChange={e => updateSmartPart(attIdx, partIdx, e.target.value)}
                                  placeholder="custom text"
                                  style={{ background: "transparent", border: "none", color: "#323130", fontSize: 12, outline: "none", minWidth: 80, width: Math.max(80, part.value.length * 8) }} />
                              )}
                              <span style={{ fontSize: 9, color: part.type === "field" ? "#0078d4" : "#a19f9d", textTransform: "uppercase", letterSpacing: "0.5px", userSelect: "none" }}>
                                {part.type}
                              </span>
                              {att.parts.length > 1 && (
                                <button onClick={() => removeSmartPart(attIdx, partIdx)}
                                  style={{ background: "none", border: "none", color: "#a19f9d", cursor: "pointer", fontSize: 14, padding: "0 2px", lineHeight: 1 }}
                                  onMouseEnter={e => e.currentTarget.style.color = "#d13438"}
                                  onMouseLeave={e => e.currentTarget.style.color = "#a19f9d"}>×</button>
                              )}
                            </div>
                          ))}
                          <button onClick={() => addSmartPart(attIdx, "field")} style={{ ...btn("ghost"), fontSize: 11, padding: "4px 8px" }}>+ field</button>
                          <button onClick={() => addSmartPart(attIdx, "text")} style={{ ...btn("ghost"), fontSize: 11, padding: "4px 8px" }}>+ text</button>
                        </div>
                        <div style={{ fontSize: 11, color: "#a19f9d" }}>
                          e.g. <code style={{ background: "#0078d4", padding: "1px 5px", borderRadius: 3 }}>First_Name</code> field + <code style={{ background: "#0078d4", padding: "1px 5px", borderRadius: 3 }}>_</code> text + <code style={{ background: "#0078d4", padding: "1px 5px", borderRadius: 3 }}>Last_Name</code> field + <code style={{ background: "#0078d4", padding: "1px 5px", borderRadius: 3 }}>_Invites</code> text → Alice_Smith_Invites.docx
                        </div>
                      </div>

                      {/* Extension picker */}
                      <div style={{ marginBottom: 12 }}>
                        <label style={{ fontSize: 12, color: "#605e5c", marginBottom: 6, display: "block", fontWeight: 500 }}>File extension</label>
                        <select value={att.extension} onChange={e => updateSmartExtension(attIdx, e.target.value)}
                          style={{ ...inputStyle, width: "auto", minWidth: 100, padding: "5px 10px", fontSize: 12 }}>
                          {["pdf","docx","doc","xlsx","xls","pptx","ppt","png","jpg","jpeg","zip","csv","txt"].map(ext => (
                            <option key={ext} value={ext}>{ext}</option>
                          ))}
                        </select>
                      </div>

                      {/* Folder picker */}
                      <div style={{ marginBottom: 12 }}>
                        <label style={{ fontSize: 12, color: "#605e5c", marginBottom: 6, display: "block", fontWeight: 500 }}>Folder containing the files</label>
                        <input type="file" multiple webkitdirectory="" style={{ display: "none" }}
                          ref={el => { if (!smartFolderRefs.current) smartFolderRefs.current = []; smartFolderRefs.current[attIdx] = el; }}
                          onChange={e => handleSmartFolder(attIdx, e)} />
                        <div onClick={() => smartFolderRefs.current?.[attIdx]?.click()}
                          onMouseEnter={e => e.currentTarget.style.borderColor = "#0078d4"}
                          onMouseLeave={e => e.currentTarget.style.borderColor = "#d2d0ce"}
                          style={{ border: "2px dashed #d2d0ce", borderRadius: 8, padding: "12px 20px", cursor: "pointer", textAlign: "center", fontSize: 13, color: "#605e5c", transition: "border-color 0.2s", marginBottom: 8 }}>
                          {att.folderFiles.length > 0
                            ? <span style={{ color: "#107c10" }}>✓ {att.folderFiles.length} file{att.folderFiles.length !== 1 ? "s" : ""} loaded from folder</span>
                            : "Click to select folder"}
                        </div>

                        {/* File list for troubleshooting */}
                        {att.folderFiles.length > 0 && (
                          <details style={{ marginTop: 4 }}>
                            <summary style={{ fontSize: 11, color: "#605e5c", cursor: "pointer", userSelect: "none" }}>
                              Show loaded files ({att.folderFiles.length}) — for troubleshooting
                            </summary>
                            <div style={{ marginTop: 6, maxHeight: 160, overflowY: "auto", background: "#f3f2f1", border: "1px solid #d2d0ce", borderRadius: 6, padding: "8px 12px" }}>
                              {att.folderFiles.map((f, fi) => (
                                <div key={fi} style={{ fontSize: 11, fontFamily: "monospace", color: "#323130", padding: "2px 0", borderBottom: fi < att.folderFiles.length - 1 ? "1px solid #edebe9" : "none" }}>
                                  {f.name}
                                </div>
                              ))}
                            </div>
                          </details>
                        )}
                      </div>

                      {/* Live preview */}
                        {att.parts.some(p => p.value) && filteredRows.length > 0 && att.folderFiles.length > 0 && matched && (
                            <div style={{ padding: "8px 12px", borderRadius: 6, background: "#dff6dd", border: "1px solid #107c1044", fontSize: 12 }}>

                          <span style={{ color: "#605e5c" }}>Preview for <strong>{previewRow["First_Name"] || previewRow["Email"] || "recipient 1"}</strong>: </span>
                          <span style={{ fontFamily: "monospace", color: "#107c10" }}>{previewFilename}</span>

                          <span style={{ fontFamily: "monospace", color: matched ? "#107c10" : "#323130" }}>{previewFilename}</span>
                          {att.folderFiles.length > 0 && (
                            <span style={{ marginLeft: 8, color: matched ? "#107c10" : "#d13438" }}>
                              {matched ? "✓ file found" : "✗ not found — check the filename matches exactly"}
                            </span>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })}
                <button onClick={addSmartAttachment} style={{ ...btn("ghost"), fontSize: 12 }}>+ Add another attachment</button>
              </div>

              {/* FIXED ATTACHMENTS */}
              <div>
                <div style={{ fontSize: 13, fontWeight: 600, color: "#323130", marginBottom: 10 }}>
                  Fixed attachments <span style={{ fontSize: 11, fontWeight: 400, color: "#605e5c" }}>(same file sent to every recipient)</span>
                </div>
                <input ref={fixedFileRef} type="file" multiple style={{ display: "none" }} onChange={handleFixedFiles} />
                <div onClick={() => fixedFileRef.current.click()}
                  onMouseEnter={e => e.currentTarget.style.borderColor = "#0078d4"}
                  onMouseLeave={e => e.currentTarget.style.borderColor = "#d2d0ce"}
                  ref={attachmentUploadRef}
                  style={{ border: "2px dashed #d2d0ce", borderRadius: 8, padding: "14px 20px", cursor: "pointer", color: "#605e5c", marginBottom: 10, transition: "border-color 0.2s", textAlign: "center", fontSize: 13 }}>
                  Click to pick files (multiple allowed)
                </div>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
                  {fixedFiles.map(f => <AttachmentPill key={f.name} name={f.name} onRemove={() => removeFixedFile(f.name)} />)}
                </div>
              </div>
            </div>

            <div style={{ marginBottom: 16 }} ref={categoryFieldRef}>
            <div
              style={{
                background: "#ffffff",
                border: "1px solid #d2d0ce",
                borderRadius: 10,
                padding: 24,
                marginBottom: 20
              }}
            >
              <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 16 }}>
                Category
              </div>

            <input
              style={inputStyle}
              value={category}
              onChange={(e) => setCategory(e.target.value)}
              placeholder="e.g. ifbstudents, engineering, cohort2026"
            />
          </div>
          </div>
          </>
        )}

        {/* STEP 2 */}
        {step === 2 && (
          <>
            <div style={card}>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16 }}>
                <div style={{ fontSize: 14, fontWeight: 600 }}>Preview Merged Emails</div>
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <button style={btn("ghost")} disabled={previewIdx === 0} onClick={() => setPreviewIdx(i => Math.max(0, i - 1))}>← Prev</button>
                  <span style={{ fontSize: 13, color: "#605e5c" }}>{previewIdx + 1} / {filteredRows.length}</span>
                  <button style={btn("ghost")} disabled={previewIdx === filteredRows.length - 1} onClick={() => setPreviewIdx(i => Math.min(filteredRows.length - 1, i + 1))}>Next →</button>
                </div>
              </div>
              <div style={{ marginBottom: 20 }} ref={previewControlsRef}>
                <label style={labelStyle}>Jump to recipient</label>
                <select style={{ ...inputStyle, width: "auto", minWidth: 280 }} value={previewIdx} onChange={e => setPreviewIdx(Number(e.target.value))}>
                  {filteredRows.map((row, i) => (
                    <option key={i} value={i}>{i + 1}. {row["First_Name"] || ""} {row["Last_Name"] || ""} — {row["Email"] || row[headers[0]] || `Row ${i + 1}`}</option>
                  ))}
                </select>
              </div>
              <div style={{ background: "#faf9f8", border: "1px solid #d2d0ce", borderRadius: 8, overflow: "hidden" }}>
                <div style={{ padding: "16px 20px", borderBottom: "1px solid #edebe9", background: "#ffffff" }}>
                  {[
                    ["To", currentRow["Email"] || currentRow["email"] || currentRow[headers[0]] || "—"],
                    ["Subject", previewSubject],
                    ...(previewCc ? [["Cc", previewCc]] : []),
                    ...(previewBcc ? [["Bcc", previewBcc]] : []),
                    ...(previewReplyTo ? [["ReplyTo", previewReplyTo]] : []),
                  ].map(([lbl, val]) => (
                    <div key={lbl} style={{ display: "flex", gap: 12, marginBottom: 8, alignItems: "flex-start" }}>
                      <span style={{ color: "#605e5c", fontSize: 12, fontWeight: 600, minWidth: 60, paddingTop: 1 }}>{lbl}</span>
                      <span style={{ color: "#323130", fontSize: 13 }}>{val}</span>
                    </div>
                  ))}
                  <div style={{ display: "flex", gap: 12, marginTop: 4, alignItems: "flex-start" }}>
                    <span style={{ color: "#605e5c", fontSize: 12, fontWeight: 600, minWidth: 60 }}>Attach</span>
                    <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                      {(() => {
                        const all = [...resolveSmartAttachments(currentRow), ...resolveAttachments(currentRow, attachmentColumn, fixedFiles)];
                        return all.length === 0
                          ? <span style={{ color: "#a19f9d", fontSize: 12, fontStyle: "italic" }}>None</span>
                          : all.map((a, i) => <AttachmentPill key={i} name={a.name} />);
                      })()}
                    </div>
                  </div>
                </div>

                <div
                  style={{ padding: 20, fontSize: 14, lineHeight: 1.7, minHeight: 180, background: "#ffffff", color: "#000", border: "1px solid #edebe9", borderTop: "none" }}
                  dangerouslySetInnerHTML={{ __html: previewBodyHtml }}
                />
              </div>
              {previewBodyHtml.includes("{{") && (
                <div style={{ padding: "10px 14px", borderRadius: 6, border: "1px solid #ca501055", background: "#fef0e3", color: "#ca5010", fontSize: 13, marginTop: 16 }}>
                  ⚠️ Some fields couldn't be resolved — check column names match placeholders exactly.
                </div>
              )}
            </div>
            <div style={card}>
              <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 16 }}>All Selected Recipients ({filteredRows.length})</div>
              <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                  <thead><tr><th style={th}>#</th><th style={th}>Name</th><th style={th}>Email</th><th style={th}>Merged Subject</th></tr></thead>
                  <tbody>
                    {filteredRows.map((row, i) => (
                      <tr key={i} style={{ cursor: "pointer", background: i === previewIdx ? "#deecf922" : "transparent" }} onClick={() => setPreviewIdx(i)}>
                        <td style={{ ...td, color: "#605e5c", width: 40 }}>{i + 1}</td>
                        <td style={td}>{row["First_Name"] || ""} {row["Last_Name"] || ""}</td>
                        <td style={{ ...td, color: "#605e5c" }}>{row["Email"] || "—"}</td>
                        <td style={{ ...td, color: "#605e5c" }}>{merge(template.subject, row)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </>
        )}

        {/* STEP 3 */}
        {step === 3 && (
          <div style={card}>
            <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 16 }}>Save to Outlook Drafts</div>
            {drafts.length === 0 && (
              <>
                <div style={{ padding: "10px 14px", borderRadius: 6, border: "1px solid #0078d455", background: "#deecf9", color: "#0078d4", fontSize: 13, marginBottom: 20 }}>
                  This will create <strong>{filteredRows.length} real draft emails</strong> in your Outlook Drafts folder (<strong>{account.username}</strong>). No emails will be sent automatically.
                </div>
                <div style={{ background: "#faf9f8", border: "1px solid #d2d0ce", borderRadius: 8, padding: "16px 20px", marginBottom: 20 }}>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, fontSize: 13 }}>
                    {[
                      ["Recipients", filteredRows.length],
                      ["Filter applied", filterSummary || "None (all)"],
                      ["Subject template", template.subject || "—"],
                      ["Template", templateFileName || "(typed in app)"],
                      ["Cc", template.cc || "none"],
                      ["Bcc", template.bcc || "none"],
                      ["ReplyTo", template.replyTo || "none"],
                      ["Category", category || "uncategorised"],
                    ].map(([lbl, val]) => (
                      <div key={lbl} style={{ display: "flex", gap: 8 }}>
                        <span style={{ color: "#605e5c", minWidth: 130 }}>{lbl}:</span>
                        <span style={{ color: "#323130", fontWeight: 500 }}>{String(val)}</span>
                      </div>
                    ))}
                  </div>
                </div>
                <button style={btn("primary")} onClick={saveDrafts} ref={saveDraftsBtnRef}>
                  Save {filteredRows.length} Drafts to Outlook
                </button>
              </>
            )}
            {drafts.length > 0 && (
              <>
                <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 20 }}>
                  <div style={{ flex: 1, background: "#edebe9", borderRadius: 4, height: 6 }}>
                    <div style={{ width: `${(savedCount / filteredRows.length) * 100}%`, height: "100%", background: saving ? "#0078d4" : "#107c10", borderRadius: 4, transition: "width 0.3s" }} />
                  </div>
                  <span style={{ fontSize: 12, color: "#605e5c", whiteSpace: "nowrap" }}>{savedCount} / {filteredRows.length}</span>
                </div>
                {saveError && (
                  <div style={{ padding: "10px 14px", borderRadius: 6, border: "1px solid #d1343844", background: "#fde7e9", color: "#d13438", fontSize: 13, marginBottom: 16 }}>
                    ⚠️ {saveError}
                  </div>
                )}
                {!saving && savedCount === filteredRows.length && (
                  <div style={{ padding: "10px 14px", borderRadius: 6, border: "1px solid #107c1055", background: "#dff6dd", color: "#107c10", fontSize: 13, marginBottom: 20 }}>
                    ✓ All {filteredRows.length} drafts saved to Outlook! Open Outlook and check your Drafts folder.
                  </div>
                )}
                {drafts.map((d, i) => (
                  <div key={i} style={{ background: "#faf9f8", border: `1px solid ${d.status === "saved" ? "#107c1044" : d.status === "error" ? "#d1343844" : "#d2d0ce"}`, borderRadius: 8, padding: "12px 16px", marginBottom: 8, transition: "border-color 0.3s" }}>
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
                      <div>
                        <span style={{ fontWeight: 600, fontSize: 13 }}>{d.to}</span>
                        <span style={{ color: "#605e5c", fontSize: 12, marginLeft: 10 }}>{d.subject}</span>
                      </div>
                      <span style={{ padding: "2px 8px", borderRadius: 20, fontSize: 11, fontWeight: 600, background: d.status === "saved" ? "#dff6dd" : d.status === "error" ? "#fde7e9" : "#edebe9", color: d.status === "saved" ? "#107c10" : d.status === "error" ? "#d13438" : "#605e5c", border: `1px solid ${d.status === "saved" ? "#107c1044" : d.status === "error" ? "#d1343844" : "#605e5c44"}` }}>
                        {d.status === "saved" ? "✓ saved to Outlook" : d.status === "error" ? `✗ ${d.error}` : "pending..."}
                      </span>
                    </div>
                  </div>
                ))}
                {!saving && (
                  <button style={{ ...btn("ghost"), marginTop: 16 }} onClick={() => { setDrafts([]); setSavedCount(0); setStep(0); setAllRows([]); setHeaders([]); setFileName(""); setFilters([]); setAttachmentColumn(null); setFixedFiles([]); setTemplateFileName(""); setSmartAttachments([{ parts: [{ type: "field", value: "" }], extension: "pdf", folderFiles: [] }]); }}>
                    ↩ Start new merge
                  </button>
                )}
              </>
            )}
          </div>
        )}

        {/* NAV */}
        {drafts.length === 0 && (
          <div style={{ display: "flex", justifyContent: "space-between", marginTop: 8 }}>
            <button style={btn("ghost")} onClick={() => setStep(s => Math.max(0, s - 1))} disabled={step === 0}>← Back</button>
            {step < STEPS.length - 1 && (
              <button
                style={{ ...btn(canNext() ? "blue" : "ghost"), opacity: canNext() ? 1 : 0.5, cursor: canNext() ? "pointer" : "not-allowed" }}
                onClick={() => canNext() && setStep(s => s + 1)}
              >
                {step === 2 ? "Go to Save Drafts →" : "Next →"}
              </button>
            )}
          </div>
        )}
      </div>

      {signatureModalOpen && (
        <SignatureModal
          onClose={() => setSignatureModalOpen(false)}
          onSave={saveNewSignature}
        />
      )}

      {tourActive && TOUR_STEPS[tourStepIdx] && (
        <OnboardingTour
          stepIndex={tourStepIdx}
          totalSteps={TOUR_STEPS.length}
          title={TOUR_STEPS[tourStepIdx].title}
          body={TOUR_STEPS[tourStepIdx].body}
          rect={tourRect}
          onNext={tourNext}
          onBack={tourBack}
          onSkip={tourSkip}
          offsetX={TOUR_STEPS[tourStepIdx].offsetX || 0}
          placement={TOUR_STEPS[tourStepIdx].placement}
        />
      )}
    </div>
  );
}

const EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

function findEmailHeader(headers) {
  return headers.find(h => ["email", "email_address", "emailaddress", "e-mail"].includes(String(h).trim().toLowerCase().replace(/\s+/g, "_"))) || null;
}

function templateFields(template) {
  const fields = new Set();
  Object.values(template).forEach(value => {
    String(value || "").replace(/\{\{([^{}]+)\}\}/g, (_, field) => {
      fields.add(field.trim());
      return _;
    });
  });
  return [...fields];
}

function validateRecipientRows(headers, rows, template) {
  const emailHeader = findEmailHeader(headers);
  const requiredFields = templateFields(template);
  const seenEmails = new Map();
  const issues = [];
  const invalidRows = new Set();

  const addIssue = (row, field, severity, code, message, action) => {
    issues.push({ sourceRow: row.__sourceRow, row, field, severity, code, message, action });
    if (severity === "Error") invalidRows.add(row.__sourceRow);
  };

  rows.forEach(row => {
    const populated = headers.some(h => String(row[h] ?? "").trim() !== "");
    if (!populated) {
      addIssue(row, "All fields", "Error", "EMPTY_ROW", "The row is empty.", "Remove the row or add recipient data.");
      return;
    }

    if (!emailHeader) {
      addIssue(row, "Email", "Error", "MISSING_EMAIL_COLUMN", "No recognised email column was found.", "Add a column named Email or Email Address.");
    } else {
      const rawEmail = String(row[emailHeader] ?? "");
      const email = rawEmail.trim();
      if (!email) {
        addIssue(row, emailHeader, "Error", "MISSING_EMAIL", "The recipient email address is missing.", "Enter one valid email address.");
      } else if (/[;,]/.test(email) || email.split(/\s+/).filter(Boolean).length > 1) {
        addIssue(row, emailHeader, "Error", "MULTIPLE_EMAILS", "More than one email address appears in the email cell.", "Keep one email address per row.");
      } else if (!EMAIL_PATTERN.test(email)) {
        addIssue(row, emailHeader, "Error", "INVALID_EMAIL", "The email address format is invalid.", "Correct the email address.");
      } else {
        const normalised = email.toLowerCase();
        if (seenEmails.has(normalised)) {
          addIssue(row, emailHeader, "Error", "DUPLICATE_EMAIL", `Duplicate of spreadsheet row ${seenEmails.get(normalised)}.`, "Remove the duplicate recipient.");
        } else {
          seenEmails.set(normalised, row.__sourceRow);
        }
      }
    }

    headers.forEach(header => {
      const raw = String(row[header] ?? "");
      if (raw && raw !== raw.trim()) {
        addIssue(row, header, "Warning", "WHITESPACE_TRIMMED", "Leading or trailing whitespace will be ignored.", "Review the value if the spacing is intentional.");
      }
    });

    requiredFields.forEach(field => {
      if (!headers.includes(field)) {
        addIssue(row, field, "Error", "MISSING_TEMPLATE_COLUMN", `The template uses {{${field}}}, but the spreadsheet has no matching column.`, `Add a ${field} column or remove the placeholder.`);
      } else if (String(row[field] ?? "").trim() === "") {
        addIssue(row, field, "Error", "MISSING_TEMPLATE_VALUE", `A value required by {{${field}}} is missing.`, `Enter a value for ${field}.`);
      }
    });
  });

  return {
    emailHeader,
    issues,
    validRows: rows.filter(row => !invalidRows.has(row.__sourceRow)).map(row => {
      const clean = { ...row };
      headers.forEach(h => { if (typeof clean[h] === "string") clean[h] = clean[h].trim(); });
      return clean;
    }),
    errorRows: invalidRows.size,
    warningRows: new Set(issues.filter(i => i.severity === "Warning").map(i => i.sourceRow)).size,
  };
}

function csvCell(value) {
  let text = String(value ?? "");
  if (/^[=+\-@]/.test(text)) text = `'${text}`;
  return `"${text.replace(/"/g, '""')}"`;
}

function downloadValidationReport(fileName, headers, rows, validation) {
  const reportHeaders = ["Status", "Spreadsheet Row", "Recipient Email", "Recipient Name", "Affected Field", "Severity", "Issue Code", "Explanation", "Recommended Action", "Original Row Data"];
  const emailHeader = validation.emailHeader;
  const nameHeaders = headers.filter(h => /^(first[ _-]?name|last[ _-]?name|name)$/i.test(h));
  const byRow = new Map(validation.issues.map(issue => [issue.sourceRow, []]));
  validation.issues.forEach(issue => byRow.get(issue.sourceRow).push(issue));
  const lines = [reportHeaders.map(csvCell).join(",")];
  rows.forEach(row => {
    const rowIssues = byRow.get(row.__sourceRow) || [];
    const entries = rowIssues.length ? rowIssues : [{ field: "", severity: "", code: "", message: "No validation issues found.", action: "No action required." }];
    const status = rowIssues.some(i => i.severity === "Error") ? "Excluded" : rowIssues.length ? "Accepted with warning" : "Valid";
    entries.forEach(issue => lines.push([
      status, row.__sourceRow, emailHeader ? row[emailHeader] : "", nameHeaders.map(h => row[h]).filter(Boolean).join(" "),
      issue.field, issue.severity, issue.code, issue.message, issue.action,
      JSON.stringify(Object.fromEntries(headers.map(h => [h, row[h]]))),
    ].map(csvCell).join(",")));
  });
  const blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = `${(fileName || "recipients").replace(/\.[^.]+$/, "")}-validation-report.csv`;
  link.click();
  URL.revokeObjectURL(link.href);
}
