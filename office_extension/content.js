(() => {
  // Prevent duplicate listeners if injected multiple times
  if (window.__officeContextMenuLoaded) {
    return;
  }
  window.__officeContextMenuLoaded = true;

  let lastRightClickedElement = null;
  let lastSelectionRange = null;
  let lastInputSelection = null;

  function isTextInput(el) {
    if (!el || el.nodeType !== Node.ELEMENT_NODE) return false;
    const tag = el.tagName.toLowerCase();
    if (tag === "textarea") return !el.disabled && !el.readOnly;
    if (tag === "input") {
      const type = (el.type || "text").toLowerCase();
      const allowedTypes = ["text", "search", "url", "tel", "email", "password"];
      return allowedTypes.includes(type) && !el.disabled && !el.readOnly;
    }
    return false;
  }

  function isContentEditable(el) {
    if (!el || el.nodeType !== Node.ELEMENT_NODE) return false;
    return el.isContentEditable || el.getAttribute("contenteditable") === "true";
  }

  function findEditableAncestor(node) {
    let curr = node;
    while (curr && curr !== document.body && curr !== document.documentElement) {
      if (isTextInput(curr) || isContentEditable(curr)) {
        return curr;
      }
      curr = curr.parentElement;
    }
    return null;
  }

  function findWhatsAppComposer() {
    if (!location.hostname.includes("web.whatsapp.com")) return null;

    // Prioritize quote-reply / active popup composer if open, then main footer composer
    const selectors = [
      'div[contenteditable="true"][role="textbox"][data-lexical-editor="true"]',
      'footer div[contenteditable="true"][role="textbox"]',
      'div[contenteditable="true"][role="textbox"]'
    ];

    for (const sel of selectors) {
      const candidates = Array.from(document.querySelectorAll(sel));
      // Pick the last visible candidate (often the active reply/main box)
      for (let i = candidates.length - 1; i >= 0; i--) {
        const el = candidates[i];
        if (el.offsetParent !== null) {
          return el;
        }
      }
    }
    return null;
  }

  // Save the element and caret/selection on right-click
  document.addEventListener(
    "contextmenu",
    (event) => {
      const editable = findEditableAncestor(event.target);
      lastRightClickedElement = editable || event.target;
      lastSelectionRange = null;
      lastInputSelection = null;

      if (editable && isTextInput(editable)) {
        lastInputSelection = {
          start: editable.selectionStart ?? editable.value.length,
          end: editable.selectionEnd ?? editable.value.length
        };
      } else {
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0) {
          lastSelectionRange = sel.getRangeAt(0).cloneRange();
        }
      }
    },
    true
  );

  function resolveTargetElement() {
    const active = findEditableAncestor(document.activeElement);
    if (active) return active;

    const last = findEditableAncestor(lastRightClickedElement);
    if (last && document.contains(last)) return last;

    const waComposer = findWhatsAppComposer();
    if (waComposer) return waComposer;

    return null;
  }

  function restoreContentEditableSelection(target) {
    target.focus();
    const sel = window.getSelection();
    if (!sel) return;

    if (
      lastSelectionRange &&
      target.contains(lastSelectionRange.commonAncestorContainer)
    ) {
      sel.removeAllRanges();
      sel.addRange(lastSelectionRange);
    } else {
      // Place caret at the end of the editable element
      const range = document.createRange();
      range.selectNodeContents(target);
      range.collapse(false);
      sel.removeAllRanges();
      sel.addRange(range);
    }
  }

  function insertIntoContentEditable(target, text) {
    restoreContentEditableSelection(target);

    const beforeText = (target.innerText || "").trim();

    // Primary strategy for Lexical (WhatsApp Web): synthetic paste event
    try {
      const dataTransfer = new DataTransfer();
      dataTransfer.setData("text/plain", text);

      const pasteEvent = new ClipboardEvent("paste", {
        bubbles: true,
        cancelable: true,
        clipboardData: dataTransfer
      });

      const notCanceled = target.dispatchEvent(pasteEvent);

      // Verify whether the text was actually inserted by Lexical/editor
      setTimeout(() => {
        const afterText = (target.innerText || "").trim();
        const inserted = afterText.includes(text.trim()) || (afterText.length > beforeText.length && !notCanceled);

        if (!inserted) {
          console.log("[Office Menu] Paste event did not update editor; applying execCommand fallback.");
          restoreContentEditableSelection(target);
          document.execCommand("insertText", false, text);
          target.dispatchEvent(
            new InputEvent("input", {
              bubbles: true,
              cancelable: true,
              inputType: "insertText",
              data: text
            })
          );
        }
      }, 30);

      console.log("[Office Menu] Dispatched paste event into contenteditable element.");
    } catch (err) {
      console.warn("[Office Menu] Synthetic paste failed, using fallback:", err);
      document.execCommand("insertText", false, text);
      target.dispatchEvent(
        new InputEvent("input", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: text
        })
      );
    }
  }

  function insertIntoInput(target, text) {
    target.focus();
    const start =
      lastInputSelection && target === lastRightClickedElement
        ? lastInputSelection.start
        : (target.selectionStart ?? target.value.length);
    const end =
      lastInputSelection && target === lastRightClickedElement
        ? lastInputSelection.end
        : (target.selectionEnd ?? target.value.length);

    const value = target.value || "";
    target.value = value.slice(0, start) + text + value.slice(end);

    const newCaretPos = start + text.length;
    target.setSelectionRange(newCaretPos, newCaretPos);

    target.dispatchEvent(new Event("input", { bubbles: true }));
    target.dispatchEvent(new Event("change", { bubbles: true }));
    console.log("[Office Menu] Inserted text into standard input/textarea.");
  }

  async function copyToClipboardFallback(text) {
    try {
      await navigator.clipboard.writeText(text);
      console.log("[Office Menu] No editable field found; copied reply text to clipboard.");
    } catch (err) {
      console.error("[Office Menu] Failed to copy text to clipboard:", err);
    }
  }

  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (!message || message.action !== "INSERT_OFFICE_TEXT") {
      return;
    }

    const text = message.text;
    const target = resolveTargetElement();

    if (!target) {
      // Final fallback: copy the chosen text to clipboard
      copyToClipboardFallback(text);
      sendResponse({ status: "copied_fallback" });
      return;
    }

    if (isTextInput(target)) {
      insertIntoInput(target, text);
      sendResponse({ status: "inserted_input" });
    } else if (isContentEditable(target)) {
      insertIntoContentEditable(target, text);
      sendResponse({ status: "inserted_contenteditable" });
    } else {
      copyToClipboardFallback(text);
      sendResponse({ status: "copied_fallback" });
    }
  });
})();