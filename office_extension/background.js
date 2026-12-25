const PARENT_ID = "office_parent";
const CONTEXTS = ["editable", "page", "selection"];

const MENU_GROUPS = [
  [
    { id: "g1_1", text: "تم التفريغ شراء" },
    { id: "g1_2", text: "تم التفريغ م.ادارية" },
    { id: "g1_3", text: "تم التفريغ اصول" },
    { id: "g1_4", text: "تم التفريغ في بيان سبيد" },
    { id: "g1_5", text: "تم التفريغ في بيان شركات مودرن سكول مجمع" }
  ],
  [
    { id: "g2_1", text: "تم المراجعة" },
    { id: "g2_2", text: "تم المراجعة في بيان سبيد" },
    { id: "g2_3", text: "تم المراجعة في بيان شركات مودرن سكول مجمع" },
    { id: "g2_4", text: "تم المراجعة في بيان المنافستو" }
  ],
  [
    { id: "g3_1", text: "تم ارشفة  مستندات" },
    { id: "g3_2", text: "تمت أرشفته مسبقًا" },
    { id: "g3_3", text: "تم الارشفة" }
  ]
];

// Build a quick lookup map from menu item ID -> exact text
const TEXT_BY_ID = new Map();
for (const group of MENU_GROUPS) {
  for (const item of group) {
    TEXT_BY_ID.set(item.id, item.text);
  }
}

function buildContextMenu() {
  chrome.contextMenus.removeAll(() => {
    chrome.contextMenus.create({
      id: PARENT_ID,
      title: "office",
      contexts: CONTEXTS
    });

    MENU_GROUPS.forEach((group, groupIndex) => {
      if (groupIndex > 0) {
        chrome.contextMenus.create({
          id: `separator_${groupIndex}`,
          parentId: PARENT_ID,
          type: "separator",
          contexts: CONTEXTS
        });
      }

      for (const item of group) {
        chrome.contextMenus.create({
          id: item.id,
          parentId: PARENT_ID,
          title: item.text,
          contexts: CONTEXTS
        });
      }
    });

    console.log("[Office Menu] Context menu registered successfully.");
  });
}

chrome.runtime.onInstalled.addListener(() => {
  buildContextMenu();
});

chrome.contextMenus.onClicked.addListener(async (info, tab) => {
  const textToInsert = TEXT_BY_ID.get(info.menuItemId);
  if (!textToInsert || !tab || !tab.id) {
    return;
  }

  const payload = {
    action: "INSERT_OFFICE_TEXT",
    text: textToInsert,
    selectedText: info.selectionText || ""
  };

  try {
    await chrome.tabs.sendMessage(tab.id, payload);
  } catch (err) {
    console.warn("[Office Menu] Content script not reachable, injecting now:", err.message);
    try {
      await chrome.scripting.executeScript({
        target: { tabId: tab.id },
        files: ["content.js"]
      });
      await chrome.tabs.sendMessage(tab.id, payload);
    } catch (injectErr) {
      console.error("[Office Menu] Failed to inject content script:", injectErr);
    }
  }
});