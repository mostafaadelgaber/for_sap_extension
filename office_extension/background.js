const PARENT_ID = "office_parent";
const STORAGE_KEY = "office_menu_groups";
const CONTEXTS = ["editable", "page", "selection"];

const DEFAULT_GROUPS = [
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

let TEXT_BY_ID = new Map();

function rebuildLookupMap(groups) {
  TEXT_BY_ID = new Map();
  groups.forEach((group, gIdx) => {
    group.forEach((item, iIdx) => {
      const id = item.id || `g${gIdx + 1}_${iIdx + 1}`;
      TEXT_BY_ID.set(id, item.text);
    });
  });
}

async function getStoredGroups() {
  const data = await chrome.storage.local.get(STORAGE_KEY);
  if (Array.isArray(data[STORAGE_KEY]) && data[STORAGE_KEY].length > 0) {
    return data[STORAGE_KEY];
  }
  await chrome.storage.local.set({ [STORAGE_KEY]: DEFAULT_GROUPS });
  return DEFAULT_GROUPS;
}

async function buildContextMenu() {
  const groups = await getStoredGroups();
  rebuildLookupMap(groups);

  chrome.contextMenus.removeAll(() => {
    chrome.contextMenus.create({
      id: PARENT_ID,
      title: "office",
      contexts: CONTEXTS
    });

    groups.forEach((group, groupIndex) => {
      if (groupIndex > 0) {
        chrome.contextMenus.create({
          id: `separator_${groupIndex}`,
          parentId: PARENT_ID,
          type: "separator",
          contexts: CONTEXTS
        });
      }

      group.forEach((item, itemIndex) => {
        const id = item.id || `g${groupIndex + 1}_${itemIndex + 1}`;
        chrome.contextMenus.create({
          id,
          parentId: PARENT_ID,
          title: item.text,
          contexts: CONTEXTS
        });
      });
    });

    console.log("[Office Menu] Context menu registered successfully.");
  });
}

chrome.runtime.onInstalled.addListener(() => {
  buildContextMenu();
});

chrome.runtime.onStartup.addListener(() => {
  buildContextMenu();
});

chrome.storage.onChanged.addListener((changes, areaName) => {
  if (areaName === "local" && changes[STORAGE_KEY]) {
    buildContextMenu();
  }
});

chrome.contextMenus.onClicked.addListener(async (info, tab) => {
  if (TEXT_BY_ID.size === 0) {
    const groups = await getStoredGroups();
    rebuildLookupMap(groups);
  }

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