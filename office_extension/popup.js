const STORAGE_KEY = "office_menu_groups";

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

let groups = [];

const groupSelect = document.getElementById("groupSelect");
const newTextInput = document.getElementById("newTextInput");
const addBtn = document.getElementById("addBtn");
const addGroupBtn = document.getElementById("addGroupBtn");
const resetBtn = document.getElementById("resetBtn");
const groupsContainer = document.getElementById("groupsContainer");
const statusEl = document.getElementById("status");

function showStatus(msg, isError = false) {
  if (!statusEl) return;
  statusEl.textContent = msg;
  statusEl.style.color = isError ? "#dc2626" : "#15803d";
}

function storageGet(key) {
  return new Promise((resolve, reject) => {
    chrome.storage.local.get([key], (res) => {
      if (chrome.runtime.lastError) return reject(chrome.runtime.lastError);
      resolve(res[key]);
    });
  });
}

function storageSet(obj) {
  return new Promise((resolve, reject) => {
    chrome.storage.local.set(obj, () => {
      if (chrome.runtime.lastError) return reject(chrome.runtime.lastError);
      resolve();
    });
  });
}

async function saveGroups(message = "تم الحفظ") {
  try {
    await storageSet({ [STORAGE_KEY]: groups });
    showStatus(message, false);
  } catch (e) {
    showStatus("فشل الحفظ: " + e.message, true);
  }
}

function renderGroupSelect() {
  const prev = Number(groupSelect.value || 0);
  groupSelect.innerHTML = "";
  groups.forEach((_, idx) => {
    const opt = document.createElement("option");
    opt.value = String(idx);
    opt.textContent = `مجموعة ${idx + 1}`;
    groupSelect.appendChild(opt);
  });
  groupSelect.value = String(Math.min(prev, Math.max(0, groups.length - 1)));
}

function render() {
  renderGroupSelect();
  groupsContainer.innerHTML = "";

  groups.forEach((group, gIdx) => {
    const groupEl = document.createElement("div");
    groupEl.className = "group";

    const header = document.createElement("div");
    header.className = "group-header";
    header.innerHTML = `<span>مجموعة ${gIdx + 1} (${group.length})</span>`;

    if (groups.length > 1) {
      const delGroupBtn = document.createElement("button");
      delGroupBtn.type = "button";
      delGroupBtn.className = "danger";
      delGroupBtn.textContent = "حذف المجموعة";
      delGroupBtn.addEventListener("click", async () => {
        groups.splice(gIdx, 1);
        render();
        await saveGroups("تم حذف المجموعة");
      });
      header.appendChild(delGroupBtn);
    }
    groupEl.appendChild(header);

    group.forEach((item, iIdx) => {
      const row = document.createElement("div");
      row.className = "item-row";

      const input = document.createElement("input");
      input.type = "text";
      input.value = item.text;

      const saveBtn = document.createElement("button");
      saveBtn.type = "button";
      saveBtn.className = "save-item";
      saveBtn.textContent = "حفظ";
      saveBtn.addEventListener("click", async () => {
        const updated = input.value.trim();
        if (!updated) return;
        groups[gIdx][iIdx].text = updated;
        await saveGroups("تم تعديل الجملة");
      });

      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "danger";
      delBtn.textContent = "×";
      delBtn.addEventListener("click", async () => {
        groups[gIdx].splice(iIdx, 1);
        render();
        await saveGroups("تم حذف الجملة");
      });

      row.append(input, saveBtn, delBtn);
      groupEl.appendChild(row);
    });

    groupsContainer.appendChild(groupEl);
  });
}

addBtn.addEventListener("click", async () => {
  const text = newTextInput.value.trim();
  if (!text) return;
  const gIdx = Number(groupSelect.value || 0);
  if (!groups[gIdx]) groups[gIdx] = [];
  groups[gIdx].push({ id: `c_${Date.now()}`, text });
  newTextInput.value = "";
  render();
  await saveGroups("تمت الإضافة");
});

addGroupBtn.addEventListener("click", async () => {
  groups.push([]);
  render();
  groupSelect.value = String(groups.length - 1);
  await saveGroups("تمت إضافة مجموعة");
});

resetBtn.addEventListener("click", async () => {
  groups = JSON.parse(JSON.stringify(DEFAULT_GROUPS));
  render();
  await saveGroups("تمت الاستعادة");
});

(async function init() {
  try {
    const stored = await storageGet(STORAGE_KEY);
    groups = Array.isArray(stored) && stored.length > 0
      ? stored
      : JSON.parse(JSON.stringify(DEFAULT_GROUPS));
    render();
  } catch (e) {
    showStatus("خطأ في التحميل: " + e.message, true);
  }
})();