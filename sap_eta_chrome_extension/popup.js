document.getElementById("startBtn").addEventListener("click", async () => {
  const year = document.getElementById("yearInput").value.trim();
  const type = document.getElementById("typeSelect").value;
  const statusEl = document.getElementById("status");
  const startBtn = document.getElementById("startBtn");

  if (!year || year.length !== 4) {
    statusEl.textContent = "⚠️ يرجى إدخال سنة صحيحة (مثال: 2026).";
    return;
  }

  startBtn.disabled = true;
  statusEl.textContent = "جاري حقن السكربت في الصفحة الحالية...";

  try {
    const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });

    if (!tab || !tab.id) {
      statusEl.textContent = "⚠️ لم يتم العثور على تبويب نشط.";
      startBtn.disabled = false;
      return;
    }

    await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      func: runSAPDownloader,
      args: [year, type]
    });

    statusEl.textContent = `✅ تم بدء التحميل لسنة ${year} (${type === "both" ? "بيع وشراء" : type === "sales" ? "بيع" : "شراء"}). يمكنك متابعة التفاصيل في Console (F12).`;
  } catch (err) {
    statusEl.textContent = "❌ خطأ: " + err.message;
  } finally {
    startBtn.disabled = false;
  }
});

async function runSAPDownloader(YEAR, TYPE) {
  const typesToRun = TYPE === "sales" ? ["sales"] : TYPE === "purchases" ? ["purchases"] : ["sales", "purchases"];

  const sleep = (ms) => new Promise(resolve => setTimeout(resolve, ms));

  function triggerClick(el) {
    if (!el) return false;
    el.scrollIntoView({ behavior: "smooth", block: "center" });
    el.click();
    return true;
  }

  // ⚠️ Selectors الخاصة بصفحة SAP UI5 - يمكن تعديلها عند الحاجة لمطابقة العناصر الفعلية
  const SELECTORS = {
    salesTab: () => Array.from(document.querySelectorAll('button, [role="tab"], .sapMITBFilter'))
      .find(el => el.innerText.includes('بيع') || el.innerText.includes('المبيعات')),
    purchasesTab: () => Array.from(document.querySelectorAll('button, [role="tab"], .sapMITBFilter'))
      .find(el => el.innerText.includes('شراء') || el.innerText.includes('المشتريات')),
    periodInput: () => document.querySelector('input[type="text"][id*="period"], input[type="text"][id*="date"], .sapMInputBaseInner'),
    searchBtn: () => Array.from(document.querySelectorAll('button'))
      .find(el => el.innerText.includes('بحث') || el.innerText.includes('عرض') || el.innerText.includes('Go')),
    exportBtn: () => Array.from(document.querySelectorAll('button, span[role="button"]'))
      .find(el => el.title?.includes('Excel') || el.innerText.includes('تصدير') || el.innerText.includes('Excel'))
  };

  console.log(`🚀 [SAP ETA Extension] بدء تحميل بيانات سنة ${YEAR} لـ:`, typesToRun);

  for (const currentType of typesToRun) {
    console.log(`
=== بدء نوع: ${currentType === 'sales' ? 'البيع' : 'الشراء'} ===`);

    const tabEl = currentType === "sales" ? SELECTORS.salesTab() : SELECTORS.purchasesTab();
    if (tabEl) {
      triggerClick(tabEl);
      await sleep(2000);
    } else {
      console.warn(`لم يتم العثور على تبويب ${currentType} تلقائياً، سيتم المتابعة على الصفحة الحالية.`);
    }

    for (let month = 1; month <= 12; month++) {
      const monthStr = String(month).padStart(2, '0');
      console.log(`جاري تجهيز شهر ${monthStr}/${YEAR} (${currentType})...`);

      const input = SELECTORS.periodInput();
      if (input) {
        input.value = `${monthStr}/${YEAR}`;
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
      }

      const searchBtn = SELECTORS.searchBtn();
      if (searchBtn) {
        triggerClick(searchBtn);
        await sleep(3000);
      }

      const exportBtn = SELECTORS.exportBtn();
      if (exportBtn) {
        triggerClick(exportBtn);
        console.log(`✅ تم إرسال طلب تحميل شهر ${monthStr}/${YEAR}`);
        await sleep(4000);
      } else {
        console.warn(`⚠️ لم يتم العثور على زر التصدير لشهر ${monthStr}/${YEAR}`);
      }
    }
  }

  console.log("🎉 اكتملت عملية تحميل جميع الشهور المختارة!");
}
