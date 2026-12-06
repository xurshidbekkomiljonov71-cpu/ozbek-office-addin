/* ÖZBEK Office Add-in. All conversion runs client-side; no document content is uploaded. */
(() => {
  "use strict";
  const $ = (id) => document.getElementById(id);
  let currentHost = null;
  let officeReady = false;

  const cyrillicMap = {
    "А":"A","Б":"B","В":"V","Г":"G","Д":"D","Е":"E","Ё":"Yo","Ж":"J","З":"Z","И":"I","Й":"Y","К":"K","Л":"L","М":"M","Н":"N","О":"O","П":"P","Р":"R","С":"S","Т":"T","У":"U","Ф":"F","Х":"X","Ц":"Ts","Ч":"Ç","Ш":"Ş","Щ":"Şç","Ъ":"ʼ","Ы":"I","Ь":"","Э":"E","Ю":"Yu","Я":"Ya","Ў":"Ö","Ғ":"Ğ","Қ":"Q","Ҳ":"H",
    "а":"a","б":"b","в":"v","г":"g","д":"d","е":"e","ё":"yo","ж":"j","з":"z","и":"i","й":"y","к":"k","л":"l","м":"m","н":"n","о":"o","п":"p","р":"r","с":"s","т":"t","у":"u","ф":"f","х":"x","ц":"ts","ч":"ç","ш":"ş","щ":"şç","ъ":"ʼ","ы":"i","ь":"","э":"e","ю":"yu","я":"ya","ў":"ö","ғ":"ğ","қ":"q","ҳ":"h"
  };
  const apostrophes = "'’‘ʻʼ`´ʼ";
  const cyrillicRegex = /[А-Яа-яЁёЎўҒғҚқҲҳ]/;

  function mapCyrillicChar(ch, nextChar) {
    const mapped = cyrillicMap[ch];
    if (mapped === undefined) return ch;
    if (!mapped || ch === ch.toLowerCase()) return mapped;
    // Keep all-caps abbreviations upper case; use title case for a normal capital letter.
    if (nextChar && nextChar === nextChar.toUpperCase() && nextChar !== nextChar.toLowerCase()) return mapped.toUpperCase();
    return mapped.charAt(0).toUpperCase() + mapped.slice(1).toLowerCase();
  }

  function convertCyrillic(text) {
    let out = "";
    for (let i = 0; i < text.length; i++) out += mapCyrillicChar(text[i], text[i + 1]);
    return out;
  }

  function convertLatin(text) {
    let out = text;
    // Uzbek O'/G' variants. This mode intentionally assumes Uzbek old Latin text.
    const apostropheClass = "['’‘ʻʼ`´]";
    out = out.replace(new RegExp("([oO])" + apostropheClass, "g"), (m, c) => c === "O" ? "Ö" : "ö");
    out = out.replace(new RegExp("([gG])" + apostropheClass, "g"), (m, c) => c === "G" ? "Ğ" : "ğ");
    out = out.replace(/sh/gi, (m) => m === "SH" ? "Ş" : (m[0] === "S" ? "Ş" : "ş"));
    out = out.replace(/ch/gi, (m) => m === "CH" ? "Ç" : (m[0] === "C" ? "Ç" : "ç"));
    // Normalize remaining Uzbek tutuq apostrophes between letters.
    out = out.replace(/([A-Za-zÖöĞğŞşÇç])['’‘ʻʼ`´]([A-Za-zÖöĞğŞşÇç])/g, "$1ʼ$2");
    return out;
  }

  function convertText(text, mode) {
    const useMode = mode === "auto" ? (cyrillicRegex.test(text) ? "cyrillic" : "latin") : mode;
    return useMode === "cyrillic" ? convertCyrillic(text) : convertLatin(text);
  }

  function setStatus(message, isError = false) {
    const el = $("status");
    el.textContent = message;
    el.style.background = isError ? "#fff0f0" : "#e8f5f3";
    el.style.color = isError ? "#a12e2e" : "#236e67";
  }

  function getMode() { return $("sourceMode").value; }
  function refreshCount() { $("charCount").textContent = `${$("sourceText").value.length.toLocaleString("uz-UZ")} belgi`; }
  function makePreview() {
    const source = $("sourceText").value;
    const result = convertText(source, getMode());
    $("resultText").value = result;
    setStatus(source ? "Konvertatsiya tayyor. Natijani tekshirib, hujjatga qo‘llashingiz mumkin." : "Avval matn kiriting yoki Office hujjatidan tanlangan matnni oling.");
    return result;
  }

  async function readSelection() {
    if (!officeReady || !currentHost) throw new Error("Office muhiti aniqlanmadi. Qo‘shimchani Word, Excel yoki PowerPoint ichidan oching.");
    let text = "";
    if (currentHost === "Word") {
      await Word.run(async (context) => {
        const range = context.document.getSelection();
        range.load("text");
        await context.sync();
        text = range.text || "";
      });
    } else if (currentHost === "Excel") {
      await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.load(["values", "address"]);
        await context.sync();
        text = range.values.map(row => row.map(v => v == null ? "" : String(v)).join("\t")).join("\n");
      });
    } else if (currentHost === "PowerPoint") {
      await PowerPoint.run(async (context) => {
        const range = context.presentation.getSelectedTextRange();
        range.load("text");
        await context.sync();
        text = range.text || "";
      });
    }
    if (!text) setStatus("Matn topilmadi. Hujjat ichida matnni belgilang yoki Excel'da kataklarni tanlang.", true);
    else {
      $("sourceText").value = text;
      refreshCount();
      makePreview();
      setStatus("Tanlangan matn olindi. Endi natijani hujjatga qo‘llashingiz mumkin.");
    }
  }

  async function applySelection() {
    const converted = $("resultText").value || makePreview();
    if (!converted && !$("sourceText").value) throw new Error("Qo‘llash uchun matn yo‘q.");
    if (currentHost === "Word") {
      await Word.run(async (context) => {
        const range = context.document.getSelection();
        range.insertText(converted, Word.InsertLocation.replace);
        await context.sync();
      });
      setStatus("Word: tanlangan matn almashtirildi.");
    } else if (currentHost === "Excel") {
      await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.load("formulas");
        await context.sync();
        const updated = range.formulas.map(row => row.map(value => {
          if (typeof value !== "string" || value.startsWith("=")) return value;
          return convertText(value, getMode());
        }));
        range.formulas = updated;
        await context.sync();
      });
      setStatus("Excel: tanlangan kataklardagi matnlar o‘zgartirildi. Formulalar va formatlash saqlandi.");
    } else if (currentHost === "PowerPoint") {
      await PowerPoint.run(async (context) => {
        const range = context.presentation.getSelectedTextRange();
        range.text = converted;
        await context.sync();
      });
      setStatus("PowerPoint: tanlangan matn almashtirildi.");
    } else {
      throw new Error("Bu Office ilovasi hozircha qo‘llab-quvvatlanmaydi.");
    }
  }

  async function convertWholeHost() {
    if (currentHost === "Word") {
      throw new Error("Word'da hujjatning butun matnini xavfsiz tanlash uchun avval hujjat ichida Ctrl+A bosing, so‘ng ‘Tanlangan matnni olish’ va ‘Natijani tanlangan joyga qo‘yish’ tugmalaridan foydalaning. Rasmlar, jadvallar va formatlar saqlanishi uchun butun hujjatni yashirincha almashtirmaymiz.");
    }
    if (currentHost === "Excel") {
      await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        const range = sheet.getUsedRange();
        range.load("formulas");
        await context.sync();
        const updated = range.formulas.map(row => row.map(value => {
          if (typeof value !== "string" || value.startsWith("=")) return value;
          return convertText(value, getMode());
        }));
        range.formulas = updated;
        await context.sync();
      });
      setStatus("Excel: faol varaqdagi matnli kataklar o‘zgartirildi. Formulalar, sonlar va formatlash saqlandi.");
      return;
    }
    if (currentHost === "PowerPoint") {
      await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load("items");
        await context.sync();
        const textRanges = [];
        for (const slide of slides.items) {
          const shapes = slide.shapes;
          shapes.load("items");
        }
        await context.sync();
        for (const slide of slides.items) {
          for (const shape of slide.shapes.items) {
            const frame = shape.textFrame;
            frame.load("hasText");
            textRanges.push({ frame });
          }
        }
        await context.sync();
        for (const item of textRanges) {
          if (item.frame.hasText) {
            const range = item.frame.textRange;
            range.load("text");
            item.range = range;
          }
        }
        await context.sync();
        for (const item of textRanges) {
          if (item.range) item.range.text = convertText(item.range.text || "", getMode());
        }
        await context.sync();
      });
      setStatus("PowerPoint: taqdimotdagi matnli shakllar o‘zgartirildi. Natijani tekshirib, saqlang.");
      return;
    }
    throw new Error("Butun hujjat uchun bu Office ilovasi qo‘llab-quvvatlanmaydi.");
  }

  async function guarded(action) {
    try { await action(); }
    catch (error) {
      console.error(error);
      const message = error && error.message ? error.message : String(error);
      setStatus(message, true);
    }
  }

  document.addEventListener("DOMContentLoaded", () => {
    $("sourceText").addEventListener("input", refreshCount);
    $("readSelection").addEventListener("click", () => guarded(readSelection));
    $("convertPreview").addEventListener("click", makePreview);
    $("copyResult").addEventListener("click", () => guarded(async () => {
      const text = $("resultText").value;
      if (!text) throw new Error("Avval natijani yarating.");
      await navigator.clipboard.writeText(text);
      setStatus("Natija nusxalandi.");
    }));
    $("applySelection").addEventListener("click", () => guarded(applySelection));
    $("convertWhole").addEventListener("click", () => guarded(convertWholeHost));
    refreshCount();
  });

  if (typeof Office !== "undefined" && Office.onReady) {
    Office.onReady((info) => {
      officeReady = true;
      currentHost = info.host || null;
      $("connectionBadge").textContent = currentHost ? currentHost : "Office ulandi";
      setStatus(currentHost ? `${currentHost} muhiti tayyor. Matn Office hujjati ichida qayta ishlanadi; serverga yuborilmaydi.` : "Office muhiti aniqlanmadi. Brauzerda matn konvertori sifatida ishlatish mumkin.");
    });
  } else {
    document.addEventListener("DOMContentLoaded", () => {
      $("connectionBadge").textContent = "Brauzer rejimi";
      setStatus("Brauzer sinov rejimi: matnni kiriting va konvertatsiya qiling. Office hujjatiga joylash uchun qo‘shimchani Office ichida oching.");
    });
  }
})();
