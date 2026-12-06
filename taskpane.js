/* ÖZBEK Office Add-in 2.0.0. All conversion runs client-side; document content is never uploaded. */
(() => {
  "use strict";

  const $ = (id) => document.getElementById(id);
  let currentHost = null;
  let officeReady = false;
  let lastUndo = null; // One-level, in-memory undo for the current task-pane session.

  const cyrillicMap = {
    "А":"A","Б":"B","В":"V","Г":"G","Д":"D","Е":"E","Ё":"Yo","Ж":"J","З":"Z","И":"I","Й":"Y","К":"K","Л":"L","М":"M","Н":"N","О":"O","П":"P","Р":"R","С":"S","Т":"T","У":"U","Ф":"F","Х":"X","Ц":"Ts","Ч":"Ç","Ш":"Ş","Щ":"Şç","Ъ":"ʼ","Ы":"I","Ь":"","Э":"E","Ю":"Yu","Я":"Ya","Ў":"Ö","Ғ":"Ğ","Қ":"Q","Ҳ":"H",
    "а":"a","б":"b","в":"v","г":"g","д":"d","е":"e","ё":"yo","ж":"j","з":"z","и":"i","й":"y","к":"k","л":"l","м":"m","н":"n","о":"o","п":"p","р":"r","с":"s","т":"t","у":"u","ф":"f","х":"x","ц":"ts","ч":"ç","ш":"ş","щ":"şç","ъ":"ʼ","ы":"i","ь":"","э":"e","ю":"yu","я":"ya","ў":"ö","ғ":"ğ","қ":"q","ҳ":"h"
  };
  const cyrillicRegex = /[А-Яа-яЁёЎўҒғҚқҲҳ]/;
  const apostropheClass = "['’‘ʻʼ`´]";

  function mapCyrillicChar(ch, nextChar) {
    const mapped = cyrillicMap[ch];
    if (mapped === undefined) return ch;
    if (!mapped || ch === ch.toLowerCase()) return mapped;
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
    out = out.replace(new RegExp("([oO])" + apostropheClass, "g"), (m, c) => c === "O" ? "Ö" : "ö");
    out = out.replace(new RegExp("([gG])" + apostropheClass, "g"), (m, c) => c === "G" ? "Ğ" : "ğ");
    out = out.replace(/sh/gi, (m) => m === "SH" ? "Ş" : (m[0] === "S" ? "Ş" : "ş"));
    out = out.replace(/ch/gi, (m) => m === "CH" ? "Ç" : (m[0] === "C" ? "Ç" : "ç"));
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

  function setUndoRecord(record) {
    lastUndo = record || null;
    const button = $("undoLast");
    if (button) {
      button.disabled = !lastUndo;
      button.textContent = lastUndo ? "Oxirgi amalni bekor qilish" : "Bekor qilish (amal yo‘q)";
    }
  }

  function getMode() { return $("sourceMode").value; }
  function refreshCount() {
    $("charCount").textContent = `${$("sourceText").value.length.toLocaleString("uz-UZ")} belgi`;
  }

  function makePreview() {
    const source = $("sourceText").value;
    const result = convertText(source, getMode());
    $("resultText").value = result;
    setStatus(source ? "Konvertatsiya tayyor. Natijani tekshirib, hujjatga qo‘llashingiz mumkin." : "Avval matn kiriting yoki Office hujjatidan tanlangan matnni oling.");
    return result;
  }

  function cloneMatrix(matrix) {
    return matrix.map(row => row.map(value => value));
  }

  function matricesEqual(left, right) {
    return JSON.stringify(left) === JSON.stringify(right);
  }

  function convertFormulaMatrix(formulas, mode) {
    return formulas.map(row => row.map(value => {
      if (typeof value !== "string" || value.startsWith("=")) return value;
      return convertText(value, mode);
    }));
  }

  function addressOnSheet(address) {
    const bang = address.lastIndexOf("!");
    return (bang >= 0 ? address.slice(bang + 1) : address).replace(/\$/g, "");
  }

  async function loadWordParagraphs(context) {
    // Range.paragraphs includes table paragraphs on WordApi 1.3+.
    const paragraphs = context.document.body.getRange().paragraphs;
    paragraphs.load("items");
    await context.sync();
    paragraphs.items.forEach(paragraph => paragraph.load(["text", "uniqueLocalId"]));
    await context.sync();
    return paragraphs.items.map((paragraph, index) => ({
      index,
      id: paragraph.uniqueLocalId || null,
      text: paragraph.text || "",
      proxy: paragraph
    }));
  }

  function wordChanges(before, after) {
    if (before.length !== after.length) {
      return { structureChanged: true, items: [] };
    }
    const items = [];
    for (let i = 0; i < before.length; i++) {
      if (before[i].text !== after[i].text) {
        items.push({ index: i, id: before[i].id, before: before[i].text, after: after[i].text });
      }
    }
    return { structureChanged: false, items };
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

    if (!text) {
      setStatus("Matn topilmadi. Word/PowerPoint'da matnni belgilang yoki Excel'da kataklarni tanlang.", true);
      return;
    }
    $("sourceText").value = text;
    refreshCount();
    makePreview();
    setStatus("Tanlangan matn olindi. Natijani tekshirib, hujjatga qo‘llashingiz mumkin.");
  }

  async function applyWordSelection(converted) {
    await Word.run(async (context) => {
      const before = await loadWordParagraphs(context);
      const range = context.document.getSelection();
      range.insertText(converted, Word.InsertLocation.replace);
      await context.sync();
      const after = await loadWordParagraphs(context);
      const diff = wordChanges(before, after);
      if (diff.structureChanged) {
        setUndoRecord(null);
        setStatus("Word: tanlangan matn almashtirildi. Paragraflar soni o‘zgargani uchun ÖZBEK ichidagi bekor qilish cheklangan; Ctrl+Z dan foydalanishingiz mumkin.");
      } else if (diff.items.length) {
        setUndoRecord({ host: "Word", items: diff.items });
        setStatus("Word: tanlangan matn almashtirildi. Oxirgi amalni shu paneldan bekor qilishingiz mumkin.");
      } else {
        setUndoRecord(null);
        setStatus("Word: matn o‘zgarmadi.");
      }
    });
  }

  async function applyExcelSelection() {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = context.workbook.getSelectedRange();
      sheet.load("name");
      range.load(["formulas", "address"]);
      await context.sync();
      const before = cloneMatrix(range.formulas);
      const after = convertFormulaMatrix(before, getMode());
      if (matricesEqual(before, after)) {
        setUndoRecord(null);
        setStatus("Excel: tanlangan diapazonda o‘zgartiriladigan matn topilmadi.");
        return;
      }
      range.formulas = after;
      await context.sync();
      setUndoRecord({ host: "Excel", items: [{ sheetName: sheet.name, address: addressOnSheet(range.address), before, after }] });
      setStatus("Excel: tanlangan kataklardagi matnlar o‘zgartirildi. Formulalar va formatlash saqlandi.");
    });
  }

  async function applyPowerPointSelection(converted) {
    await PowerPoint.run(async (context) => {
      const selectedRange = context.presentation.getSelectedTextRange();
      selectedRange.load("text");
      const parentShape = selectedRange.getParentTextFrame().getParentShape();
      parentShape.load("id");
      const parentSlide = parentShape.getParentSlide();
      parentSlide.load("id");
      const fullRange = parentShape.getTextFrameOrNullObject().textRange;
      fullRange.load("text");
      await context.sync();

      const before = fullRange.text || "";
      selectedRange.text = converted;
      await context.sync();
      fullRange.load("text");
      await context.sync();
      const after = fullRange.text || "";

      if (before !== after) {
        setUndoRecord({ host: "PowerPoint", items: [{ kind: "shape", slideId: parentSlide.id, shapeId: parentShape.id, before, after }] });
        setStatus("PowerPoint: tanlangan matn almashtirildi. Oxirgi amalni bekor qilish mumkin.");
      } else {
        setUndoRecord(null);
        setStatus("PowerPoint: matn o‘zgarmadi.");
      }
    });
  }

  async function applySelection() {
    const converted = $("resultText").value || makePreview();
    if (!converted && !$("sourceText").value) throw new Error("Qo‘llash uchun matn yo‘q.");

    if (currentHost === "Word") {
      await applyWordSelection(converted);
    } else if (currentHost === "Excel") {
      await applyExcelSelection();
    } else if (currentHost === "PowerPoint") {
      await applyPowerPointSelection(converted);
    } else {
      throw new Error("Bu Office ilovasi hozircha qo‘llab-quvvatlanmaydi.");
    }
  }

  async function convertWholeWord() {
    await Word.run(async (context) => {
      const before = await loadWordParagraphs(context);
      let convertedCount = 0;
      let skippedEmpty = 0;
      for (const item of before) {
        if (!item.text.trim()) {
          skippedEmpty++;
          continue;
        }
        const converted = convertText(item.text, getMode());
        if (converted !== item.text) {
          item.proxy.insertText(converted, Word.InsertLocation.replace);
          convertedCount++;
        }
      }
      await context.sync();
      const after = await loadWordParagraphs(context);
      const diff = wordChanges(before, after);
      if (diff.structureChanged) {
        setUndoRecord(null);
        setStatus(`Word: ${convertedCount} paragraf qayta ishlanishga yuborildi, lekin paragraf tuzilishi o‘zgardi. Ctrl+Z orqali bekor qilish mumkin.`, true);
      } else if (diff.items.length) {
        setUndoRecord({ host: "Word", items: diff.items });
        setStatus(`Word: butun asosiy hujjat va undagi jadvallardagi ${diff.items.length} ta paragraf o‘zgartirildi. Sarlavha/kolontitullar kiritilmagan. Bekor qilish tayyor.`);
      } else {
        setUndoRecord(null);
        setStatus("Word: konvertatsiya qilinadigan matn topilmadi.");
      }
      if (skippedEmpty) console.info(`Skipped empty Word paragraphs: ${skippedEmpty}`);
    });
  }

  async function convertWholeExcelWorkbook() {
    await Excel.run(async (context) => {
      const worksheets = context.workbook.worksheets;
      worksheets.load("items/name");
      await context.sync();

      const ranges = worksheets.items.map(sheet => ({
        sheet,
        range: sheet.getUsedRangeOrNullObject(true)
      }));
      await context.sync();

      ranges.forEach(item => {
        if (!item.range.isNullObject) item.range.load(["address", "formulas", "cellCount"]);
      });
      await context.sync();

      const undoItems = [];
      let changedSheets = 0;
      let changedCells = 0;
      let skippedLargeSheets = 0;
      for (const item of ranges) {
        if (item.range.isNullObject) continue;
        if (item.range.cellCount > 250000) {
          skippedLargeSheets++;
          continue;
        }
        const before = cloneMatrix(item.range.formulas);
        const after = convertFormulaMatrix(before, getMode());
        if (matricesEqual(before, after)) continue;
        item.range.formulas = after;
        undoItems.push({
          sheetName: item.sheet.name,
          address: addressOnSheet(item.range.address),
          before,
          after
        });
        changedSheets++;
        for (let r = 0; r < before.length; r++) {
          for (let c = 0; c < before[r].length; c++) {
            if (before[r][c] !== after[r][c]) changedCells++;
          }
        }
      }
      if (undoItems.length) await context.sync();
      setUndoRecord(undoItems.length ? { host: "Excel", items: undoItems } : null);
      const skipNote = skippedLargeSheets ? ` ${skippedLargeSheets} ta katta varaq (250 000 katakdan ko‘p) xavfsizlik uchun o‘tkazib yuborildi.` : "";
      setStatus(changedSheets
        ? `Excel: ${changedSheets} ta varaqdagi ${changedCells.toLocaleString("uz-UZ")} ta katak o‘zgartirildi. Formulalar, sonlar va formatlash saqlandi.${skipNote} Bekor qilish tayyor.`
        : `Excel: o‘zgartiriladigan matn topilmadi.${skipNote}`);
    });
  }

  async function collectPowerPointContent(context) {
    const slides = context.presentation.slides;
    slides.load("items");
    await context.sync();

    const shapeEntries = [];
    for (const slide of slides.items) {
      slide.load("id");
      slide.shapes.load("items");
      shapeEntries.push({ slide, shapes: slide.shapes });
    }
    await context.sync();
    for (const entry of shapeEntries) {
      entry.shapes.items.forEach(shape => shape.load(["id", "type"]));
    }
    await context.sync();

    const textEntries = [];
    const tableEntries = [];
    for (const entry of shapeEntries) {
      for (const shape of entry.shapes.items) {
        if (shape.type === PowerPoint.ShapeType.table) {
          const table = shape.getTable();
          table.load(["rowCount", "columnCount"]);
          tableEntries.push({ slideId: entry.slide.id, shapeId: shape.id, table });
        } else {
          const frame = shape.getTextFrameOrNullObject();
          frame.load("hasText");
          textEntries.push({ slideId: entry.slide.id, shapeId: shape.id, frame });
        }
      }
    }
    await context.sync();

    for (const entry of textEntries) {
      if (!entry.frame.isNullObject && entry.frame.hasText) {
        entry.textRange = entry.frame.textRange;
        entry.textRange.load("text");
      }
    }
    for (const entry of tableEntries) {
      entry.cells = [];
      for (let row = 0; row < entry.table.rowCount; row++) {
        for (let column = 0; column < entry.table.columnCount; column++) {
          entry.cells.push({ row, column, cell: entry.table.getCellOrNullObject(row, column) });
        }
      }
    }
    await context.sync();

    for (const entry of tableEntries) {
      for (const cellEntry of entry.cells) {
        if (!cellEntry.cell.isNullObject) cellEntry.cell.load("text");
      }
    }
    await context.sync();
    return { textEntries, tableEntries };
  }

  async function convertWholePowerPoint() {
    await PowerPoint.run(async (context) => {
      const collected = await collectPowerPointContent(context);
      const undoItems = [];
      let shapeCount = 0;
      let tableCellCount = 0;

      for (const entry of collected.textEntries) {
        if (!entry.textRange) continue;
        const before = entry.textRange.text || "";
        if (!before) continue;
        const after = convertText(before, getMode());
        if (before !== after) {
          entry.textRange.text = after;
          undoItems.push({ kind: "shape", slideId: entry.slideId, shapeId: entry.shapeId, before, after });
          shapeCount++;
        }
      }

      for (const entry of collected.tableEntries) {
        for (const cellEntry of entry.cells) {
          if (cellEntry.cell.isNullObject) continue; // Merged non-anchor cells are skipped.
          const before = cellEntry.cell.text || "";
          if (!before) continue;
          const after = convertText(before, getMode());
          if (before !== after) {
            cellEntry.cell.text = after;
            undoItems.push({ kind: "cell", slideId: entry.slideId, shapeId: entry.shapeId, row: cellEntry.row, column: cellEntry.column, before, after });
            tableCellCount++;
          }
        }
      }

      if (undoItems.length) await context.sync();
      setUndoRecord(undoItems.length ? { host: "PowerPoint", items: undoItems } : null);
      setStatus(undoItems.length
        ? `PowerPoint: barcha slaydlardagi ${shapeCount} ta matn shakli va ${tableCellCount} ta jadval katagi o‘zgartirildi. Bekor qilish tayyor.`
        : "PowerPoint: o‘zgartiriladigan matn topilmadi.");
    });
  }

  async function convertWholeHost() {
    if (!officeReady || !currentHost) throw new Error("Office muhiti aniqlanmadi.");
    let warning = "";
    if (currentHost === "Word") {
      warning = "Butun Word hujjatining asosiy matni va jadvallardagi paragraflar konvertatsiya qilinadi. Sarlavha/kolontitullar o‘tkazib yuboriladi. Aralash shriftli paragrafda belgi darajasidagi format soddalashishi mumkin. Davom etasizmi?";
    } else if (currentHost === "Excel") {
      warning = "Faol kitobdagi barcha varaqlarning ishlatilgan diapazonlari tekshiriladi. Matnli qiymatlar o‘zgaradi; formulalar, sonlar va formatlash saqlanadi. 250 000 katakdan katta varaq xavfsizlik uchun o‘tkazib yuboriladi. Davom etasizmi?";
    } else if (currentHost === "PowerPoint") {
      warning = "Barcha slaydlardagi matnli shakllar va jadval kataklari konvertatsiya qilinadi. Shakl ichidagi aralash shriftlar soddalashishi mumkin. Davom etasizmi?";
    } else {
      throw new Error("Butun hujjat uchun bu Office ilovasi qo‘llab-quvvatlanmaydi.");
    }
    if (!window.confirm(warning)) return;

    if (currentHost === "Word") await convertWholeWord();
    else if (currentHost === "Excel") await convertWholeExcelWorkbook();
    else if (currentHost === "PowerPoint") await convertWholePowerPoint();
  }

  async function undoWord(record) {
    await Word.run(async (context) => {
      const current = await loadWordParagraphs(context);
      for (const item of record.items) {
        const paragraph = current[item.index];
        if (!paragraph || (item.id && paragraph.id && paragraph.id !== item.id) || paragraph.text !== item.after) {
          throw new Error("Word hujjatidagi o‘zgartirilgan paragraf keyin tahrirlangan yoki ko‘chirilgan. Xavfsizlik uchun ÖZBEK bekor qilishni bajarmadi. Word'ning Ctrl+Z buyrug‘idan foydalaning.");
        }
      }
      for (const item of record.items) current[item.index].proxy.insertText(item.before, Word.InsertLocation.replace);
      await context.sync();
    });
  }

  async function undoExcel(record) {
    await Excel.run(async (context) => {
      const pending = record.items.map(item => {
        const sheet = context.workbook.worksheets.getItem(item.sheetName);
        const range = sheet.getRange(item.address);
        range.load("formulas");
        return { item, range };
      });
      await context.sync();
      for (const entry of pending) {
        if (!matricesEqual(entry.range.formulas, entry.item.after)) {
          throw new Error(`Excel: '${entry.item.sheetName}' varag‘idagi ${entry.item.address} diapazoni keyin o‘zgartirilgan. Xavfsizlik uchun bekor qilish to‘xtatildi.`);
        }
      }
      for (const entry of pending) entry.range.formulas = entry.item.before;
      await context.sync();
    });
  }

  async function undoPowerPoint(record) {
    await PowerPoint.run(async (context) => {
      const pending = [];
      for (const item of record.items) {
        const slide = context.presentation.slides.getItem(item.slideId);
        const shape = slide.shapes.getItem(item.shapeId);
        if (item.kind === "cell") {
          const cell = shape.getTable().getCellOrNullObject(item.row, item.column);
          pending.push({ item, cell });
        } else {
          const frame = shape.getTextFrameOrNullObject();
          frame.load("hasText");
          pending.push({ item, frame });
        }
      }
      await context.sync();
      for (const entry of pending) {
        if (entry.cell) {
          if (entry.cell.isNullObject) throw new Error("PowerPoint jadval katagi endi topilmadi. Bekor qilish to‘xtatildi.");
          entry.cell.load("text");
        } else if (!entry.frame.isNullObject && entry.frame.hasText) {
          entry.textRange = entry.frame.textRange;
          entry.textRange.load("text");
        } else {
          throw new Error("PowerPoint matn shakli topilmadi. Bekor qilish to‘xtatildi.");
        }
      }
      await context.sync();
      for (const entry of pending) {
        const current = entry.cell ? (entry.cell.text || "") : (entry.textRange.text || "");
        if (current !== entry.item.after) {
          throw new Error("PowerPoint'dagi matn konvertatsiyadan keyin qo‘lda o‘zgartirilgan. Xavfsizlik uchun bekor qilish to‘xtatildi.");
        }
      }
      for (const entry of pending) {
        if (entry.cell) entry.cell.text = entry.item.before;
        else entry.textRange.text = entry.item.before;
      }
      await context.sync();
    });
  }

  async function undoLastAction() {
    if (!lastUndo) throw new Error("Bekor qilinadigan amal yo‘q.");
    const record = lastUndo;
    if (record.host === "Word") await undoWord(record);
    else if (record.host === "Excel") await undoExcel(record);
    else if (record.host === "PowerPoint") await undoPowerPoint(record);
    else throw new Error("Ushbu amal uchun bekor qilish qo‘llab-quvvatlanmaydi.");
    setUndoRecord(null);
    setStatus(`${record.host}: oxirgi ÖZBEK konvertatsiyasi bekor qilindi. Matn tiklandi.`);
  }

  async function guarded(action) {
    try {
      await action();
    } catch (error) {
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
    $("undoLast").addEventListener("click", () => guarded(undoLastAction));
    refreshCount();
    setUndoRecord(null);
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
