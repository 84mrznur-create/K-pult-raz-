function doGet(e) {
  return getAppDataJson();
}
function getAppDataJson() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Beállítások");
  const data = sheet.getDataRange().getValues();
  const categories = [];
  for (let i = 1; i <= 12; i++) {
    if (data[i] && data[i][0]) {
      categories.push({
        manufacturer: String(data[i][0]).trim(),
        category: String(data[i][1]).trim(),
        price12: Number(data[i][2]) || 0,
        price20: Number(data[i][3]) || 0,
        price30: Number(data[i][4]) || 0
      });
    }
  }
  if (!data[9] || String(data[9][7]).trim() === "") sheet.getRange("H10:I10").setValues([["Eladási felár (%)", 36]]);
  if (!data[10] || String(data[10][7]).trim() === "") sheet.getRange("H11:I11").setValues([["Admin jelszó", "admin2026"]]);
  if (!data[11] || String(data[11][7]).trim() === "") sheet.getRange("H12:I12").setValues([["Hátsó polír (€/m²)", 0]]);
  const freshData = sheet.getDataRange().getValues();
  const fees = {
    edgePrice: Number(freshData[1][8]) || 0,
    cutoutSmall: Number(freshData[2][8]) || 0,
    cutoutLarge: Number(freshData[3][8]) || 0,
    holeSmall: Number(freshData[4][8]) || 0,
    holeLarge: Number(freshData[5][8]) || 0,
    packSmall: Number(freshData[6][8]) || 0,
    packLarge: Number(freshData[7][8]) || 0,
    density: Number(freshData[8][8]) || 2.5,
    markupPercent: Number(freshData[9][8]) || 0,
    adminPassword: String(freshData[10][8] || "admin2026").trim(),
    backPolishPrice: Number(freshData[11][8]) || 0
  };
  const stoneTypes = [];
  const stonesSheet = ss.getSheetByName("Kövek");
  if (stonesSheet && stonesSheet.getLastRow() > 1) {
    const sData = stonesSheet.getDataRange().getValues();
    for (let i = 1; i < sData.length; i++) {
      if (sData[i][0] && sData[i][2]) {
        stoneTypes.push({
          rowIndex: i + 1,
          manufacturer: String(sData[i][0]).trim(),
          category: String(sData[i][1]).trim(),
          name: String(sData[i][2]).trim(),
          imageUrl: sData[i][3] ? String(sData[i][3]).trim() : ""
        });
      }
    }
  }
  const extraFees = [];
  const efSheet = ss.getSheetByName("Megmunkálások");
  if (efSheet && efSheet.getLastRow() > 1) {
    const efData = efSheet.getDataRange().getValues();
    for (let i = 1; i < efData.length; i++) {
      if (efData[i][0]) {
        extraFees.push({
          rowIndex: i + 1,
          name: String(efData[i][0]).trim(),
          unit: String(efData[i][1] || "db").trim(),
          price: Number(efData[i][2]) || 0,
          imageUrl: efData[i][3] ? String(efData[i][3]).trim() : ""
        });
      }
    }
  }
  const savedQuotes = {};
  const qSheet = ss.getSheetByName("Kalkulációk");
  if (qSheet && qSheet.getLastRow() > 1) {
    const qData = qSheet.getDataRange().getValues();
    for (let i = 1; i < qData.length; i++) {
      const jobNum = String(qData[i][1] || "").trim();
      const rawJson = qData[i][17];
      if (jobNum && rawJson) {
        try {
          const parsed = JSON.parse(rawJson);
          if (!savedQuotes[jobNum]) savedQuotes[jobNum] = [];
          savedQuotes[jobNum].push(parsed);
        } catch (err) {}
      }
    }
  }
  return ContentService.createTextOutput(JSON.stringify({
    categories: categories, stoneTypes: stoneTypes, fees: fees, extraFees: extraFees, savedQuotes: savedQuotes
  })).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const checkAuth = () => {
      const sheet = ss.getSheetByName("Beállítások");
      const currentPass = String(sheet.getRange("I11").getValue() || "admin2026").trim();
      return payload.password === currentPass;
    };
    const jsonResp = obj => ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);

    if (payload.action === "saveSettings") {
      if (!checkAuth()) return jsonResp({ status: "error", message: "Hibás admin jelszó!" });
      const sheet = ss.getSheetByName("Beállítások");
      const currentPass = String(sheet.getRange("I11").getValue() || "admin2026").trim();
      if (payload.categories && payload.categories.length) {
        const catRows = payload.categories.map(c => [c.manufacturer, c.category, Number(c.price12) || 0, Number(c.price20) || 0, Number(c.price30) || 0]);
        sheet.getRange(2, 1, catRows.length, 5).setValues(catRows);
      }
      const f = payload.fees;
      const newPass = (f.newPassword && String(f.newPassword).trim()) ? String(f.newPassword).trim() : currentPass;
      sheet.getRange("I2:I12").setValues([
        [Number(f.edgePrice) || 0], [Number(f.cutoutSmall) || 0], [Number(f.cutoutLarge) || 0],
        [Number(f.holeSmall) || 0], [Number(f.holeLarge) || 0], [Number(f.packSmall) || 0],
        [Number(f.packLarge) || 0], [Number(f.density) || 2.5], [Number(f.markupPercent) || 0],
        [newPass], [Number(f.backPolishPrice) || 0]
      ]);
      return jsonResp({ status: "success", message: "Adattörzs és árak sikeresen frissítve!" });
    }
    if (payload.action === "addExtraFee") {
      if (!checkAuth()) return jsonResp({ status: "error", message: "Hibás admin jelszó!" });
      let efSheet = ss.getSheetByName("Megmunkálások");
      if (!efSheet) { efSheet = ss.insertSheet("Megmunkálások"); efSheet.appendRow(["Megnevezés", "Egység", "Egységár (€)", "Kép"]); }
      efSheet.appendRow([String(payload.name || "").trim(), String(payload.unit || "db").trim(), Number(payload.price) || 0, payload.fileData || ""]);
      return jsonResp({ status: "success", message: "Új megmunkálás rögzítve!" });
    }
    if (payload.action === "updateExtraFee") {
      if (!checkAuth()) return jsonResp({ status: "error", message: "Hibás admin jelszó!" });
      const efSheet = ss.getSheetByName("Megmunkálások");
      const rIdx = Number(payload.rowIndex);
      if (!efSheet || rIdx < 2 || rIdx > efSheet.getLastRow()) return jsonResp({ status: "error", message: "A tétel nem található!" });
      efSheet.getRange(rIdx, 1, 1, 3).setValues([[String(payload.name || "").trim(), String(payload.unit || "db").trim(), Number(payload.price) || 0]]);
      if (payload.fileData) efSheet.getRange(rIdx, 4).setValue(payload.fileData);
      return jsonResp({ status: "success", message: "Megmunkálás frissítve!" });
    }
    if (payload.action === "deleteExtraFee") {
      if (!checkAuth()) return jsonResp({ status: "error", message: "Hibás admin jelszó!" });
      const efSheet = ss.getSheetByName("Megmunkálások");
      const rIdx = Number(payload.rowIndex);
      if (!efSheet || rIdx < 2 || rIdx > efSheet.getLastRow()) return jsonResp({ status: "error", message: "A tétel nem található!" });
      efSheet.deleteRow(rIdx);
      return jsonResp({ status: "success", message: "Megmunkálás törölve!" });
    }
    if (payload.action === "updateStone") {
      if (!checkAuth()) return jsonResp({ status: "error", message: "Hibás admin jelszó!" });
      const stonesSheet = ss.getSheetByName("Kövek");
      const rIdx = Number(payload.rowIndex);
      if (!stonesSheet || rIdx < 2 || rIdx > stonesSheet.getLastRow()) return jsonResp({ status: "error", message: "A kő sor nem található!" });
      stonesSheet.getRange(rIdx, 1, 1, 3).setValues([[payload.manufacturer, payload.category, payload.stoneName]]);
      if (payload.fileData) stonesSheet.getRange(rIdx, 4).setValue(payload.fileData);
      return jsonResp({ status: "success", message: "Kő adatai sikeresen frissítve!" });
    }
    if (payload.action === "deleteStone") {
      if (!checkAuth()) return jsonResp({ status: "error", message: "Hibás admin jelszó!" });
      const stonesSheet = ss.getSheetByName("Kövek");
      const rIdx = Number(payload.rowIndex);
      if (!stonesSheet || rIdx < 2 || rIdx > stonesSheet.getLastRow()) return jsonResp({ status: "error", message: "A kő sor nem található!" });
      stonesSheet.deleteRow(rIdx);
      return jsonResp({ status: "success", message: "Kő törölve az adattörzsből!" });
    }
    if (payload.action === "uploadImage") {
      let stonesSheet = ss.getSheetByName("Kövek");
      if (!stonesSheet) { stonesSheet = ss.insertSheet("Kövek"); stonesSheet.appendRow(["Gyártó", "Kategória", "Kő típus", "Kép"]); }
      stonesSheet.appendRow([payload.manufacturer, payload.category, payload.stoneName, payload.fileData || ""]);
      return jsonResp({ status: "success", message: "Kő és kép sikeresen mentve!" });
    }
    if (payload.action === "bulkImportStones") {
      if (!checkAuth()) return jsonResp({ status: "error", message: "Hibás admin jelszó!" });
      let stonesSheet = ss.getSheetByName("Kövek");
      if (!stonesSheet) { stonesSheet = ss.insertSheet("Kövek"); stonesSheet.appendRow(["Gyártó", "Kategória", "Kő típus", "Kép"]); }
      const sData = stonesSheet.getDataRange().getValues();
      let added = 0, updated = 0;
      (payload.rows || []).forEach(r => {
        const mfg = String(r.manufacturer || "").trim(), cat = String(r.category || "").trim(), name = String(r.stoneName || "").trim();
        if (!mfg || !cat || !name) return;
        let foundRow = -1;
        for (let i = 1; i < sData.length; i++) {
          if (String(sData[i][0]).trim().toLowerCase() === mfg.toLowerCase() && String(sData[i][2]).trim().toLowerCase() === name.toLowerCase()) { foundRow = i + 1; break; }
        }
        if (foundRow > -1) { stonesSheet.getRange(foundRow, 1, 1, 3).setValues([[mfg, cat, name]]); updated++; }
        else { stonesSheet.appendRow([mfg, cat, name, ""]); sData.push([mfg, cat, name, ""]); added++; }
      });
      return jsonResp({ status: "success", message: "Import kész! Új: " + added + " db, frissítve: " + updated + " db." });
    }
    if (payload.action === "bulkUploadImageByName") {
      if (!checkAuth()) return jsonResp({ status: "error", message: "Hibás admin jelszó!" });
      const stonesSheet = ss.getSheetByName("Kövek");
      if (!stonesSheet || stonesSheet.getLastRow() < 2) return jsonResp({ status: "error", message: "Nincsenek rögzített kövek a táblázatban!" });
      const sData = stonesSheet.getDataRange().getValues();
      const norm = s => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]/g, "");
      const target = norm(payload.stoneName);
      let matched = 0;
      for (let i = 1; i < sData.length; i++) {
        const cellNorm = norm(sData[i][2]);
        if (cellNorm && (cellNorm === target || cellNorm.includes(target) || target.includes(cellNorm))) {
          stonesSheet.getRange(i + 1, 4).setValue(payload.fileData);
          matched++;
        }
      }
      if (!matched) return jsonResp({ status: "not_found", message: "Nincs ilyen nevű kő: " + payload.stoneName });
      return jsonResp({ status: "success", message: "Párosítva (" + matched + " db)" });
    }

    let qSheet = ss.getSheetByName("Kalkulációk");
    if (!qSheet) {
      qSheet = ss.insertSheet("Kalkulációk");
      qSheet.appendRow(["Dátum", "Munkaszám", "Megrendelő", "Alkód", "Gyártó", "Kategória", "Kő típus", "Vastagság (mm)", "Hossz (mm)", "Szélesség (mm)", "Terület (m²)", "Súly (kg)", "Élmegmunkálás (fm)", "Kivágás (db)", "Furat (db)", "Csomagolás", "Tétel ár (€)", "Műszaki_JSON"]);
      qSheet.hideColumns(18);
    }
    const jobNums = [...new Set(payload.items.map(it => String(it.jobNumber).trim()))];
    if (qSheet.getLastRow() > 1) {
      const existing = qSheet.getDataRange().getValues();
      for (let r = existing.length - 1; r >= 1; r--) {
        if (jobNums.includes(String(existing[r][1]).trim())) qSheet.deleteRow(r + 1);
      }
    }
    const now = new Date();
    const typeLabels = { pult: "Pult", hatfal: "Hátfal", lefutó: "Lefutó", sziget: "Sziget" };
    payload.items.forEach(item => {
      const techCopy = Object.assign({}, item);
      const tLabel = typeLabels[item.itemType] || "Pult";
      const extraTxt = (item.extraItems && item.extraItems.length) ? " + " + item.extraItems.map(ex => ex.name + " (" + ex.qty + " " + ex.unit + ")").join(", ") : "";
      const stoneDesc = item.stoneType + " [" + tLabel + (item.backPolish ? " + Hátsó polír (" + (item.backPolishWidth || 0) + "mm)" : "") + extraTxt + "]";
      qSheet.appendRow([now, item.jobNumber, item.customerName || "", item.subCode, item.manufacturer, item.category, stoneDesc, item.thickness, item.length, item.width, item.area, item.weight, item.edgeLength, (item.cutoutSmall + item.cutoutLarge), (item.holeSmall + item.holeLarge), item.packagingText, item.totalPrice, JSON.stringify(techCopy)]);
    });
    qSheet.appendRow([now, payload.items[0].jobNumber, payload.items[0].customerName || "", "ÖSSZESEN", "", "", "", "", "", "", "", "", "", "", "", "Szállítás: " + payload.shippingCost + " €", payload.grandTotal, ""]);
    return jsonResp({ status: "success", message: "Ajánlat sikeresen mentve / frissítve!" });
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.toString() })).setMimeType(ContentService.MimeType.JSON);
  }
}
