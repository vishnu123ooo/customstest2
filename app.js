"use strict";

// ============================================
// CUSTOMS CLEARANCE AUTO DESCRIPTION GENERATOR
// ============================================

const $ = id => document.getElementById(id);

const DB_KEY = "customs_manufacturer_database";
const PDF_VERSION = "3.11.174";
const PACKING_TEXT = "All the materials are packed in a carton box with bubbled wrap cover";
const REFERENCE_FILE = "./reference.xlsx";
const DEFAULT_MANUFACTURE_DETAILS = "DMart - Hyderguda, Sudheer Tapani Towers, Hyderguda-Basheerbagh Rd, Old MLA Quarters, King Koti, Himayatnagar, Hyderguda, Hyderabad, Telangana 500029";
const REFERENCE_DB_NAME = "customs_reference_database";
const REFERENCE_STORE_NAME = "products";

let referenceRecords = [];
let invoiceItems = [];
let manufacturers = [];
let customsRows = [];

const PDF_WORKER =
  "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/" +
  PDF_VERSION + "/pdf.worker.min.js";

// ============================================
// INITIALIZATION
// ============================================

function initialize() {
  const required = [
    "invoiceFile",
    "extractBtn",
    "fileStatus"
  ];

  const missing = required.filter(id => !$(id));

  if (missing.length) {
    console.error("Missing HTML elements:", missing);
    setStatus("Missing HTML elements: " + missing.join(", "));
    return;
  }

  $("extractBtn").addEventListener("click", extractInvoice);

  $("invoiceFile").addEventListener("change", function () {
    const file = this.files[0];
    setStatus(file ? "Selected: " + file.name : "Please select an invoice PDF.");
  });

  if ($("addItemBtn")) {
    $("addItemBtn").addEventListener("click", () => addInvoiceItem());
  }

  if ($("saveMfgBtn")) {
    $("saveMfgBtn").addEventListener("click", saveManufacturer);
  }

  if ($("generateBtn")) {
    $("generateBtn").addEventListener("click", generateDescriptions);
  }

  if ($("downloadExcelBtn")) {
    $("downloadExcelBtn").addEventListener("click", downloadExcel);
  }

  if ($("exportDbBtn")) {
    $("exportDbBtn").addEventListener("click", exportDatabase);
  }

  if ($("importDbFile")) {
    $("importDbFile").addEventListener("change", importDatabase);
  }

  loadManufacturers();
  addReferenceWorkbookImporter();
  loadSavedReferenceRecords().then(loadReferenceWorkbookAutomatically);

  console.log("Customs Clearance application initialized.");
}

function setStatus(message) {
  const status = $("fileStatus");
  if (status) status.textContent = message;
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", initialize);
} else {
  initialize();
}

// ============================================
// PDF EXTRACTION
// ============================================

async function extractInvoice() {
  const file = $("invoiceFile").files[0];

  if (!file) {
    setStatus("Please select a PDF invoice first.");
    return;
  }

  if (!file.name.toLowerCase().endsWith(".pdf")) {
    setStatus("Please select a PDF file.");
    return;
  }

  if (!window.pdfjsLib) {
    setStatus("PDF.js is not loaded. Check your internet connection.");
    return;
  }

  const button = $("extractBtn");
  button.disabled = true;
  button.textContent = "Reading PDF...";

  try {
    pdfjsLib.GlobalWorkerOptions.workerSrc = PDF_WORKER;

    setStatus("Opening invoice...");

    const buffer = await file.arrayBuffer();

    const pdf = await pdfjsLib.getDocument({
      data: new Uint8Array(buffer)
    }).promise;

    let allItems = [];

    for (let pageNo = 1; pageNo <= pdf.numPages; pageNo++) {
      setStatus("Reading page " + pageNo + " of " + pdf.numPages + "...");

      const page = await pdf.getPage(pageNo);
      const content = await page.getTextContent();

      content.items.forEach(item => {
        if (item.str && item.str.trim()) {
          allItems.push({
            text: item.str.trim(),
            x: item.transform[4],
            y: item.transform[5],
            page: pageNo
          });
        }
      });
    }

    if (!allItems.length) {
      throw new Error(
        "No selectable text found. This PDF may be scanned and require OCR."
      );
    }

    console.log("PDF text extracted:", allItems);

    const lines = reconstructLines(allItems);

    console.log("PDF reconstructed lines:", lines);

    // Prefer the actual invoice table columns.
    let results = extractRowsByInvoiceColumns(allItems);

    // Fallback extraction methods.
    if (!results.length) results = extractRowsByText(lines);
    if (!results.length) results = extractRowsByPosition(allItems);

    results = removeDuplicateItems(results);

    if (!results.length) {
      console.error("Full PDF text:", lines);

      throw new Error(
        "PDF opened, but invoice item rows were not recognized."
      );
    }

    invoiceItems = results;
    customsRows = [];

    renderInvoiceItems();

    // Generate customs descriptions immediately after successful extraction.
    generateDescriptions();

    setStatus(
      "Success! " + results.length + " invoice item(s) extracted."
    );

    console.log("Final invoice items:", results);

  } catch (error) {
    console.error("PDF extraction error:", error);
    setStatus("Extraction failed: " + error.message);

  } finally {
    button.disabled = false;
    button.textContent = "Extract Invoice Details";
  }
}

// ============================================
// RECONSTRUCT PDF TEXT INTO LINES
// ============================================

function reconstructLines(items) {
  const pages = [...new Set(items.map(item => item.page))];
  const output = [];

  pages.forEach(pageNo => {
    const pageItems = items
      .filter(item => item.page === pageNo)
      .sort((a, b) => {
        if (Math.abs(a.y - b.y) > 3) {
          return b.y - a.y;
        }
        return a.x - b.x;
      });

    const groups = [];

    pageItems.forEach(item => {
      let group = groups.find(g => Math.abs(g.y - item.y) <= 3);

      if (!group) {
        group = { y: item.y, items: [] };
        groups.push(group);
      }

      group.items.push(item);
    });

    groups.sort((a, b) => b.y - a.y);

    groups.forEach(group => {
      const line = group.items
        .sort((a, b) => a.x - b.x)
        .map(item => item.text)
        .join(" ")
        .replace(/\s+/g, " ")
        .trim();

      if (line) output.push(line);
    });
  });

  return output;
}

// ============================================
// TABLE COLUMN EXTRACTION
// DESCRIPTION + MANUFACTURER ADDRESS
// ============================================

function extractRowsByInvoiceColumns(items) {
  // This extractor follows the invoice's SR NO column, not the HS-code
  // position or a hard-coded y-range. It supports multi-line descriptions,
  // multi-line manufacturer addresses, and later pages of the same invoice.
  const results = [];
  const pages = [...new Set(items.map(item => item.page))];

  pages.forEach(pageNo => {
    const pageItems = items.filter(item => item.page === pageNo);
    const pageText = pageItems.map(item => item.text.toUpperCase()).join(" ");
    if (!pageText.includes("DESCRIPTION") || !pageText.includes("MANUFACTURER")) return;

    // SR NO is the left-most column (x approximately 20-45 in this invoice).
    const rowAnchors = pageItems
      .filter(item => {
        const text = String(item.text || "").trim();
        return item.x >= 15 && item.x < 45 && item.y > 35 && item.y < 450 && /^\d{1,2}$/.test(text);
      })
      .map(item => ({ ...item, serial: Number(item.text) }))
      .sort((a, b) => b.y - a.y);

    // Ignore repeated/header numbers and keep one anchor per serial number.
    const uniqueAnchors = [];
    const seenSerials = new Set();
    rowAnchors.forEach(anchor => {
      if (!seenSerials.has(anchor.serial)) {
        seenSerials.add(anchor.serial);
        uniqueAnchors.push(anchor);
      }
    });

    uniqueAnchors.forEach((anchor, index) => {
      const nextAnchor = uniqueAnchors[index + 1];
      const lowerBoundary = nextAnchor ? nextAnchor.y + 1.5 : anchor.y - 45;
      const rowItems = pageItems.filter(item =>
        item.y <= anchor.y + 3 && item.y > lowerBoundary
      );

      // The description column begins before x=95; include the leading
      // percentage/material wording (e.g. "100% MADE OF COTTON").
      const description = rowItems
        .filter(item => item.x >= 65 && item.x < 220)
        .sort((a, b) => b.y - a.y || a.x - b.x)
        .map(item => item.text)
        .join(" ")
        .replace(/\s+/g, " ")
        .trim();

      const manufacturerAddress = rowItems
        .filter(item => item.x >= 220 && item.x < 365)
        .sort((a, b) => b.y - a.y || a.x - b.x)
        .map(item => item.text)
        .join(" ")
        .replace(/\s+/g, " ")
        .trim();

      // Reject totals, declarations, headings, and any accidental text outside
      // a numbered product row.
      if (!description || /^(TOTAL|SUBTOTAL|AMOUNT IN WORDS|DECLARATION)/i.test(description)) return;
      if (/INR\s+.*\s+ONLY/i.test(description)) return;

      const sameLine = rowItems.filter(item => Math.abs(item.y - anchor.y) <= 3);
      const hsItem = sameLine.find(item => /^\d{8,10}$/.test(String(item.text).trim()));
      const qtyItem = sameLine
        .filter(item => item.x >= 450 && item.x < 490 && /^\d+(?:\.\d+)?$/.test(String(item.text).trim()))
        .sort((a, b) => a.x - b.x)[0];

      results.push({
        serial: anchor.serial,
        description: cleanDescription(description),
        manufacturerAddress: cleanManufacturerAddress(manufacturerAddress),
        qty: qtyItem ? qtyItem.text : "",
        unit: "PCS",
        hs: hsItem ? hsItem.text.trim() : "",
        country: "INDIA"
      });
    });
  });

  return results;
}

function cleanManufacturerAddress(value) {
  return String(value || "")
    .replace(/MANUFACTURER\s+NAME\s+AND\s+ADDRESS/ig, "")
    .replace(/\s+/g, " ")
    .trim();
}

// ============================================
// TEXT-BASED INVOICE EXTRACTION
// ============================================

function extractRowsByText(lines) {
  const results = [];

  const unitPattern =
    "PCS|PC|NOS|KG|SET|BOX|UNIT|PAIR|PR|DOZ";

  const countryPattern =
    "IN|IND|INDIA|US|USA|GB|UK";

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].replace(/\s+/g, " ").trim();

    const hsMatch = line.match(/\b\d{8,10}\b/);
    if (!hsMatch) continue;

    const prefix = line.substring(0, hsMatch.index).trim();

    const startMatch = prefix.match(
      new RegExp(
        "^\\d+\\s+\\d+\\s+(" + unitPattern + ")\\s+(.+)$",
        "i"
      )
    );

    if (!startMatch) continue;

    let description = startMatch[2];

    const countryMatch = line.match(
      new RegExp("\\b(" + countryPattern + ")\\b", "i")
    );

    if (countryMatch) {
      const countryPosition = description
        .toUpperCase()
        .indexOf(countryMatch[0].toUpperCase());

      if (countryPosition >= 0) {
        description = description.substring(0, countryPosition);
      }
    }

    description = cleanDescription(description);

    if (!description) continue;

    const tail = line.substring(hsMatch.index + hsMatch[0].length);
    const numbers = tail.match(/\d+(?:\.\d+)?/g) || [];

    let qty = numbers.length ? numbers[0] : "";

    const nextLine = lines[i + 1] || "";

    if (
      nextLine &&
      !/\b\d{8,10}\b/.test(nextLine) &&
      !/^\s*\d+\s+\d+\s+/i.test(nextLine) &&
      !/TOTAL|SUBTOTAL|INVOICE TOTAL/i.test(nextLine)
    ) {
      if (nextLine.length < 150) {
        description += " " + nextLine;
      }
    }

    results.push({
      description: cleanDescription(description),
      qty: qty,
      unit: startMatch[1].toUpperCase(),
      hs: hsMatch[0],
      country: countryMatch ? countryMatch[1].toUpperCase() : ""
    });
  }

  return results;
}

// ============================================
// POSITION-BASED FALLBACK
// ============================================

function extractRowsByPosition(items) {
  const results = [];

  const hsItems = items.filter(item =>
    /^\d{8,10}$/.test(item.text.replace(/\D/g, ""))
  );

  hsItems.forEach(hsItem => {
    const hs = hsItem.text.replace(/\D/g, "");

    const sameLine = items.filter(item =>
      item.page === hsItem.page &&
      Math.abs(item.y - hsItem.y) <= 3
    );

    const unitItem = sameLine.find(item =>
      /^(PCS|PC|NOS|KG|SET|BOX|UNIT|PAIR|PR|DOZ)$/i.test(item.text)
    );

    if (!unitItem) return;

    const countryItem = sameLine.find(item =>
      /^(IN|IND|INDIA|US|USA|GB|UK)$/i.test(item.text)
    );

    const qtyCandidates = sameLine
      .filter(item =>
        /^\d+(?:\.\d+)?$/.test(item.text.replace(/,/g, "")) &&
        item.x > unitItem.x
      )
      .sort((a, b) => a.x - b.x);

    const descriptionParts = sameLine
      .filter(item =>
        item.x > unitItem.x &&
        item.x < hsItem.x &&
        item !== countryItem
      )
      .sort((a, b) => a.x - b.x)
      .map(item => item.text);

    const description = cleanDescription(
      descriptionParts.join(" ")
    );

    if (!description) return;

    results.push({
      description: description,
      qty: qtyCandidates.length
        ? qtyCandidates[qtyCandidates.length - 1].text
        : "",
      unit: unitItem.text.toUpperCase(),
      hs: hs,
      country: countryItem ? countryItem.text.toUpperCase() : ""
    });
  });

  return results;
}

// ============================================
// CLEAN DESCRIPTION
// ============================================

function cleanDescription(value) {
  return String(value || "")
    .replace(/\s+/g, " ")
    .replace(/^DESCRIPTION\s+OF\s+GOODS\s*/i, "")
    .replace(/^ITEM\s+DESCRIPTION\s*/i, "")
    .trim();
}

// ============================================
// REMOVE DUPLICATES
// ============================================

function normalizeProductText(value) {
  return String(value || "")
    .toLowerCase()
    .replace(/^\d+(?:\.\d+)?\s*%\s*/, " ")
    .replace(/&/g, " and ")
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\b(the|and|of|for|with|in|to|a|an)\b/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function removeDuplicateItems(items) {
  const seen = new Set();

  return items.filter(item => {
    const key = normalizeProductText(item.description);

    if (!key || seen.has(key)) return false;

    seen.add(key);
    return true;
  });
}
// ============================================
// MANUAL INVOICE ITEMS
// ============================================

function addInvoiceItem(item = {}) {
  invoiceItems.push({
    description: item.description || "",
    manufacturerAddress: item.manufacturerAddress || "",
    qty: item.qty || "",
    unit: item.unit || "PCS",
    hs: item.hs || "",
    country: item.country || ""
  });

  renderInvoiceItems();
}

function renderInvoiceItems() {
  const body = $("invoiceTableBody");
  if (!body) return;

  body.innerHTML = "";

  invoiceItems.forEach((item, index) => {
    const row = document.createElement("tr");

    ["description", "qty", "unit", "hs", "country"].forEach(field => {
      const td = document.createElement("td");
      const input = document.createElement("input");

      input.value = item[field] || "";

      input.addEventListener("input", function () {
        invoiceItems[index][field] = input.value;
      });

      td.appendChild(input);
      row.appendChild(td);
    });

    const td = document.createElement("td");
    const button = document.createElement("button");

    button.type = "button";
    button.textContent = "Remove";
    button.className = "delete-btn";

    button.addEventListener("click", function () {
      invoiceItems.splice(index, 1);
      renderInvoiceItems();
    });

    td.appendChild(button);
    row.appendChild(td);
    body.appendChild(row);
  });

  if (!invoiceItems.length) {
    body.innerHTML =
      '<tr><td colspan="6">No invoice items extracted.</td></tr>';
  }
}

// ============================================
// MANUFACTURER DATABASE
// ============================================

function loadManufacturers() {
  try {
    manufacturers = JSON.parse(
      localStorage.getItem(DB_KEY) || "[]"
    );

    if (!Array.isArray(manufacturers)) {
      manufacturers = [];
    }
  } catch (error) {
    console.error("Manufacturer database error:", error);
    manufacturers = [];
  }

  renderManufacturers();
}

function saveDatabase() {
  try {
    localStorage.setItem(DB_KEY, JSON.stringify(manufacturers));
    renderManufacturers();
  } catch (error) {
    console.error(error);
    alert("Could not save manufacturer database.");
  }
}

function saveManufacturer() {
  const keywords = $("mfgKeywords").value
    .split(",")
    .map(value => value.trim().toLowerCase())
    .filter(Boolean);

  const record = {
    id: String(Date.now()),
    keywords: keywords,
    name: $("mfgName").value.trim(),
    address: $("mfgAddress").value.trim(),
    endUse: $("mfgEndUse").value.trim(),
    composition: $("mfgComposition").value.trim(),
    packing: $("mfgPacking").value.trim()
  };

  if (!keywords.length || !record.name || !record.address) {
    alert("Enter keywords, manufacturer name and full address.");
    return;
  }

  manufacturers.push(record);
  saveDatabase();

  [
    "mfgKeywords",
    "mfgName",
    "mfgAddress",
    "mfgEndUse",
    "mfgComposition",
    "mfgPacking"
  ].forEach(id => {
    $(id).value = "";
  });

  alert("Manufacturer details saved successfully.");
}

function renderManufacturers() {
  const list = $("manufacturerList");
  if (!list) return;

  list.innerHTML = "";

  manufacturers.forEach(m => {
    const card = document.createElement("div");
    card.className = "manufacturer-card";

    const info = document.createElement("div");

    const name = document.createElement("strong");
    name.textContent = m.name || "";

    const address = document.createElement("p");
    address.textContent = m.address || "";

    const keywords = document.createElement("p");
    keywords.textContent =
      "Keywords: " + (m.keywords || []).join(", ");

    info.append(name, address, keywords);

    const button = document.createElement("button");
    button.type = "button";
    button.textContent = "Delete";
    button.className = "delete-btn";

    button.addEventListener("click", function () {
      manufacturers = manufacturers.filter(
        item => item.id !== m.id
      );
      saveDatabase();
    });

    card.append(info, button);
    list.appendChild(card);
  });
}

// ============================================
// PRODUCT MATCHING
// ============================================

function tokenSet(value) {
  return new Set(
    normalizeProductText(value)
      .split(" ")
      .filter(word => word.length > 1)
  );
}

function similarityScore(a, b) {
  const aa = tokenSet(a);
  const bb = tokenSet(b);

  if (!aa.size || !bb.size) return 0;

  let common = 0;

  aa.forEach(word => {
    if (bb.has(word)) common++;
  });

  return (2 * common) / (aa.size + bb.size);
}

function findReferenceRecord(description) {
  const target = normalizeProductText(description);

  if (!target) return null;

  let best = null;
  let bestScore = 0;
  let bestPrefixLength = 0;

  referenceRecords.forEach(record => {
    const candidates = [
      record.description,
      ...(record.keywords || [])
    ].filter(Boolean);

    candidates.forEach(candidate => {
      const source = normalizeProductText(candidate);

      if (!source) return;

      let score = 0;
      let prefixLength = 0;

      if (source === target) {
        score = 1;
        prefixLength = source.length;

      } else if (target.startsWith(source + " ")) {
        // A reference product name at the beginning of the invoice
        // description wins over additional customer-entered wording.
        score = 1.05;
        prefixLength = source.length;

      } else if (source.includes(target) || target.includes(source)) {
        score = Math.min(
          0.96,
          0.78 +
          (Math.min(source.length, target.length) /
          Math.max(source.length, target.length)) * 0.18
        );

      } else {
        score = similarityScore(target, source);
      }

      if (
        score > bestScore ||
        (score === bestScore && prefixLength > bestPrefixLength)
      ) {
        bestScore = score;
        bestPrefixLength = prefixLength;
        best = record;
      }
    });
  });

  return bestScore >= 0.42 ? best : null;
}

function getCleanProductName(invoiceDescription, referenceMatch) {
  // If a reference product matches, use its exact saved name.
  if (referenceMatch && referenceMatch.description) {
    return String(referenceMatch.description).trim();
  }

  // If there is no match, do not invent a product name.
  return cleanDescription(invoiceDescription)
    .replace(/^\d+(?:\.\d+)?\s*%\s*/i, "")
    .replace(/\s+/g, " ")
    .trim();
}

function findManufacturer(description) {
  const referenceMatch = findReferenceRecord(description);

  if (referenceMatch) return referenceMatch;

  const product = normalizeProductText(description);

  let best = null;
  let bestScore = 0;

  manufacturers.forEach(record => {
    (record.keywords || []).forEach(keyword => {
      const key = normalizeProductText(keyword);

      if (!key) return;

      const score = product.includes(key)
        ? 1
        : similarityScore(product, key);

      if (score > bestScore) {
        bestScore = score;
        best = record;
      }
    });
  });

  return bestScore >= 0.42 ? best : null;
}

// ============================================
// REFERENCE EXCEL DATABASE
// ============================================

function openReferenceDatabase() {
  return new Promise((resolve, reject) => {
    if (!window.indexedDB) {
      reject(new Error("This browser does not support local reference storage."));
      return;
    }

    const request = indexedDB.open(REFERENCE_DB_NAME, 1);

    request.onupgradeneeded = function () {
      const db = request.result;

      if (!db.objectStoreNames.contains(REFERENCE_STORE_NAME)) {
        db.createObjectStore(REFERENCE_STORE_NAME, {
          keyPath: "id"
        });
      }
    };

    request.onsuccess = () => resolve(request.result);

    request.onerror = () => reject(
      request.error || new Error("Could not open reference storage.")
    );
  });
}

async function saveReferenceRecords(records) {
  const db = await openReferenceDatabase();

  return new Promise((resolve, reject) => {
    const transaction = db.transaction(
      REFERENCE_STORE_NAME,
      "readwrite"
    );

    const store = transaction.objectStore(REFERENCE_STORE_NAME);

    store.clear();

    records.forEach((record, index) => {
      store.put({
        ...record,
        id: String(index)
      });
    });

    transaction.oncomplete = () => {
      db.close();
      resolve();
    };

    transaction.onerror = () => {
      db.close();

      reject(
        transaction.error ||
        new Error("Could not save reference products.")
      );
    };
  });
}

async function loadSavedReferenceRecords() {
  try {
    const db = await openReferenceDatabase();

    const records = await new Promise((resolve, reject) => {
      const request = db
        .transaction(REFERENCE_STORE_NAME, "readonly")
        .objectStore(REFERENCE_STORE_NAME)
        .getAll();

      request.onsuccess = () => resolve(request.result || []);
      request.onerror = () => reject(request.error);
    });

    db.close();

    if (records.length) {
      referenceRecords = records;

      const status = $("referenceWorkbookStatus");

      if (status) {
        status.textContent =
          records.length + " saved reference products ready.";
      }
    }

  } catch (error) {
    console.warn("Could not load saved reference workbook:", error);
  }
}

// ============================================
// REFERENCE WORKBOOK DISPLAY
// ============================================

function addReferenceWorkbookImporter() {
  const list = $("manufacturerList");

  if (!list || $("referenceWorkbookStatus")) return;

  const wrapper = document.createElement("div");
  wrapper.className = "reference-import";

  wrapper.style.cssText =
    "margin:14px 0;padding:12px;border:1px solid #d7dce2;border-radius:8px;";

  const heading = document.createElement("strong");
  heading.textContent = "Main Reference Excel File";

  const note = document.createElement("p");

  note.textContent =
    "The website loads reference.xlsx automatically from this GitHub Pages repository.";

  const status = document.createElement("p");
  status.id = "referenceWorkbookStatus";
  status.textContent = "Loading reference workbook...";

  wrapper.append(heading, note, status);
  list.before(wrapper);
}

function findHeader(headers, alternatives) {
  const normalized = headers.map(header =>
    normalizeProductText(header)
  );

  for (const alt of alternatives) {
    const index = normalized.indexOf(
      normalizeProductText(alt)
    );

    if (index >= 0) return index;
  }

  return -1;
}
// ============================================
// READ REFERENCE EXCEL WORKBOOK
// ============================================

function parseReferenceWorkbook(buffer) {
  if (!window.XLSX) {
    throw new Error(
      "Excel reader is not loaded. Check the SheetJS script in index.html."
    );
  }

  const workbook = XLSX.read(buffer, {
    type: "array"
  });

  const imported = [];

  workbook.SheetNames.forEach(sheetName => {
    const rows = XLSX.utils.sheet_to_json(
      workbook.Sheets[sheetName],
      {
        defval: "",
        raw: false
      }
    );

    if (!rows.length) return;

    const headers = Object.keys(rows[0]);

    const descIndex = findHeader(headers, [
      "Description of Items",
      "Description of Item",
      "Description",
      "Product Description",
      "Item Description"
    ]);

    const endUseIndex = findHeader(headers, [
      "End Use",
      "Enduse",
      "Use"
    ]);

    const compositionIndex = findHeader(headers, [
      "Product Composition",
      "Composition",
      "Material Composition"
    ]);

    const manufactureIndex = findHeader(headers, [
      "Manufacture Details",
      "Manufacturer Details",
      "Manufacturer",
      "Mfg Details",
      "Mfg Address"
    ]);

    if (descIndex < 0) return;

    rows.forEach(row => {
      const description = String(
        row[headers[descIndex]] || ""
      ).trim();

      if (!description) return;

      imported.push({
        description,
        keywords: [description],

        endUse: endUseIndex >= 0
          ? String(row[headers[endUseIndex]] || "").trim()
          : "",

        composition: compositionIndex >= 0
          ? String(row[headers[compositionIndex]] || "").trim()
          : "",

        name: "",

        address: manufactureIndex >= 0
          ? String(row[headers[manufactureIndex]] || "").trim()
          : ""
      });
    });
  });

  if (!imported.length) {
    throw new Error(
      "No usable product rows found in reference.xlsx. Check the five column headings."
    );
  }

  return imported;
}

// ============================================
// AUTOMATICALLY LOAD REFERENCE.XLSX
// ============================================

async function loadReferenceWorkbookAutomatically() {
  const status = $("referenceWorkbookStatus");

  try {
    if (!window.XLSX) {
      throw new Error("Excel reader is not loaded.");
    }

    if (status) {
      status.textContent =
        "Loading reference.xlsx from GitHub Pages...";
    }

    const response = await fetch(REFERENCE_FILE, {
      cache: "no-store"
    });

    if (!response.ok) {
      throw new Error(
        "Could not load " + REFERENCE_FILE +
        " (HTTP " + response.status + ")."
      );
    }

    const records = parseReferenceWorkbook(
      await response.arrayBuffer()
    );

    referenceRecords = records;

    await saveReferenceRecords(records);

    if (status) {
      status.textContent =
        "Loaded " + records.length +
        " reference products automatically from reference.xlsx.";
    }

    console.log(
      "Reference workbook loaded:",
      records.length,
      "products"
    );

  } catch (error) {
    console.error(
      "Automatic reference workbook load failed:",
      error
    );

    if (status) {
      status.textContent = referenceRecords.length
        ? "Using " + referenceRecords.length +
          " saved reference products. Automatic load failed: " +
          error.message
        : "Reference workbook not loaded: " +
          error.message +
          " Add reference.xlsx to the repository root.";
    }
  }
}

// ============================================
// GENERATE CUSTOMS DESCRIPTIONS
// ============================================

function generateDescriptions() {
  if (!invoiceItems.length) {
    alert("Please upload an invoice or add an item manually.");
    return;
  }

  // First match the invoice description against the reference workbook.
  const preparedItems = removeDuplicateItems(invoiceItems).map(item => {
    const rawDescription = String(
      item.description || ""
    ).trim();

    const referenceMatch = findReferenceRecord(rawDescription);

    return {
      item,
      rawDescription,
      referenceMatch,
      cleanProductName: getCleanProductName(
        rawDescription,
        referenceMatch
      )
    };
  });

  // Remove duplicates after cleaning the product name.
  const seenProducts = new Set();

  const uniqueItems = preparedItems.filter(entry => {
    const key = normalizeProductText(
      entry.cleanProductName
    );

    if (!key || seenProducts.has(key)) return false;

    seenProducts.add(key);
    return true;
  });

  customsRows = uniqueItems.map(entry => {
    const item = entry.item;
    const rawDescription = entry.rawDescription;
    const referenceMatch = entry.referenceMatch;
    const cleanProductName = entry.cleanProductName;

    const isHomemade =
      /\bhome\s*-?\s*made\b|\bhomemade\b/i.test(rawDescription);

    // Manufacturer priority:
    // 1. Homemade rule
    // 2. Invoice MANUFACTURER NAME AND ADDRESS
    // 3. Reference workbook
    // 4. DMart fallback

    let manufactureDetails = "";

    if (isHomemade) {
      manufactureDetails =
        "Self-made by the shipper @ his / her residence in INDIA .";

    } else if (item.manufacturerAddress) {
      manufactureDetails = item.manufacturerAddress;

    } else if (referenceMatch && referenceMatch.address) {
      manufactureDetails = String(
        referenceMatch.address
      ).trim();

    } else {
      manufactureDetails = DEFAULT_MANUFACTURE_DETAILS;
    }

    return {
      "Description of Items": cleanProductName,

      "End Use": referenceMatch
        ? referenceMatch.endUse || ""
        : "",

      "Product Composition": referenceMatch
        ? referenceMatch.composition || ""
        : "",

      "Manufacture Details": manufactureDetails,

      "Packing Type": PACKING_TEXT
    };
  });

  renderCustoms();

  if ($("downloadExcelBtn")) {
    $("downloadExcelBtn").disabled = !customsRows.length;
  }

  if ($("exportStatus")) {
    $("exportStatus").textContent =
      uniqueItems.length +
      " unique clean product description(s) generated. " +
      "Standard packing type applied to all rows.";
  }
}

// ============================================
// DISPLAY CUSTOMS TABLE
// ============================================

function renderCustoms() {
  const body = $("customsTableBody");

  if (!body) return;

  body.innerHTML = "";

  const fields = [
    "Description of Items",
    "End Use",
    "Product Composition",
    "Manufacture Details",
    "Packing Type"
  ];

  customsRows.forEach((record, index) => {
    const row = document.createElement("tr");

    fields.forEach(field => {
      const td = document.createElement("td");
      const textarea = document.createElement("textarea");

      textarea.value = record[field] || "";

      textarea.addEventListener("input", function () {
        customsRows[index][field] = textarea.value;
      });

      td.appendChild(textarea);
      row.appendChild(td);
    });

    const td = document.createElement("td");
    const button = document.createElement("button");

    button.type = "button";
    button.textContent = "Remove";
    button.className = "delete-btn";

    button.addEventListener("click", function () {
      customsRows.splice(index, 1);
      renderCustoms();

      $("downloadExcelBtn").disabled =
        !customsRows.length;
    });

    td.appendChild(button);
    row.appendChild(td);
    body.appendChild(row);
  });
}

// ============================================
// DOWNLOAD EXCEL
// ============================================

function downloadExcel() {
  if (!customsRows.length) {
    alert("Generate customs descriptions first.");
    return;
  }

  if (!window.XLSX) {
    alert(
      "Excel library not loaded. Check your internet connection."
    );
    return;
  }

  const headers = [
    "Description of Items",
    "End Use",
    "Product Composition",
    "Manufacture Details",
    "Packing Type"
  ];

  const sheet = XLSX.utils.json_to_sheet(
    customsRows,
    {
      header: headers
    }
  );

  sheet["!cols"] = [
    { wch: 35 },
    { wch: 30 },
    { wch: 40 },
    { wch: 55 },
    { wch: 35 }
  ];

  const workbook = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(
    workbook,
    sheet,
    "Customs Descriptions"
  );

  XLSX.writeFile(
    workbook,
    "Customs_Clearance_Descriptions.xlsx"
  );

  if ($("exportStatus")) {
    $("exportStatus").textContent =
      "Excel file downloaded successfully.";
  }
}

// ============================================
// MANUFACTURER DATABASE IMPORT / EXPORT
// ============================================

function exportDatabase() {
  const blob = new Blob(
    [JSON.stringify(manufacturers, null, 2)],
    {
      type: "application/json"
    }
  );

  downloadBlob(
    blob,
    "manufacturer-database.json"
  );
}

async function importDatabase(event) {
  const file = event.target.files[0];

  if (!file) return;

  try {
    const records = JSON.parse(
      await file.text()
    );

    if (!Array.isArray(records)) {
      throw new Error("Invalid database format.");
    }

    const validRecords = records.filter(record =>
      record &&
      Array.isArray(record.keywords) &&
      typeof record.name === "string"
    );

    manufacturers = manufacturers.concat(validRecords);

    saveDatabase();

    alert(
      validRecords.length +
      " manufacturer record(s) imported successfully."
    );

  } catch (error) {
    console.error(error);

    alert(
      "Invalid manufacturer database JSON file."
    );

  } finally {
    event.target.value = "";
  }
}

// ============================================
// DOWNLOAD FILE HELPER
// ============================================

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");

  link.href = url;
  link.download = filename;

  document.body.appendChild(link);
  link.click();
  link.remove();

  setTimeout(function () {
    URL.revokeObjectURL(url);
  }, 1000);
}
