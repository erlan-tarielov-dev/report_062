(function () {
  "use strict";

  const byId = function (id) { return document.getElementById(id); };
  const fileInput = byId("file-input");
  const dropzone = byId("dropzone");
  const welcome = byId("welcome");
  const uploadPanel = byId("upload-panel");
  const dashboard = byId("dashboard");
  const loadStatus = byId("load-status");
  const errorMessage = byId("error-message");
  const searchInput = byId("search-input");
  const typeFilter = byId("type-filter");
  const tableEmpty = byId("table-empty");
  const salesSection = byId("sales-section");
  const purchasesSection = byId("purchases-section");
  const loadMoreButtons = {
    sale: byId("sales-load-more"),
    purchase: byId("purchases-load-more")
  };
  const PAGE_SIZE = 50;

  const state = {
    records: [],
    filtered: [],
    visibleLimits: { sale: PAGE_SIZE, purchase: PAGE_SIZE },
    fileName: ""
  };

  const numberFormat = new Intl.NumberFormat("ru-RU", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  });
  const countFormat = new Intl.NumberFormat("ru-RU");
  const dateFormat = new Intl.DateTimeFormat("ru-RU", {
    day: "2-digit",
    month: "2-digit",
    year: "numeric",
    timeZone: "UTC"
  });
  const monthFormat = new Intl.DateTimeFormat("ru-RU", {
    month: "short",
    year: "numeric",
    timeZone: "UTC"
  });

  function setText(id, value) {
    byId(id).textContent = value;
  }

  function money(value) {
    const amount = Number.isFinite(Number(value)) ? Number(value) : 0;
    return numberFormat.format(amount) + " сом";
  }

  function count(value) {
    return countFormat.format(value);
  }

  function plural(value, forms) {
    const n = Math.abs(value) % 100;
    const last = n % 10;
    if (n > 10 && n < 20) return forms[2];
    if (last > 1 && last < 5) return forms[1];
    if (last === 1) return forms[0];
    return forms[2];
  }

  function dateText(date) {
    if (!(date instanceof Date) || Number.isNaN(date.getTime())) return "—";
    return dateFormat.format(date);
  }

  function periodText(records) {
    const dates = records.map(function (record) { return record.date; }).filter(function (date) {
      return date instanceof Date && !Number.isNaN(date.getTime());
    }).sort(function (a, b) { return a.getTime() - b.getTime(); });
    if (!dates.length) return "Период по датам поставки не найден";
    return "Период поставки: " + dateText(dates[0]) + " — " + dateText(dates[dates.length - 1]);
  }

  function rounded(value) {
    return Math.round((Number(value) + Number.EPSILON) * 100) / 100;
  }

  function total(records, field) {
    const cents = records.reduce(function (sum, record) {
      return sum + Math.round((Number(record[field]) || 0) * 100);
    }, 0);
    return cents / 100;
  }

  function uniqueCounterparties(records) {
    return new Set(records.map(function (record) {
      return (record.partner || "").trim().toLocaleLowerCase("ru-RU");
    }).filter(Boolean)).size;
  }

  function normaliseAmount(value) {
    if (typeof value === "number") return Number.isFinite(value) ? value : 0;
    if (value === null || value === undefined || value === "") return 0;
    let text = String(value).trim().replace(/[\s\u00a0\u202f]/g, "");
    if (text.indexOf(",") !== -1 && text.indexOf(".") === -1) text = text.replace(",", ".");
    const number = Number(text);
    return Number.isFinite(number) ? number : 0;
  }

  function normaliseText(value) {
    if (value === null || value === undefined) return "";
    return String(value).trim();
  }

  function parseExcelDate(value) {
    if (value instanceof Date) return value;
    if (value === null || value === undefined || value === "") return null;

    if (typeof value === "number" && value > 15000 && value < 100000) {
      const milliseconds = Math.round(value * 86400000);
      return new Date(Date.UTC(1899, 11, 30) + milliseconds);
    }

    const text = String(value).trim();
    if (/^\d{1,2}[./-]\d{1,2}[./-]\d{4}$/.test(text)) {
      const parts = text.split(/[./-]/);
      return new Date(Date.UTC(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0])));
    }
    if (/^\d{4}-\d{2}-\d{2}/.test(text)) {
      const parts = text.slice(0, 10).split("-");
      return new Date(Date.UTC(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2])));
    }
    if (/^\d+(?:\.\d+)?$/.test(text)) {
      const serial = Number(text);
      if (serial > 15000 && serial < 100000) {
        return new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86400000));
      }
    }
    const parsed = new Date(text);
    return Number.isNaN(parsed.getTime()) ? null : parsed;
  }

  function localNameElements(node, name) {
    return Array.from(node.getElementsByTagNameNS("*", name));
  }

  function parseXml(source, label) {
    const documentNode = new DOMParser().parseFromString(source, "application/xml");
    if (documentNode.getElementsByTagName("parsererror").length) {
      throw new Error("Не удалось прочитать структуру " + label + " в Excel-файле.");
    }
    return documentNode;
  }

  function normaliseZipPath(path) {
    const parts = [];
    String(path).split("/").forEach(function (part) {
      if (!part || part === ".") return;
      if (part === "..") parts.pop();
      else parts.push(part);
    });
    return parts.join("/");
  }

  function resolveZipTarget(target) {
    if (target.charAt(0) === "/") return normaliseZipPath(target);
    return normaliseZipPath("xl/" + target);
  }

  function findZipDirectory(view) {
    const minimum = Math.max(0, view.byteLength - 65557);
    for (let offset = view.byteLength - 22; offset >= minimum; offset -= 1) {
      if (view.getUint32(offset, true) === 0x06054b50) return offset;
    }
    throw new Error("Файл не похож на книгу Excel .xlsx.");
  }

  function readZipDirectory(arrayBuffer) {
    const view = new DataView(arrayBuffer);
    const endOffset = findZipDirectory(view);
    const entryCount = view.getUint16(endOffset + 10, true);
    const directoryOffset = view.getUint32(endOffset + 16, true);
    const entries = new Map();
    let offset = directoryOffset;

    for (let index = 0; index < entryCount; index += 1) {
      if (view.getUint32(offset, true) !== 0x02014b50) {
        throw new Error("В архиве Excel повреждён список файлов.");
      }
      const flags = view.getUint16(offset + 8, true);
      const compression = view.getUint16(offset + 10, true);
      const compressedSize = view.getUint32(offset + 20, true);
      const fileNameLength = view.getUint16(offset + 28, true);
      const extraLength = view.getUint16(offset + 30, true);
      const commentLength = view.getUint16(offset + 32, true);
      const localHeaderOffset = view.getUint32(offset + 42, true);
      const nameStart = offset + 46;
      const nameBytes = new Uint8Array(arrayBuffer, nameStart, fileNameLength);
      const name = new TextDecoder("utf-8").decode(nameBytes);
      entries.set(name, {
        flags: flags,
        compression: compression,
        compressedSize: compressedSize,
        localHeaderOffset: localHeaderOffset
      });
      offset = nameStart + fileNameLength + extraLength + commentLength;
    }

    return {
      entries: entries,
      async readText(path) {
        const entry = entries.get(path);
        if (!entry) return null;
        if (entry.flags & 1) throw new Error("Excel-файл защищён паролем и не может быть прочитан.");
        const local = entry.localHeaderOffset;
        if (view.getUint32(local, true) !== 0x04034b50) {
          throw new Error("В архиве Excel повреждён файл " + path + ".");
        }
        const localNameLength = view.getUint16(local + 26, true);
        const localExtraLength = view.getUint16(local + 28, true);
        const dataStart = local + 30 + localNameLength + localExtraLength;
        const compressed = new Uint8Array(arrayBuffer, dataStart, entry.compressedSize);
        let output;

        if (entry.compression === 0) {
          output = compressed;
        } else if (entry.compression === 8) {
          if (typeof DecompressionStream === "undefined") {
            throw new Error("Этот браузер не поддерживает чтение Excel-архива. Откройте приложение в актуальной версии Chrome или Edge.");
          }
          try {
            const stream = new Blob([compressed]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
            output = new Uint8Array(await new Response(stream).arrayBuffer());
          } catch (error) {
            throw new Error("Не удалось распаковать " + path + ". Попробуйте сохранить отчёт в формате .xlsx ещё раз.");
          }
        } else {
          throw new Error("В Excel-файле используется неподдерживаемый способ сжатия.");
        }
        return new TextDecoder("utf-8").decode(output);
      }
    };
  }

  function cellColumn(reference) {
    const letters = String(reference || "").match(/^[A-Z]+/i);
    if (!letters) return -1;
    let index = 0;
    for (const letter of letters[0].toUpperCase()) {
      index = index * 26 + letter.charCodeAt(0) - 64;
    }
    return index - 1;
  }

  function readCellValue(cell, sharedStrings) {
    const type = cell.getAttribute("t");
    if (type === "inlineStr") {
      return localNameElements(cell, "t").map(function (node) { return node.textContent || ""; }).join("");
    }
    const valueNode = localNameElements(cell, "v")[0];
    if (!valueNode) return null;
    const raw = valueNode.textContent || "";
    if (type === "s") return sharedStrings[Number(raw)] || "";
    if (type === "b") return raw === "1";
    if (type === "str" || type === "e") return raw;
    if (raw === "") return null;
    const number = Number(raw);
    return Number.isFinite(number) ? number : raw;
  }

  async function readSharedStrings(zip) {
    const xml = await zip.readText("xl/sharedStrings.xml");
    if (!xml) return [];
    const documentNode = parseXml(xml, "общие строки");
    return localNameElements(documentNode, "si").map(function (item) {
      return localNameElements(item, "t").map(function (textNode) {
        return textNode.textContent || "";
      }).join("");
    });
  }

  async function readWorksheet(zip, path, sharedStrings) {
    const xml = await zip.readText(path);
    if (!xml) return [];
    const documentNode = parseXml(xml, "лист отчёта");
    return localNameElements(documentNode, "row").map(function (rowNode) {
      const values = [];
      localNameElements(rowNode, "c").forEach(function (cell) {
        const index = cellColumn(cell.getAttribute("r"));
        if (index >= 0) values[index] = readCellValue(cell, sharedStrings);
      });
      return { number: Number(rowNode.getAttribute("r")) || 0, values: values };
    });
  }

  function getValue(row, index) {
    return row && row.values ? row.values[index] : null;
  }

  function determineSheetType(sheetName, rows) {
    const title = rows.slice(0, 4).map(function (row) {
      return row.values.map(normaliseText).join(" ");
    }).join(" ").toLocaleLowerCase("ru-RU");
    const name = String(sheetName).toLocaleLowerCase("ru-RU");
    if (title.indexOf("приобрет") !== -1 || /приложение\s*0?2/.test(name)) return "purchase";
    if (title.indexOf("поставк") !== -1 || /приложение\s*0?1/.test(name)) return "sale";
    return null;
  }

  function makeRecord(row, type) {
    const isSale = type === "sale";
    const invoice = normaliseText(getValue(row, isSale ? 1 : 0));
    const partner = normaliseText(getValue(row, isSale ? 4 : 2));
    const date = parseExcelDate(getValue(row, isSale ? 7 : 5)) ||
      parseExcelDate(getValue(row, isSale ? 0 : 5));
    const net = normaliseAmount(getValue(row, isSale ? 8 : 6));
    const vat = normaliseAmount(getValue(row, isSale ? 9 : 7));
    const credit = isSale ? 0 : normaliseAmount(getValue(row, 8));
    const grossCell = isSale ? getValue(row, 10) : null;
    const gross = grossCell === null || grossCell === undefined || grossCell === ""
      ? rounded(net + vat)
      : normaliseAmount(grossCell);
    const hasInvoice = /^\d{4,}/.test(invoice);
    const hasAmounts = [net, vat, gross, credit].some(function (value) { return value !== 0; });
    if (row.number < 5 || !hasInvoice || (!partner && !hasAmounts)) return null;

    return {
      type: type,
      date: date,
      document: invoice,
      partner: partner || "Контрагент не указан",
      tin: normaliseText(getValue(row, isSale ? 5 : 3)),
      code: normaliseText(getValue(row, isSale ? 3 : 4)),
      net: net,
      vat: vat,
      credit: credit,
      gross: gross,
      correction: normaliseText(getValue(row, isSale ? 11 : 9))
    };
  }

  async function parseWorkbook(file) {
    const arrayBuffer = await file.arrayBuffer();
    const zip = readZipDirectory(arrayBuffer);
    const workbookXml = await zip.readText("xl/workbook.xml");
    const relationshipsXml = await zip.readText("xl/_rels/workbook.xml.rels");
    if (!workbookXml || !relationshipsXml) {
      throw new Error("В файле не найдена структура книги Excel. Убедитесь, что это отчёт .xlsx.");
    }
    const workbook = parseXml(workbookXml, "книга Excel");
    const relationships = parseXml(relationshipsXml, "ссылки книги Excel");
    const relationMap = new Map();
    localNameElements(relationships, "Relationship").forEach(function (relation) {
      relationMap.set(relation.getAttribute("Id"), relation.getAttribute("Target"));
    });
    const sharedStrings = await readSharedStrings(zip);
    const sheets = localNameElements(workbook, "sheet");
    const records = [];

    for (const sheet of sheets) {
      const relationId = sheet.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ||
        sheet.getAttribute("r:id");
      const target = relationMap.get(relationId);
      if (!target) continue;
      const path = resolveZipTarget(target);
      const rows = await readWorksheet(zip, path, sharedStrings);
      const type = determineSheetType(sheet.getAttribute("name") || "", rows);
      if (!type) continue;
      rows.forEach(function (row) {
        const record = makeRecord(row, type);
        if (record) records.push(record);
      });
    }

    if (!records.length) {
      throw new Error("Не нашёл строки операций. Проверьте, что в книге есть листы «Приложение 01» и/или «Приложение 02» стандартного отчёта 062.");
    }
    return records;
  }

  function renderSummary(records) {
    const sales = records.filter(function (record) { return record.type === "sale"; });
    const purchases = records.filter(function (record) { return record.type === "purchase"; });
    const salesNet = total(sales, "net");
    const salesVat = total(sales, "vat");
    const salesGross = total(sales, "gross");
    const purchaseNet = total(purchases, "net");
    const purchaseVat = total(purchases, "vat");
    const purchaseGross = total(purchases, "gross");
    const purchaseCredit = total(purchases, "credit");
    const vatDifference = rounded(salesVat - purchaseCredit);
    const turnoverDifference = rounded(salesNet - purchaseNet);

    setText("sales-net", money(salesNet));
    setText("sales-vat", money(salesVat));
    setText("sales-gross", money(salesGross));
    setText("sales-docs", count(sales.length) + " " + plural(sales.length, ["документ", "документа", "документов"]));
    setText("buyers-count", count(uniqueCounterparties(sales)) + " " + plural(uniqueCounterparties(sales), ["покупатель", "покупателя", "покупателей"]));

    setText("purchases-net", money(purchaseNet));
    setText("purchases-vat", money(purchaseVat));
    setText("purchases-gross", money(purchaseGross));
    setText("purchases-credit", money(purchaseCredit));
    setText("purchases-docs", count(purchases.length) + " " + plural(purchases.length, ["документ", "документа", "документов"]));
    setText("suppliers-count", count(uniqueCounterparties(purchases)) + " " + plural(uniqueCounterparties(purchases), ["поставщик", "поставщика", "поставщиков"]));

    setText("vat-difference", money(vatDifference));
    setText("vat-output", money(salesVat));
    setText("vat-input-credit", money(purchaseCredit));
    setText("turnover-difference", money(turnoverDifference));
    byId("vat-difference").classList.toggle("negative", vatDifference < 0);
    byId("turnover-difference").classList.toggle("negative", turnoverDifference < 0);
    setText("flow-sales", money(salesNet));
    setText("flow-purchases", money(purchaseNet));
    setText("report-period", periodText(records));
    setText("record-count", count(records.length) + " " + plural(records.length, ["операция", "операции", "операций"]));

    renderMonthlyChart(records);
    renderPartnerList(byId("top-buyers"), sales, false);
    renderPartnerList(byId("top-suppliers"), purchases, true);
  }

  function monthKey(date) {
    return date.getUTCFullYear() + "-" + String(date.getUTCMonth() + 1).padStart(2, "0");
  }

  function renderMonthlyChart(records) {
    const container = byId("monthly-chart");
    container.replaceChildren();
    const groups = new Map();
    records.forEach(function (record) {
      if (!(record.date instanceof Date) || Number.isNaN(record.date.getTime())) return;
      const key = monthKey(record.date);
      if (!groups.has(key)) groups.set(key, { date: record.date, sale: 0, purchase: 0 });
      const group = groups.get(key);
      if (record.type === "sale") group.sale += Math.round(record.net * 100);
      else group.purchase += Math.round(record.net * 100);
    });
    const months = Array.from(groups.values()).sort(function (a, b) {
      return a.date.getTime() - b.date.getTime();
    });
    if (!months.length) {
      const empty = document.createElement("div");
      empty.className = "chart-empty";
      empty.textContent = "В отчёте нет дат поставки для построения динамики.";
      container.appendChild(empty);
      return;
    }

    const largest = Math.max.apply(null, months.reduce(function (values, month) {
      values.push(Math.abs(month.sale), Math.abs(month.purchase));
      return values;
    }, [0]));

    months.forEach(function (month) {
      const row = document.createElement("div");
      row.className = "month-row";
      const label = document.createElement("span");
      label.className = "month-label";
      label.textContent = monthFormat.format(month.date).replace(/\.$/, "");
      row.appendChild(label);

      const series = document.createElement("div");
      series.className = "month-series";
      series.appendChild(makeMonthLine("Р", month.sale / 100, largest, false));
      series.appendChild(makeMonthLine("П", month.purchase / 100, largest, true));
      row.appendChild(series);
      container.appendChild(row);
    });
  }

  function makeMonthLine(label, value, largest, isPurchase) {
    const line = document.createElement("div");
    line.className = "month-line";
    const short = document.createElement("span");
    short.className = "month-short";
    short.textContent = label;
    const track = document.createElement("div");
    track.className = "bar-track";
    const fill = document.createElement("div");
    fill.className = "bar-fill" + (isPurchase ? " purchase" : "");
    const width = largest > 0 ? Math.max(1, Math.round(Math.abs(value) / largest * 100)) : 0;
    fill.style.width = width + "%";
    track.appendChild(fill);
    const amount = document.createElement("span");
    amount.className = "bar-amount";
    amount.textContent = money(value);
    line.append(short, track, amount);
    return line;
  }

  function renderPartnerList(container, records, isPurchase) {
    container.replaceChildren();
    if (!records.length) {
      const empty = document.createElement("div");
      empty.className = "partner-empty";
      empty.textContent = "В этом приложении нет операций.";
      container.appendChild(empty);
      return;
    }
    const groups = new Map();
    records.forEach(function (record) {
      const key = (record.partner || "Контрагент не указан").toLocaleLowerCase("ru-RU");
      if (!groups.has(key)) {
        groups.set(key, { name: record.partner || "Контрагент не указан", tin: record.tin, netCents: 0, docs: 0 });
      }
      const group = groups.get(key);
      group.netCents += Math.round(record.net * 100);
      group.docs += 1;
    });
    const items = Array.from(groups.values()).sort(function (a, b) {
      return b.netCents - a.netCents;
    }).slice(0, 5);
    const largest = Math.max.apply(null, items.map(function (item) { return Math.abs(item.netCents); }).concat([1]));

    items.forEach(function (item) {
      const outer = document.createElement("div");
      outer.className = "partner-item";
      const top = document.createElement("div");
      top.className = "partner-top";
      const nameWrap = document.createElement("span");
      nameWrap.className = "partner-name-wrap";
      const name = document.createElement("span");
      name.className = "partner-name";
      name.textContent = item.name;
      name.title = item.name;
      const docs = document.createElement("span");
      docs.className = "partner-docs";
      docs.textContent = count(item.docs) + " " + plural(item.docs, ["документ", "документа", "документов"]);
      nameWrap.append(name, docs);
      const totalNode = document.createElement("strong");
      totalNode.className = "partner-total";
      totalNode.textContent = money(item.netCents / 100);
      top.append(nameWrap, totalNode);
      const track = document.createElement("div");
      track.className = "partner-track";
      const fill = document.createElement("div");
      fill.className = "partner-fill" + (isPurchase ? " purchase" : "");
      fill.style.width = Math.max(2, Math.round(Math.abs(item.netCents) / largest * 100)) + "%";
      track.appendChild(fill);
      outer.append(top, track);
      container.appendChild(outer);
    });
  }

  function applyFilters() {
    const query = searchInput.value.trim().toLocaleLowerCase("ru-RU");
    const type = typeFilter.value;
    state.filtered = state.records.filter(function (record) {
      if (type !== "all" && record.type !== type) return false;
      if (!query) return true;
      return [record.document, record.partner, record.tin, record.code].join(" ").toLocaleLowerCase("ru-RU").indexOf(query) !== -1;
    });
    state.visibleLimits = { sale: PAGE_SIZE, purchase: PAGE_SIZE };
    renderTransactions();
  }

  function makeCell(text, className) {
    const cell = document.createElement("td");
    if (className) cell.className = className;
    cell.textContent = text;
    return cell;
  }

  function renderOperationTable(type, records) {
    const isSale = type === "sale";
    const prefix = isSale ? "sales" : "purchases";
    const body = byId(isSale ? "transactions-sales-body" : "transactions-purchases-body");
    const visible = records.slice(0, state.visibleLimits[type]);
    body.replaceChildren();
    const fragment = document.createDocumentFragment();

    if (!records.length) {
      const row = document.createElement("tr");
      const emptyCell = document.createElement("td");
      emptyCell.colSpan = 7;
      emptyCell.textContent = state.records.some(function (record) { return record.type === type; })
        ? "По текущему поиску совпадений в разделе нет."
        : "В этом разделе отчёта нет операций.";
      row.appendChild(emptyCell);
      fragment.appendChild(row);
    }

    visible.forEach(function (record) {
      const row = document.createElement("tr");
      row.appendChild(makeCell(dateText(record.date)));
      row.appendChild(makeCell(record.document));

      const partnerCell = document.createElement("td");
      const partnerWrap = document.createElement("span");
      partnerWrap.className = "partner-cell";
      const partnerName = document.createElement("strong");
      partnerName.textContent = record.partner;
      partnerName.title = record.partner;
      partnerWrap.appendChild(partnerName);
      if (record.tin) {
        const tin = document.createElement("span");
        tin.textContent = "ИНН " + record.tin;
        partnerWrap.appendChild(tin);
      }
      partnerCell.appendChild(partnerWrap);
      row.appendChild(partnerCell);
      row.appendChild(makeCell(money(record.net), "numeric"));
      row.appendChild(makeCell(money(record.vat), "numeric"));
      row.appendChild(makeCell(isSale ? "—" : money(record.credit), "numeric"));
      row.appendChild(makeCell(money(record.gross), "numeric"));
      fragment.appendChild(row);
    });
    body.appendChild(fragment);

    const docsLabel = plural(records.length, ["документ", "документа", "документов"]);
    const partners = uniqueCounterparties(records);
    const partnersLabel = plural(partners, ["контрагент", "контрагента", "контрагентов"]);
    setText(prefix + "-table-count", count(records.length) + " " + docsLabel + " · " + count(partners) + " " + partnersLabel);
    setText(prefix + "-shown-count", "Показано " + count(visible.length) + " из " + count(records.length));
    loadMoreButtons[type].hidden = visible.length >= records.length;

    setText(prefix + "-total-net", money(total(records, "net")));
    setText(prefix + "-total-vat", money(total(records, "vat")));
    setText(prefix + "-total-credit", isSale ? "—" : money(total(records, "credit")));
    setText(prefix + "-total-gross", money(total(records, "gross")));
  }

  function renderTransactions() {
    const sales = state.filtered.filter(function (record) { return record.type === "sale"; });
    const purchases = state.filtered.filter(function (record) { return record.type === "purchase"; });
    const noResults = state.filtered.length === 0;
    const selectedType = typeFilter.value;

    salesSection.hidden = noResults || selectedType === "purchase";
    purchasesSection.hidden = noResults || selectedType === "sale";
    tableEmpty.hidden = !noResults;
    setText("table-count", noResults
      ? "Операций по выбранным условиям нет"
      : "Найдено " + count(state.filtered.length) + " " +
        plural(state.filtered.length, ["операция", "операции", "операций"]) + " по выбранным условиям");

    renderOperationTable("sale", sales);
    renderOperationTable("purchase", purchases);
  }

  function csvValue(value) {
    return "\"" + String(value === null || value === undefined ? "" : value).replace(/"/g, "\"\"") + "\"";
  }

  function csvNumber(value) {
    return Number(value || 0).toFixed(2).replace(".", ",");
  }

  function exportCsv() {
    const rows = [
      ["Дата поставки", "Операция", "Документ", "Контрагент", "ИНН", "Стоимость без НДС, сом", "НДС, сом", "НДС к зачету, сом", "Итого с НДС, сом"]
    ];
    state.filtered.forEach(function (record) {
      rows.push([
        dateText(record.date),
        record.type === "sale" ? "Реализация" : "Приобретение",
        record.document,
        record.partner,
        record.tin,
        csvNumber(record.net),
        csvNumber(record.vat),
        csvNumber(record.credit),
        csvNumber(record.gross)
      ]);
    });
    const content = "\uFEFFsep=;\r\n" + rows.map(function (row) {
      return row.map(csvValue).join(";");
    }).join("\r\n");
    const blob = new Blob([content], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "otchet-062-operatsii.csv";
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
  }

  function resetForPrint() {
    searchInput.value = "";
    typeFilter.value = "all";
    state.filtered = state.records.slice();
    state.visibleLimits = {
      sale: state.records.filter(function (record) { return record.type === "sale"; }).length,
      purchase: state.records.filter(function (record) { return record.type === "purchase"; }).length
    };
    renderTransactions();
  }

  function handlePrint() {
    const savedSearch = searchInput.value;
    const savedType = typeFilter.value;
    const savedLimits = {
      sale: state.visibleLimits.sale,
      purchase: state.visibleLimits.purchase
    };
    let restored = false;
    const restore = function () {
      if (restored) return;
      restored = true;
      searchInput.value = savedSearch;
      typeFilter.value = savedType;
      applyFilters();
      state.visibleLimits = savedLimits;
      renderTransactions();
    };
    resetForPrint();
    window.addEventListener("afterprint", restore, { once: true });
    window.setTimeout(function () {
      window.print();
      window.setTimeout(restore, 500);
    }, 100);
  }

  function setError(message) {
    errorMessage.textContent = message;
    errorMessage.hidden = false;
    loadStatus.textContent = "";
  }

  async function handleFile(file) {
    if (!file) return;
    errorMessage.hidden = true;
    loadStatus.textContent = "";
    dashboard.hidden = true;
    welcome.hidden = false;
    uploadPanel.hidden = false;

    if (!/\.xlsx$/i.test(file.name)) {
      setError("Нужен файл формата .xlsx. Файлы .xls, PDF и CSV пока не поддерживаются.");
      return;
    }

    loadStatus.textContent = "Читаю листы Excel и собираю суммы…";
    fileInput.disabled = true;
    try {
      const records = await parseWorkbook(file);
      state.records = records.sort(function (a, b) {
        const aTime = a.date instanceof Date ? a.date.getTime() : 0;
        const bTime = b.date instanceof Date ? b.date.getTime() : 0;
        return bTime - aTime;
      });
      state.fileName = file.name;
      state.filtered = state.records.slice();
      state.visibleLimits = { sale: PAGE_SIZE, purchase: PAGE_SIZE };

      setText("file-name", file.name);
      byId("file-name").title = file.name;
      setText("report-title", "Сводка отчёта 062");
      renderSummary(state.records);
      renderTransactions();

      welcome.hidden = true;
      uploadPanel.hidden = true;
      dashboard.hidden = false;
      dashboard.scrollIntoView({ behavior: "smooth", block: "start" });
    } catch (error) {
      setError(error && error.message ? error.message : "Не удалось прочитать файл. Проверьте формат и попробуйте ещё раз.");
    } finally {
      fileInput.disabled = false;
      fileInput.value = "";
    }
  }

  fileInput.addEventListener("change", function (event) {
    handleFile(event.target.files && event.target.files[0]);
  });
  dropzone.addEventListener("keydown", function (event) {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      fileInput.click();
    }
  });
  ["dragenter", "dragover"].forEach(function (eventName) {
    dropzone.addEventListener(eventName, function (event) {
      event.preventDefault();
      dropzone.classList.add("is-dragging");
    });
  });
  ["dragleave", "dragend", "drop"].forEach(function (eventName) {
    dropzone.addEventListener(eventName, function (event) {
      event.preventDefault();
      dropzone.classList.remove("is-dragging");
    });
  });
  dropzone.addEventListener("drop", function (event) {
    const file = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
    if (file) handleFile(file);
  });

  byId("replace-button").addEventListener("click", function () { fileInput.click(); });
  byId("print-button").addEventListener("click", handlePrint);
  byId("export-button").addEventListener("click", exportCsv);
  searchInput.addEventListener("input", applyFilters);
  typeFilter.addEventListener("change", applyFilters);
  loadMoreButtons.sale.addEventListener("click", function () {
    state.visibleLimits.sale += PAGE_SIZE;
    renderTransactions();
  });
  loadMoreButtons.purchase.addEventListener("click", function () {
    state.visibleLimits.purchase += PAGE_SIZE;
    renderTransactions();
  });
})();
