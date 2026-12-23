const pdfjsPromise = import("https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.min.mjs")
  .then((pdfjsLib) => {
    pdfjsLib.GlobalWorkerOptions.workerSrc =
      "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.worker.min.mjs";
    return pdfjsLib;
  })
  .catch((error) => {
    console.error("Could not load PDF.js:", error);
    return null;
  });

const filenameSeparator = "／／";
const russianMonthNumbers = {
  январь: 1, января: 1,
  февраль: 2, февраля: 2,
  март: 3, марта: 3,
  апрель: 4, апреля: 4,
  май: 5, мая: 5,
  июнь: 6, июня: 6,
  июль: 7, июля: 7,
  август: 8, августа: 8,
  сентябрь: 9, сентября: 9,
  октябрь: 10, октября: 10,
  ноябрь: 11, ноября: 11,
  декабрь: 12, декабря: 12
};
const dropZone = document.getElementById("invoice-drop-zone");
const fileInput = document.getElementById("invoice-file");
const uploadPrompt = document.getElementById("upload-prompt");
const uploadInstructions = document.getElementById("upload-instructions");
const carousel = document.getElementById("invoice-carousel");
const legalEntitiesUrl = carousel.dataset.legalEntitiesUrl;
const invoicePages = document.getElementById("invoice-pages");
const addFilesButton = document.getElementById("add-files-button");
const topPreviousPageButton = document.getElementById("top-previous-page");
const topNextPageButton = document.getElementById("top-next-page");
const topPageNumbers = document.getElementById("top-page-numbers");
const invoiceStatus = document.getElementById("invoice-status");
const batchDownloads = document.getElementById("batch-downloads");
const batchDownloadStatus = document.getElementById("batch-download-status");
const confirmAllButton = document.getElementById("confirm-all-button");
const downloadAllButton = document.getElementById("download-all-button");

const invoices = [];
let currentPageIndex = 0;
let nextInvoiceId = 0;
let processingFiles = false;

function safeFilename(value) {
  return value
    .replace(/[\\/]/g, "／")
    .replace(/:/g, "：")
    .replace(/\*/g, "＊")
    .replace(/\?/g, "？")
    .replace(/"/g, "＂")
    .replace(/</g, "＜")
    .replace(/>/g, "＞")
    .replace(/\|/g, "｜")
    .replace(/[\u0000-\u001f]/g, "")
    .trim();
}

function formatPeriod(value) {
  const monthRangeMatch = value.match(
    /(?:за\s+период\s+)?с\s+(\d{1,2})\s+по\s+(\d{1,2})\s+([а-яё]+)\s+(\d{4})(?:\s*г\.?)?/i
  );
  if (monthRangeMatch) {
    const [, startDay, endDay, monthName, year] = monthRangeMatch;
    const month = russianMonthNumbers[monthName.toLowerCase()];
    if (month) {
      const monthText = String(month).padStart(2, "0");
      const start = `${startDay.padStart(2, "0")}.${monthText}.${year}`;
      const end = `${endDay.padStart(2, "0")}.${monthText}.${year}`;
      if (validDate(start) && validDate(end)) return `${start}-${end}`;
    }
  }

  const match = value.match(/с?\s*(\d{2}\.\d{2}\.(?:\d{4}|\d{2}))(?:\s*г\.?)?\s*(?:[-–—]|по)\s*(\d{2}\.\d{2}\.(?:\d{4}|\d{2}))(?:\s*г\.?)?/i);
  if (match) {
    const start = normalizeInvoiceDate(match[1]);
    const end = normalizeInvoiceDate(match[2]);
    if (start && end) return `${start}-${end}`;
  }

  const monthMatch = value.match(/за\s+([а-яё]+)\s+(\d{4})(?:\s*г\.?)?/i);
  if (!monthMatch) return "";
  const month = russianMonthNumbers[monthMatch[1].toLowerCase()];
  if (!month) return "";

  const year = Number(monthMatch[2]);
  const monthText = String(month).padStart(2, "0");
  const lastDay = new Date(Date.UTC(year, month, 0)).getUTCDate();
  return `01.${monthText}.${year}-${String(lastDay).padStart(2, "0")}.${monthText}.${year}`;
}

function normalizeInvoiceDate(value) {
  const match = value.match(/^(\d{2})\.(\d{2})\.(\d{2}|\d{4})$/);
  if (!match) return "";
  const [, day, month, rawYear] = match;
  const year = rawYear.length === 2 ? `20${rawYear}` : rawYear;
  const normalized = `${day}.${month}.${year}`;
  return validDate(normalized) ? normalized : "";
}

function validDate(value) {
  const match = value.match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
  if (!match) return false;
  const [, day, month, year] = match;
  const date = new Date(Date.UTC(Number(year), Number(month) - 1, Number(day)));
  return date.getUTCFullYear() === Number(year) &&
    date.getUTCMonth() === Number(month) - 1 &&
    date.getUTCDate() === Number(day);
}

function periodStartIso(value) {
  const period = formatPeriod(value);
  if (!period) return "";
  const start = period.split("-")[0];
  if (!validDate(start)) return "";
  const [day, month, year] = start.split(".");
  return `${year}-${month}-${day}`;
}

function normalizeBrandSearchText(value) {
  return value
    .normalize("NFKC")
    .toLowerCase()
    .replace(/ё/g, "е")
    .replace(/[^\p{L}\p{N}]+/gu, " ")
    .trim();
}

function brandAppearsInInvoice(invoice, brand) {
  const normalizedBrand = normalizeBrandSearchText(brand);
  return Boolean(
    normalizedBrand &&
    (` ${invoice.searchText} `).includes(` ${normalizedBrand} `)
  );
}

function startDateDistanceDays(choice, startDate) {
  if (!choice.start_date_iso) return Number.POSITIVE_INFINITY;
  const choiceDate = Date.parse(`${choice.start_date_iso}T00:00:00Z`);
  const targetDate = Date.parse(`${startDate}T00:00:00Z`);
  if (Number.isNaN(choiceDate) || Number.isNaN(targetDate)) {
    return Number.POSITIVE_INFINITY;
  }
  return Math.abs(choiceDate - targetDate) / 86400000;
}

function autoSelectedChoiceIndex(invoice, pair, startDate) {
  if (!startDate) return -1;
  const brandMatches = pair.choices
    .map((choice, index) =>
      brandAppearsInInvoice(invoice, choice.brand) ? { choice, index } : null
    )
    .filter(Boolean);
  if (brandMatches.length) {
    return brandMatches.reduce((closest, candidate) => {
      const candidateDistance = startDateDistanceDays(candidate.choice, startDate);
      const closestDistance = startDateDistanceDays(closest.choice, startDate);
      return candidateDistance < closestDistance ||
        (candidateDistance === closestDistance && candidate.choice.row < closest.choice.row)
        ? candidate
        : closest;
    }).index;
  }
  return pair.choices.findIndex((choice) => choice.start_date_iso === startDate);
}

function autoChoiceCompatibility(invoice, pair, choiceIndex, startDate) {
  if (choiceIndex < 0 || !startDate) return Number.POSITIVE_INFINITY;
  const choice = pair.choices[choiceIndex];
  const exactDate = choice.start_date_iso === startDate;
  if (brandAppearsInInvoice(invoice, choice.brand)) return exactDate ? 0 : 1;
  return exactDate ? 2 : Number.POSITIVE_INFINITY;
}

function extractLegalName(text) {
  if (!text) return "";

  const fieldPattern =
    /(?:^|[^\p{L}\p{N}_])(поставщик(?:\s*\(\s*исполнитель\s*\))?|арендодатель|грузополучатель|плательщик|получатель|покупатель)(?=\s|:|$)\s*:?\s*/giu;
  const fields = [...text.matchAll(fieldPattern)];
  if (!fields.length) return "";
  const stopAtDetails =
    /(?:^|[\s,;])(?:инн(?:\s*\/\s*кпп)?|кпп|огрн|адрес|р\/с|расчетный\s+счет|банк\s+получателя|бик|счет\s*№|сч\.\s*№)(?=[\s:/]|$)|(?:^|[\s,;])\d{6}(?=[\s,]|$)/i;
  const legalEntityStart =
    /(?:^|[^\p{L}\p{N}_])((?:публичное\s+акционерное\s+общество|непубличное\s+акционерное\s+общество|общество\s+с\s+ограниченной\s+ответственностью|акционерное\s+общество|индивидуальный\s+предприниматель|международная\s+компания|ооо|ао|пао|нао|ип|нпд|филиал))(?![\p{L}\p{N}_])/iu;

  function cleanCandidate(source) {
    let candidate = source
      .split(stopAtDetails)[0]
      .replace(/^[\s:—-]+|[\s,;]+$/g, "")
      .replace(/\s+/g, " ")
      .trim();
    const bankIndex = candidate.search(/(?:северо-западный\s+)?банк|сбербанк/i);
    const closingQuoteIndex = Math.max(
      candidate.lastIndexOf('"'),
      candidate.lastIndexOf("»"),
      candidate.lastIndexOf("”"),
    );
    if (closingQuoteIndex >= 0 && bankIndex > closingQuoteIndex) {
      candidate = candidate.slice(0, closingQuoteIndex + 1).trimEnd();
    }
    return candidate;
  }

  function findEntity(source, preferLast = false) {
    const pattern = new RegExp(legalEntityStart.source, `${legalEntityStart.flags}g`);
    const matches = [...source.matchAll(pattern)];
    const match = matches[preferLast ? matches.length - 1 : 0];
    if (!match) return "";
    const start = match.index + match[0].length - match[1].length;
    return cleanCandidate(source.slice(start));
  }

  for (let index = fields.length - 1; index >= 0; index -= 1) {
    const field = fields[index];
    if (!/^(?:поставщик(?:\s*\(\s*исполнитель\s*\))?|арендодатель)$/i.test(field[1])) continue;

    const start = field.index + field[0].length;
    const end = fields[index + 1]?.index ?? text.length;
    const candidate = findEntity(text.slice(start, end));
    if (candidate) return candidate;
  }

  for (let index = fields.length - 1; index >= 0; index -= 1) {
    const field = fields[index];
    if (!/^получатель$/i.test(field[1])) continue;

    const start = field.index + field[0].length;
    const end = fields[index + 1]?.index ?? text.length;
    const section = text.slice(start, end);
    const candidate = findEntity(section);
    if (candidate) return candidate;

    const previousSection = text.slice(Math.max(0, field.index - 300), field.index);
    const previousCandidate = findEntity(previousSection, true);
    if (previousCandidate) return previousCandidate;
  }

  return "";
}

async function readPdf(file) {
  const pdfjsLib = await pdfjsPromise;
  if (!pdfjsLib) throw new Error("Не удалось загрузить обработчик PDF.");
  const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
  const pages = [];
  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const content = await page.getTextContent();
    let pageText = "";
    for (const item of content.items) {
      if (!("str" in item)) continue;
      pageText += item.str + (item.hasEOL ? "\n" : " ");
    }
    pages.push(pageText);
  }
  return pages.join("\n");
}

function appendText(parent, tagName, className, text) {
  const element = document.createElement(tagName);
  if (className) element.className = className;
  element.textContent = text;
  parent.appendChild(element);
  return element;
}

function makeLabel(parent, text, input) {
  const label = appendText(parent, "label", "", text);
  label.htmlFor = input.id;
  return label;
}

function createInvoice(file) {
  const invoice = {
    id: String(nextInvoiceId++),
    file,
    objectUrl: URL.createObjectURL(file),
    text: "",
    searchText: "",
    extractedName: "",
    resolvedName: "",
    legalNameEdited: false,
    periodEdited: false,
    manualFilename: false,
    confirmed: false,
    lookupStale: false,
    lookupData: null,
    page: document.createElement("article"),
    elements: {}
  };
  invoice.page.className = "invoice-slide";
  invoice.page.dataset.invoiceId = invoice.id;
  invoice.elements.preview = document.createElement("iframe");
  invoice.elements.preview.className = "invoice-pdf-preview";
  invoice.elements.preview.title = `Предпросмотр файла ${file.name}`;
  invoice.elements.preview.src = `${invoice.objectUrl}#toolbar=1&navpanes=0`;
  invoice.elements.preview.setAttribute("loading", "lazy");
  invoice.page.appendChild(invoice.elements.preview);

  const content = document.createElement("div");
  content.className = "invoice-slide-content";
  invoice.page.appendChild(content);
  const fileNamePreview = appendText(content, "h2", "invoice-file-name", file.name);
  fileNamePreview.title = file.name;
  invoice.elements.status = appendText(content, "p", "invoice-page-status", "Читаем PDF…");
  invoice.elements.legalEntitiesLink = appendText(
    content,
    "p",
    "invoice-page-status",
    ""
  );
  invoice.elements.legalEntitiesLink.hidden = true;
  if (legalEntitiesUrl) {
    const boldText = appendText(
      invoice.elements.legalEntitiesLink,
      "strong",
      "",
      ""
    );
    const link = appendText(
      boldText,
      "a",
      "",
      "Добавьте нового контрагента в таблицу самостоятельно :)"
    );
    link.href = legalEntitiesUrl;
    link.target = "_blank";
    link.rel = "noopener noreferrer";
  }

  const nameInput = document.createElement("input");
  nameInput.type = "text";
  nameInput.autocomplete = "off";
  nameInput.placeholder = "Например: ООО «Компания»";
  nameInput.id = `legal-name-${invoice.id}`;
  invoice.elements.legalName = nameInput;
  makeLabel(content, "Юридическое лицо в документе", nameInput);
  content.appendChild(nameInput);

  const periodInput = document.createElement("input");
  periodInput.type = "text";
  periodInput.autocomplete = "off";
  periodInput.placeholder = "16.11.2026-30.11.2026";
  periodInput.id = `invoice-period-${invoice.id}`;
  invoice.elements.period = periodInput;
  makeLabel(content, "Период, найденный в документе", periodInput);
  content.appendChild(periodInput);

  invoice.elements.lookupStatus = appendText(content, "p", "lookup-status", "");
  invoice.elements.lookupButton = appendText(content, "button", "primary-btn", "Найти размещения в Фо-Во");
  invoice.elements.lookupButton.type = "button";
  invoice.elements.lookupResults = document.createElement("section");
  invoice.elements.lookupResults.className = "lookup-results";
  invoice.elements.lookupResults.hidden = true;
  content.appendChild(invoice.elements.lookupResults);

  const filenameSection = document.createElement("section");
  filenameSection.className = "filename-section";
  content.appendChild(filenameSection);
  const filenameInput = document.createElement("input");
  filenameInput.type = "text";
  filenameInput.autocomplete = "off";
  filenameInput.id = `filename-input-${invoice.id}`;
  invoice.elements.filename = filenameInput;
  makeLabel(filenameSection, "Имя файла", filenameInput);
  filenameSection.appendChild(filenameInput);
  appendText(filenameSection, "p", "filename-extension", "Расширение .pdf будет добавлено автоматически.");
  appendText(filenameSection, "div", "filename-preview-label", "Предпросмотр");
  invoice.elements.filenamePreview = appendText(filenameSection, "div", "filename-preview", "");

  const bottomActions = document.createElement("div");
  bottomActions.className = "invoice-bottom-actions";
  const fileActions = document.createElement("div");
  fileActions.className = "invoice-file-actions";
  invoice.elements.confirmButton = appendText(fileActions, "button", "primary-btn", "Подтвердить имя");
  invoice.elements.confirmButton.type = "button";
  invoice.elements.downloadButton = appendText(fileActions, "button", "primary-btn", "Скачать файл");
  invoice.elements.downloadButton.type = "button";
  bottomActions.appendChild(fileActions);

  const pageNavigation = document.createElement("nav");
  pageNavigation.className = "invoice-page-navigation";
  pageNavigation.setAttribute("aria-label", "Навигация по счетам");
  invoice.elements.previousPage = appendText(pageNavigation, "button", "", "←");
  invoice.elements.previousPage.type = "button";
  invoice.elements.previousPage.setAttribute("aria-label", "Предыдущий счет");
  invoice.elements.pageNumbers = document.createElement("div");
  invoice.elements.pageNumbers.className = "invoice-page-numbers";
  pageNavigation.appendChild(invoice.elements.pageNumbers);
  invoice.elements.nextPage = appendText(pageNavigation, "button", "", "→");
  invoice.elements.nextPage.type = "button";
  invoice.elements.nextPage.setAttribute("aria-label", "Следующий счет");
  bottomActions.appendChild(pageNavigation);
  filenameSection.appendChild(bottomActions);

  nameInput.addEventListener("input", () => {
    invoice.legalNameEdited = true;
    invoice.confirmed = false;
    invoice.lookupStale = true;
    invoice.elements.lookupStatus.textContent =
      "Название изменено. Нажмите «Найти размещения в Фо-Во», чтобы обновить строки.";
    updateFilenamePreview(invoice);
  });
  periodInput.addEventListener("input", () => {
    invoice.periodEdited = true;
    invoice.confirmed = false;
    invoice.lookupStale = true;
    invoice.elements.lookupStatus.textContent =
      "Период изменен. Нажмите «Найти размещения в Фо-Во», чтобы обновить строки.";
    updateFilenamePreview(invoice);
  });
  filenameInput.addEventListener("input", () => {
    const safeValue = safeFilename(filenameInput.value);
    if (safeValue !== filenameInput.value) filenameInput.value = safeValue;
    invoice.manualFilename = true;
    invoice.confirmed = false;
    updateFilenamePreview(invoice);
  });
  invoice.elements.lookupButton.addEventListener("click", () => requestLookup(invoice));
  invoice.elements.previousPage.addEventListener("click", () => movePage(-1));
  invoice.elements.nextPage.addEventListener("click", () => movePage(1));
  invoice.elements.pageNumbers.addEventListener("click", handlePageNumberClick);
  invoice.elements.confirmButton.addEventListener("click", () => {
    invoice.confirmed = true;
    updateFilenamePreview(invoice);
  });
  invoice.elements.downloadButton.addEventListener("click", () => downloadInvoice(invoice));
  invoice.elements.filename.value = manualTemplate(invoice);
  updateFilenamePreview(invoice);
  return invoice;
}

function manualTemplate(invoice) {
  const period = formatPeriod(invoice.elements.period.value);
  return safeFilename(`ТЦ  (г. ) ${filenameSeparator}  ${filenameSeparator} ${period}_`);
}

function mallNameForDisplay(mall) {
  return mall
    .replace(/\s*\([^)]*\)/g, "")
    .replace(/^(?:тц|трц|трк|тд|тк|молл|твк|мтц|мтк|мц)\s*/i, "")
    .trim();
}

function selectedChoices(invoice) {
  if (!invoice.lookupData) return [];
  const selected = [];
  invoice.elements.lookupResults.querySelectorAll(".mall-choice").forEach((card) => {
    const checkbox = card.querySelector(".mall-choice-checkbox");
    const choiceInput = card.querySelector(".mall-choice-option-input:checked");
    if (!checkbox.checked || !choiceInput) return;
    const pair = invoice.lookupData.pairs[Number(card.dataset.pairIndex)];
    const choice = pair.choices[Number(choiceInput.value)];
    if (choice) selected.push({ pair, choice });
  });
  return selected;
}

function suggestedFilename(invoice) {
  const selected = selectedChoices(invoice);
  if (!selected.length) return "";
  const brands = [...new Set(selected.map(({ choice }) => choice.brand.trim()))];
  if (brands.length !== 1 || !brands[0]) return "";
  const period = formatPeriod(invoice.elements.period.value);
  if (!period) return "";
  const cities = new Set(selected.map(({ pair }) => normalizeBrandSearchText(pair.city)));
  const malls = selected.map(({ pair }) => mallNameForDisplay(pair.mall));
  const mallNames = cities.size === 1
    ? `ТЦ ${malls.join(", ")} (г. ${selected[0].pair.city})`
    : selected.map(({ pair }, index) => `ТЦ ${malls[index]} (г. ${pair.city})`).join(", ");
  return safeFilename(`${mallNames} ${filenameSeparator} ${brands[0]} ${filenameSeparator} ${period}_`);
}

function updateFilenamePreview(invoice) {
  const suggested = suggestedFilename(invoice);
  const selectionMessage = invoice.elements.lookupResults.querySelector(".selection-message");
  const selected = selectedChoices(invoice);
  const brands = [...new Set(selected.map(({ choice }) => choice.brand.trim()))];
  const invalidBrands = selected.length > 0 && (brands.length !== 1 || !brands[0]);
  if (!invoice.manualFilename) {
    invoice.elements.filename.value = suggested || manualTemplate(invoice);
  }
  if (selectionMessage) {
    selectionMessage.textContent = invalidBrands
      ? "Для одного имени выберите ТЦ с одним и тем же заполненным брендом или введите имя вручную."
      : (!formatPeriod(invoice.elements.period.value) && selected.length
        ? "Укажите период счета, чтобы сформировать имя."
        : "");
  }
  const baseName = invoice.elements.filename.value.trim().replace(/\.pdf$/i, "");
  const placeholder = manualTemplate(invoice).replace(/\.pdf$/i, "");
  const incompleteTemplate = !suggested && baseName === placeholder;
  const valid = Boolean(
    baseName &&
    !incompleteTemplate &&
    !(invalidBrands && !invoice.manualFilename) &&
    !(invoice.lookupStale && !invoice.manualFilename)
  );
  invoice.elements.filenamePreview.textContent = baseName ? `${baseName}.pdf` : "Введите имя файла.";
  invoice.elements.confirmButton.disabled = !valid || invoice.confirmed;
  invoice.elements.confirmButton.textContent = invoice.confirmed ? "Имя подтверждено" : "Подтвердить имя";
  invoice.elements.downloadButton.disabled = !invoice.confirmed || !valid;
  updateBatchDownloadStatus();
}

function renderMatches(invoice, data) {
  invoice.lookupData = data;
  const results = invoice.elements.lookupResults;
  results.replaceChildren();
  results.hidden = false;

  if (!data.legal_entity_found) {
    invoice.elements.status.textContent =
      "Поставщик не найден в таблице Контрагент. Введите название вручную.";
    invoice.elements.legalEntitiesLink.hidden = !legalEntitiesUrl;
    appendText(results, "p", "lookup-message", "Юридическое лицо не найдено в таблице. Проверьте название или заполните имя файла вручную.");
    setFilename(invoice, manualTemplate(invoice));
    return;
  }

  invoice.elements.status.textContent =
    `Контрагент найден: ${data.matched_name}.`;
  invoice.elements.legalEntitiesLink.hidden = true;
  const availablePairs = data.pairs
    .map((pair, pairIndex) => ({ pair, pairIndex }))
    .filter(({ pair }) => pair.choices.length > 0);
  if (!availablePairs.length) {
    appendText(results, "p", "lookup-message", "В Фо-Во нет доступных строк для найденных ТЦ. Заполните имя файла вручную.");
    setFilename(invoice, manualTemplate(invoice));
    return;
  }

  appendText(results, "p", "lookup-message", "Выберите один или несколько ТЦ.");
  const startDate = periodStartIso(invoice.elements.period.value);
  const autoSelections = availablePairs.map(({ pair }) => {
    const choiceIndex = autoSelectedChoiceIndex(invoice, pair, startDate);
    return {
      choiceIndex,
      compatibility: autoChoiceCompatibility(invoice, pair, choiceIndex, startDate)
    };
  });
  const bestCompatibility = Math.min(
    ...autoSelections.map(({ compatibility }) => compatibility)
  );

  availablePairs.forEach(({ pair, pairIndex }, availableIndex) => {
    const card = document.createElement("div");
    card.className = "mall-choice";
    card.dataset.pairIndex = String(pairIndex);
    const { choiceIndex: autoChoiceIndex, compatibility } =
      autoSelections[availableIndex];
    const brandMatchedChoices = pair.choices
      .map((choice, index) => ({ choice, index }))
      .filter(({ choice }) => brandAppearsInInvoice(invoice, choice.brand));
    const hasBrandMatch = brandMatchedChoices.length > 0;
    const autoChoice = autoChoiceIndex >= 0 ? pair.choices[autoChoiceIndex] : null;
    const choicesToShow = hasBrandMatch
      ? brandMatchedChoices
      : pair.choices.map((choice, index) => ({ choice, index }));
    const heading = document.createElement("label");
    heading.className = "mall-choice-heading";
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.className = "mall-choice-checkbox";
    checkbox.checked = availablePairs.length === 1 ||
      (Number.isFinite(bestCompatibility) && compatibility === bestCompatibility);
    appendText(
      heading,
      "span",
      "mall-choice-label",
      `ТЦ ${mallNameForDisplay(pair.mall)} (г. ${pair.city})`
    );
    heading.prepend(checkbox);
    card.appendChild(heading);

    let hint;
    if (autoChoice && hasBrandMatch && autoChoice.start_date_iso === startDate) {
      hint = "Бренд в счете и дата начала совпали. Вариант выбран автоматически:";
    } else if (autoChoice && hasBrandMatch) {
      hint = "Выбран вариант с брендом из счета, ближайший к дате начала:";
    } else if (autoChoice) {
      hint = "Бренд из счета среди строк не найден; выбрана строка с точной датой начала:";
    } else if (hasBrandMatch) {
      hint = "Бренд в счете найден, но период не позволяет выбрать строку автоматически.";
    } else if (startDate) {
      hint = "Строка с точной датой начала не найдена. Выберите вручную:";
    } else {
      hint = "Укажите период счета, чтобы выбрать строку автоматически.";
    }

    const choiceList = document.createElement("div");
    choiceList.className = "mall-choice-list";
    choiceList.setAttribute("role", "group");
    choiceList.setAttribute("aria-label", `Варианты для ТЦ ${mallNameForDisplay(pair.mall)}`);
    const selectedIndex = autoChoiceIndex >= 0
      ? autoChoiceIndex
      : choicesToShow[0]?.index;
    choicesToShow.forEach(({ choice, index }) => {
      const option = document.createElement("label");
      option.className = "mall-choice-option";
      const input = document.createElement("input");
      input.type = "radio";
      input.className = "mall-choice-option-input";
      input.name = `phovo-${invoice.id}-${pairIndex}`;
      input.value = String(index);
      input.checked = index === selectedIndex;
      const optionText = appendText(
        option,
        "span",
        "mall-choice-option-text",
        `Строка ${choice.row}: ${choice.af || "—"}`
      );
      input.setAttribute("aria-label", optionText.textContent);
      option.prepend(input);
      input.addEventListener("change", () => {
        invoice.confirmed = false;
        invoice.manualFilename = false;
        updateFilenamePreview(invoice);
      });
      choiceList.appendChild(option);
    });
    card.appendChild(choiceList);
    appendText(card, "p", "mall-choice-hint", hint);
    checkbox.addEventListener("change", () => {
      invoice.confirmed = false;
      invoice.manualFilename = false;
      updateFilenamePreview(invoice);
    });
    results.appendChild(card);
  });
  updateFilenamePreview(invoice);
}

function setFilename(invoice, value) {
  invoice.manualFilename = false;
  invoice.elements.filename.value = safeFilename(value);
  updateFilenamePreview(invoice);
}

async function processPdf(invoice) {
  try {
    invoice.text = await readPdf(invoice.file);
    invoice.searchText = normalizeBrandSearchText(invoice.text);
    invoice.extractedName = extractLegalName(invoice.text);
    if (!invoice.legalNameEdited) {
      invoice.elements.legalName.value = invoice.extractedName;
    }
    if (!invoice.periodEdited) {
      invoice.elements.period.value = formatPeriod(invoice.text);
    }
    if (!invoice.text.trim()) {
      invoice.elements.status.textContent =
        "Текст не извлечен (возможно, это скан). Заполните название и период вручную.";
    } else if (!invoice.extractedName) {
      invoice.elements.status.textContent =
        "Поле Поставщик/Арендодатель не найдено. Проверьте название и заполните его вручную.";
    } else {
      invoice.elements.status.textContent = "Документ прочитан; проверяем Контрагент и Фо-Во…";
    }
    updateFilenamePreview(invoice);
  } catch (error) {
    invoice.elements.status.textContent = `Не удалось прочитать PDF: ${error.message}`;
  }
}

async function submitInitialBatch(batch) {
  const documents = batch
    .filter((invoice) => invoice.extractedName)
    .map((invoice) => ({
      id: invoice.id,
      doc_name: invoice.extractedName,
      period_start: periodStartIso(invoice.elements.period.value)
    }));
  if (!documents.length) return;

  invoiceStatus.textContent = `Ищем данные для ${documents.length} из ${batch.length} счетов…`;
  try {
    const response = await fetch("/doc-name/lookup-batch", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ documents })
    });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "Не удалось выполнить поиск.");
    const resultsById = new Map(data.results.map((result) => [result.id, result]));
    for (const invoice of batch) {
      const result = resultsById.get(invoice.id);
      if (!result) continue;
      invoice.lookupData = result;
      invoice.resolvedName = result.matched_name || "";
      invoice.lookupStale = invoice.legalNameEdited || invoice.periodEdited;
      if (result.legal_entity_found && result.matched_name) {
        if (!invoice.legalNameEdited) {
          invoice.elements.legalName.value = result.matched_name;
        }
        renderMatches(invoice, result);
      } else {
        renderMatches(invoice, result);
      }
    }
    invoiceStatus.textContent = "";
  } catch (error) {
    for (const invoice of batch) {
      if (!invoice.extractedName) continue;
      invoice.elements.status.textContent =
        `Не удалось проверить таблицы: ${error.message}. Можно продолжить вручную.`;
    }
    invoiceStatus.textContent = "Не удалось выполнить поиск; Нажмите кнопку \"Найти размещения\".";
  }
}

async function addFiles(fileList) {
  if (processingFiles) {
    invoiceStatus.textContent = "Дождитесь завершения обработки выбранных PDF.";
    return;
  }
  const selectedFiles = Array.from(fileList);
  const validFiles = selectedFiles.filter((file) =>
    file.name.toLowerCase().endsWith(".pdf") || file.type === "application/pdf"
  );
  const invalidCount = selectedFiles.length - validFiles.length;
  if (!validFiles.length) {
    invoiceStatus.textContent = "Выберите хотя бы один PDF-файл.";
    return;
  }

  const batch = validFiles.map((file) => {
    const invoice = createInvoice(file);
    invoices.push(invoice);
    invoicePages.appendChild(invoice.page);
    return invoice;
  });
  currentPageIndex = invoices.length - batch.length;
  uploadInstructions.hidden = true;
  dropZone.classList.add("has-files");
  uploadPrompt.hidden = true;
  carousel.hidden = false;
  batchDownloads.hidden = false;
  renderCarousel();
  if (invalidCount) {
    invoiceStatus.textContent = `Файлов не в формате PDF пропущено: ${invalidCount}.`;
  } else {
    invoiceStatus.textContent = "";
  }

  processingFiles = true;
  addFilesButton.disabled = true;
  for (const invoice of batch) {
    await processPdf(invoice);
  }
  await submitInitialBatch(batch);
  if (invalidCount) {
    const skippedMessage = `Файлов не в формате PDF пропущено: ${invalidCount}.`;
    invoiceStatus.textContent = [invoiceStatus.textContent, skippedMessage]
      .filter(Boolean)
      .join(" ");
  }
  processingFiles = false;
  addFilesButton.disabled = false;
  renderCarousel();
}

function renderCarousel() {
  topPreviousPageButton.disabled = currentPageIndex <= 0;
  topNextPageButton.disabled = currentPageIndex >= invoices.length - 1;
  renderPageNumbers(topPageNumbers, currentPageIndex);
  invoices.forEach((invoice, index) => {
    invoice.page.hidden = index !== currentPageIndex;
    invoice.elements.previousPage.disabled = currentPageIndex <= 0;
    invoice.elements.nextPage.disabled = currentPageIndex >= invoices.length - 1;
    renderPageNumbers(invoice.elements.pageNumbers, index);
  });
  updateBatchDownloadStatus();
}

function pageNavigationItems(total, current) {
  if (total <= 7) return Array.from({ length: total }, (_, index) => index + 1);
  if (current <= 3) return [1, 2, 3, "ellipsis", total];
  if (current >= total - 2) {
    return [1, "ellipsis", total - 2, total - 1, total];
  }
  return [1, "ellipsis", current - 1, current, current + 1, "ellipsis", total];
}

function renderPageNumbers(pageNumbers, index) {
  pageNumbers.replaceChildren();
  pageNavigationItems(invoices.length, currentPageIndex + 1).forEach((item) => {
    if (item === "ellipsis") {
      appendText(pageNumbers, "span", "page-number-ellipsis", "…");
      return;
    }
    const button = appendText(pageNumbers, "button", "page-number", String(item));
    button.type = "button";
    button.dataset.pageIndex = String(item - 1);
    button.setAttribute("aria-label", `Страница ${item}`);
    if (index === currentPageIndex && item === currentPageIndex + 1) {
      button.setAttribute("aria-current", "page");
    }
  });
}

function handlePageNumberClick(event) {
  const pageButton = event.target.closest("[data-page-index]");
  if (!pageButton) return;
  currentPageIndex = Number(pageButton.dataset.pageIndex);
  renderCarousel();
}

function movePage(offset) {
  const nextIndex = currentPageIndex + offset;
  if (nextIndex < 0 || nextIndex >= invoices.length) return;
  currentPageIndex = nextIndex;
  renderCarousel();
}

async function requestLookup(invoice) {
  const docName = invoice.elements.legalName.value.trim();
  if (!docName) {
    invoice.elements.lookupStatus.textContent = "Введите юридическое лицо.";
    return;
  }
  const periodStart = periodStartIso(invoice.elements.period.value);
  const button = invoice.elements.lookupButton;
  button.disabled = true;
  invoice.elements.lookupStatus.textContent = "Ищем в таблицах…";
  try {
    let response;
    if (
      invoice.lookupData?.legal_entity_found &&
      docName === invoice.resolvedName
    ) {
      response = await fetch("/doc-name/phovo", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          pairs: invoice.lookupData.pairs.map(({ mall, city }) => ({ mall, city })),
          period_start: periodStart
        })
      });
    } else {
      response = await fetch("/doc-name/lookup", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ doc_name: docName, period_start: periodStart })
      });
    }
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "Не удалось выполнить поиск.");
    if (data.matched_name) {
      invoice.resolvedName = data.matched_name;
      invoice.elements.legalName.value = data.matched_name;
      invoice.legalNameEdited = false;
    }
    invoice.lookupData = data.legal_entity_found === undefined
      ? { ...invoice.lookupData, pairs: data.pairs }
      : data;
    invoice.lookupStale = false;
    invoice.confirmed = false;
    invoice.manualFilename = false;
    invoice.elements.lookupStatus.textContent = "";
    renderMatches(invoice, invoice.lookupData);
  } catch (error) {
    invoice.elements.lookupStatus.textContent = `Ошибка поиска: ${error.message}`;
  } finally {
    button.disabled = false;
  }
}

function confirmedInvoices() {
  return invoices.filter((invoice) => invoice.confirmed);
}

function updateBatchDownloadStatus() {
  if (!invoices.length) return;
  const confirmed = confirmedInvoices();
  confirmAllButton.disabled = !invoices.some(
    (invoice) => !invoice.elements.confirmButton.disabled
  );
  batchDownloadStatus.textContent = confirmed.length
    ? `Подтверждено файлов: ${confirmed.length} из ${invoices.length}.`
    : `Подтвердите имя хотя бы одного файла для скачивания.`;
  downloadAllButton.disabled = confirmed.length === 0;
}

confirmAllButton.addEventListener("click", () => {
  invoices.forEach((invoice) => {
    if (!invoice.elements.confirmButton.disabled) invoice.confirmed = true;
  });
  invoices.forEach(updateFilenamePreview);
});

function downloadInvoice(invoice) {
  if (!invoice.confirmed) return;
  const baseName = safeFilename(invoice.elements.filename.value.trim()).replace(/\.pdf$/i, "");
  if (!baseName) return;
  const link = document.createElement("a");
  link.href = invoice.objectUrl;
  link.download = `${baseName}.pdf`;
  document.body.appendChild(link);
  link.click();
  link.remove();
}

downloadAllButton.addEventListener("click", () => {
  confirmedInvoices().forEach(downloadInvoice);
});

uploadPrompt.addEventListener("click", () => fileInput.click());
uploadPrompt.addEventListener("keydown", (event) => {
  if (event.key === "Enter" || event.key === " ") {
    event.preventDefault();
    fileInput.click();
  }
});
fileInput.addEventListener("change", () => {
  addFiles(fileInput.files);
  fileInput.value = "";
});
addFilesButton.addEventListener("click", () => fileInput.click());
topPreviousPageButton.addEventListener("click", () => movePage(-1));
topNextPageButton.addEventListener("click", () => movePage(1));
topPageNumbers.addEventListener("click", handlePageNumberClick);
dropZone.addEventListener("dragover", (event) => {
  event.preventDefault();
  dropZone.classList.add("dragging");
});
dropZone.addEventListener("dragleave", (event) => {
  if (!dropZone.contains(event.relatedTarget)) dropZone.classList.remove("dragging");
});
dropZone.addEventListener("drop", (event) => {
  event.preventDefault();
  dropZone.classList.remove("dragging");
  addFiles(event.dataTransfer.files);
});

let touchStartX = null;
invoicePages.addEventListener("touchstart", (event) => {
  if (event.target.closest("button, input, select, iframe")) return;
  touchStartX = event.changedTouches[0].clientX;
}, { passive: true });
invoicePages.addEventListener("touchend", (event) => {
  if (touchStartX === null) return;
  const distance = event.changedTouches[0].clientX - touchStartX;
  touchStartX = null;
  if (Math.abs(distance) > 60) movePage(distance < 0 ? 1 : -1);
}, { passive: true });
