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
const invoiceStatus = document.getElementById("invoice-status");
const details = document.getElementById("invoice-details");
const legalNameInput = document.getElementById("legal-name");
const periodInput = document.getElementById("invoice-period");
const lookupButton = document.getElementById("lookup-button");
const lookupStatus = document.getElementById("lookup-status");
const lookupResults = document.getElementById("lookup-results");
const filenameSection = document.getElementById("filename-section");
const filenameInput = document.getElementById("filename-input");
const filenamePreview = document.getElementById("filename-preview");
const downloadButton = document.getElementById("download-button");

let invoiceFile = null;
let lookupData = null;
let lookupRequestId = 0;
let manualFilename = false;
let invoiceSearchText = "";
let manualLegalNameEdited = false;
let manualPeriodEdited = false;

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
    /за\s+период\s+с\s+(\d{1,2})\s+по\s+(\d{1,2})\s+([а-яё]+)\s+(\d{4})(?:\s*г\.?)?/i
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

function brandAppearsInInvoice(brand) {
  const normalizedBrand = normalizeBrandSearchText(brand);
  return Boolean(
    normalizedBrand &&
    (` ${invoiceSearchText} `).includes(` ${normalizedBrand} `)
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

function autoSelectedChoiceIndex(pair, startDate) {
  if (!startDate) return -1;
  const brandMatches = pair.choices
    .map((choice, index) =>
      brandAppearsInInvoice(choice.brand) ? { choice, index } : null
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

function autoChoiceCompatibility(pair, choiceIndex, startDate) {
  if (choiceIndex < 0 || !startDate) return Number.POSITIVE_INFINITY;
  const choice = pair.choices[choiceIndex];
  const exactDate = choice.start_date_iso === startDate;
  if (brandAppearsInInvoice(choice.brand)) return exactDate ? 0 : 1;
  return exactDate ? 2 : Number.POSITIVE_INFINITY;
}

function extractLegalName(text) {
  if (!text) return "";

  const fieldPattern =
    /(поставщик(?:\s*\(\s*исполнитель\s*\))?|арендодатель|получатель|покупатель|плательщик)(?=\s|:|$)\s*:?\s*/gi;
  const fields = [...text.matchAll(fieldPattern)];
  if (!fields.length) return "";
  const stopAtDetails =
    /(?:^|[\s,;])(?:инн|кпп|огрн|адрес|р\/с|расчетный\s+счет|бик|сч\.\s*№)(?=[\s:]|$)|,\s*\d{6}(?=[\s,]|$)/i;
  const legalEntityStart =
    /(?:^|[^\p{L}\p{N}_])((?:публичное\s+акционерное\s+общество|непубличное\s+акционерное\s+общество|общество\s+с\s+ограниченной\s+ответственностью|акционерное\s+общество|индивидуальный\s+предприниматель|международная\s+компания|ооо|ао|пао|нао|ип|нпд|филиал))(?![\p{L}\p{N}_])/iu;

  function cleanCandidate(source) {
    return source
      .split(stopAtDetails)[0]
      .replace(/^[\s:—-]+|[\s,;]+$/g, "")
      .trim();
  }

  function findEntity(source) {
    const match = source.match(legalEntityStart);
    if (!match) return "";
    const start = match.index + match[0].length - match[1].length;
    return cleanCandidate(source.slice(start).split(/[\r\n]/, 1)[0]);
  }

  for (let index = fields.length - 1; index >= 0; index -= 1) {
    const field = fields[index];
    if (/^(?:покупатель|плательщик|получатель)$/i.test(field[1])) continue;

    const start = field.index + field[0].length;
    const end = fields[index + 1]?.index ?? text.length;
    const section = text.slice(start, end);
    const candidate = findEntity(section) || cleanCandidate(section);
    if (candidate) return candidate;
  }

  for (let index = fields.length - 1; index >= 0; index -= 1) {
    const field = fields[index];
    if (!/^получатель$/i.test(field[1])) continue;

    const start = field.index + field[0].length;
    const end = fields[index + 1]?.index ?? text.length;
    const section = text.slice(start, end);
    const entityCandidate = findEntity(section);
    if (entityCandidate) return entityCandidate;

    const previousLine =
      text.slice(0, field.index).trimEnd().split(/[\r\n]/).pop() || "";
    const previousCandidate = findEntity(previousLine);
    if (previousCandidate) return previousCandidate;

    const candidate = cleanCandidate(section);
    if (candidate) return candidate;
  }

  return "";
}

async function readPdf(file) {
  const pdfjsLib = await pdfjsPromise;
  if (!pdfjsLib) throw new Error("Не удалось загрузить обработчик PDF. Можно ввести имя вручную.");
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

async function resolveLegalEntityName(docName) {
  const response = await fetch("/doc-name/resolve", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ doc_name: docName })
  });
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || "Не удалось проверить название.");
  return data;
}

function manualTemplate() {
  const period = formatPeriod(periodInput.value);
  return safeFilename(`ТЦ  (г. ) ${filenameSeparator}  ${filenameSeparator} ${period}_`);
}

function setFilename(value) {
  manualFilename = false;
  filenameInput.value = safeFilename(value);
  updateFilenamePreview();
}

function selectedChoices() {
  if (!lookupData) return [];
  const selected = [];
  lookupResults.querySelectorAll(".mall-choice").forEach((card) => {
    const checkbox = card.querySelector(".mall-choice-checkbox");
    const select = card.querySelector(".mall-choice-select");
    if (!checkbox.checked || !select.value) return;
    const pair = lookupData.pairs[Number(card.dataset.pairIndex)];
    const choice = pair.choices[Number(select.value)];
    if (choice) selected.push({ pair, choice });
  });
  return selected;
}

function mallNameForDisplay(mall) {
  return mall
    .replace(/\s*\([^)]*\)/g, "")
    .replace(/^(?:тц|трц|трк|тд|тк|молл|твк|мтц|мтк|мц)\s*/i, "")
    .trim();
}

function suggestedFilename() {
  const selected = selectedChoices();
  if (!selected.length) return "";
  const brands = [...new Set(selected.map(({ choice }) => choice.brand.trim()))];
  if (brands.length !== 1 || !brands[0]) return "";
  const period = formatPeriod(periodInput.value);
  if (!period) return "";
  const malls = selected.map(({ pair }) => {
    const mall = mallNameForDisplay(pair.mall);
    return `ТЦ ${mall} (г. ${pair.city})`;
  });
  return safeFilename(`${malls.join(", ")} ${filenameSeparator} ${brands[0]} ${filenameSeparator} ${period}_`);
}

function updateFilenamePreview() {
  const suggested = suggestedFilename();
  const selectionMessage = lookupResults.querySelector(".selection-message");
  const selected = selectedChoices();
  const brands = [...new Set(selected.map(({ choice }) => choice.brand.trim()))];
  const invalidBrands = selected.length > 0 && (brands.length !== 1 || !brands[0]);
  if (!manualFilename) {
    filenameInput.value = suggested || manualTemplate();
  }
  if (selectionMessage) {
    selectionMessage.textContent = invalidBrands
      ? "Для одного имени выберите ТЦ с одним и тем же заполненным брендом или введите имя вручную."
      : (!formatPeriod(periodInput.value) && selected.length
        ? "Укажите период счета, чтобы сформировать имя."
        : "");
  }
  const baseName = filenameInput.value.trim().replace(/\.pdf$/i, "");
  filenamePreview.textContent = baseName ? `${baseName}.pdf` : "Введите имя файла.";
  const placeholder = manualTemplate().replace(/\.pdf$/i, "");
  const incompleteTemplate = !suggested && baseName === placeholder;
  downloadButton.disabled =
    !invoiceFile || !baseName || incompleteTemplate || (invalidBrands && !manualFilename);
}

function appendText(parent, tagName, className, text) {
  const element = document.createElement(tagName);
  if (className) element.className = className;
  element.textContent = text;
  parent.appendChild(element);
  return element;
}

function renderMatches(data) {
  lookupData = data;
  lookupResults.replaceChildren();
  lookupResults.hidden = false;

  if (!data.legal_entity_found) {
    appendText(
      lookupResults,
      "p",
      "lookup-message",
      "Юридическое лицо не найдено в таблице. Заполните имя файла вручную."
    );
    setFilename(manualTemplate());
    return;
  }

  const availablePairs = data.pairs
    .map((pair, pairIndex) => ({ pair, pairIndex }))
    .filter(({ pair }) => pair.choices.length > 0);
  if (!availablePairs.length) {
    appendText(
      lookupResults,
      "p",
      "lookup-message",
      "В Фо-Во нет доступных строк для найденных ТЦ. Заполните имя файла вручную."
    );
    setFilename(manualTemplate());
    return;
  }

  appendText(
    lookupResults,
    "p",
    "lookup-message",
    `Выберите один или несколько ТЦ.`
  );

  const startDate = periodStartIso(periodInput.value);
  const autoSelections = availablePairs.map(({ pair }) => {
    const choiceIndex = autoSelectedChoiceIndex(pair, startDate);
    return {
      choiceIndex,
      compatibility: autoChoiceCompatibility(pair, choiceIndex, startDate)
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
      .filter(({ choice }) => brandAppearsInInvoice(choice.brand));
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
    heading.append(
      checkbox,
      document.createTextNode(` ТЦ ${mallNameForDisplay(pair.mall)} (г. ${pair.city})`)
    );
    card.appendChild(heading);

    let hint;
    if (
      autoChoice &&
      hasBrandMatch &&
      autoChoice.start_date_iso === periodStartIso(periodInput.value)
    ) {
      hint = "Бренд в счёте и дата начала совпали. Вариант выбран автоматически:";
    } else if (autoChoice && hasBrandMatch) {
      hint = "Выбран вариант с брендом из счёта, ближайший к дате начала:";
    } else if (autoChoice) {
      hint = "Бренд из счёта среди строк не найден; выбрана строка с точной датой начала:";
    } else if (hasBrandMatch) {
      hint = "Бренд в счёте найден, но период не позволяет выбрать строку автоматически.";
    } else if (periodStartIso(periodInput.value)) {
      hint = "Строка с точной датой начала не найдена. Выберите вручную:";
    } else {
      hint = "Укажите период счета, чтобы выбрать строку автоматически.";
    }

    const select = document.createElement("select");
    select.className = "mall-choice-select";
    select.size = Math.min(choicesToShow.length, 6);
    select.setAttribute("aria-label", `Варианты для ТЦ ${mallNameForDisplay(pair.mall)}`);
    choicesToShow.forEach(({ choice, index }) => {
      const option = document.createElement("option");
      option.value = String(index);
      option.textContent = `Строка ${choice.row}: ${choice.af || "—"}`;
      option.title = option.textContent;
      select.appendChild(option);
    });
    if (autoChoiceIndex >= 0) select.value = String(autoChoiceIndex);
    card.appendChild(select);
    const lineDetails = appendText(card, "p", "phovo-row-details", "");
    const updateLineDetails = () => {
      const selectedOption = select.options[select.selectedIndex];
      lineDetails.textContent = selectedOption ? selectedOption.textContent : "";
      select.title = lineDetails.textContent;
    };
    updateLineDetails();
    appendText(card, "p", "mall-choice-hint", hint);
    select.addEventListener("change", () => {
      updateLineDetails();
      manualFilename = false;
      updateFilenamePreview();
    });
    checkbox.addEventListener("change", () => {
      manualFilename = false;
      updateFilenamePreview();
    });
    lookupResults.appendChild(card);
  });

  updateFilenamePreview();
}

async function chooseFile(file) {
  if (!file) return;
  if (!file.name.toLowerCase().endsWith(".pdf") && file.type !== "application/pdf") {
    invoiceStatus.textContent = "Выберите PDF-файл.";
    return;
  }

  invoiceFile = file;
  lookupData = null;
  lookupRequestId += 1;
  lookupButton.disabled = false;
  manualFilename = false;
  manualLegalNameEdited = false;
  manualPeriodEdited = false;
  lookupResults.replaceChildren();
  lookupResults.hidden = true;
  lookupStatus.textContent = "";
  details.hidden = false;
  filenameSection.hidden = false;
  filenameInput.value = "";
  invoiceSearchText = "";
  updateFilenamePreview();

  try {
    const text = await readPdf(file);
    invoiceSearchText = normalizeBrandSearchText(text);
    const extractedName = extractLegalName(text);
    if (!manualLegalNameEdited) legalNameInput.value = "";
    if (!manualPeriodEdited) periodInput.value = formatPeriod(text);
    if (!text.trim()) {
      invoiceStatus.textContent =
        "Не удалось извлечь текст. Возможно, PDF является сканом; OCR не поддерживается. Заполните поле ЮрЛица вручную.";
    } else if (extractedName) {
      invoiceStatus.textContent = "Проверяем поставщика в таблице Контрагент…";
      try {
        const result = await resolveLegalEntityName(extractedName);
        if (result.legal_entity_found && result.matched_name) {
          if (!manualLegalNameEdited) legalNameInput.value = result.matched_name;
          invoiceStatus.textContent =
            `Файл «${file.name}» обработан. Для проверки передано только название поставщика, не PDF.`;
          if (
            !manualLegalNameEdited &&
            !manualPeriodEdited &&
            periodStartIso(periodInput.value)
          ) {
            await performLookup();
          } else if (!periodStartIso(periodInput.value)) {
            lookupStatus.textContent =
              "Период не найден в документе. Укажите его и нажмите «Найти размещения в Фо-Во».";
          } else {
            lookupStatus.textContent =
              "Данные изменены вручную. Нажмите «Найти размещения в Фо-Во».";
          }
        } else {
          invoiceStatus.textContent =
            "Поставщик из счета не найден в таблице Контрагент. Введите название вручную; PDF остается на вашем устройстве.";
        }
      } catch (error) {
        invoiceStatus.textContent =
          `Не удалось проверить поставщика в таблице: ${error.message}. Название можно ввести вручную.`;
      }
    } else {
      invoiceStatus.textContent =
        "В документе не найдено поле Поставщик/Арендодатель. Введите название вручную; PDF остается на вашем устройстве.";
    }
    setFilename(manualTemplate());
  } catch (error) {
    invoiceStatus.textContent = `Не удалось прочитать PDF: ${error.message}`;
    if (!manualLegalNameEdited) legalNameInput.value = "";
    if (!manualPeriodEdited) periodInput.value = "";
    invoiceSearchText = "";
    setFilename(manualTemplate());
  }
}

dropZone.addEventListener("click", () => fileInput.click());
dropZone.addEventListener("keydown", (event) => {
  if (event.key === "Enter" || event.key === " ") {
    event.preventDefault();
    fileInput.click();
  }
});
fileInput.addEventListener("change", () => chooseFile(fileInput.files[0]));
dropZone.addEventListener("dragover", (event) => {
  event.preventDefault();
  dropZone.classList.add("dragging");
});
dropZone.addEventListener("dragleave", () => dropZone.classList.remove("dragging"));
dropZone.addEventListener("drop", (event) => {
  event.preventDefault();
  dropZone.classList.remove("dragging");
  chooseFile(event.dataTransfer.files[0]);
});

async function performLookup() {
  if (!legalNameInput.value.trim()) {
    lookupStatus.textContent = "Введите юридическое лицо или заполните имя файла вручную.";
    return;
  }
  const requestId = ++lookupRequestId;
  const docName = legalNameInput.value.trim();
  const periodStart = periodStartIso(periodInput.value);
  lookupButton.disabled = true;
  lookupStatus.textContent = "Ищем в таблицах…";
  lookupResults.hidden = true;
  lookupResults.replaceChildren();
  lookupData = null;
  manualFilename = false;
  try {
    const response = await fetch("/doc-name/lookup", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        doc_name: docName,
        period_start: periodStart
      })
    });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "Не удалось выполнить поиск.");
    if (requestId !== lookupRequestId) return;
    lookupStatus.textContent = "";
    renderMatches(data);
  } catch (error) {
    if (requestId !== lookupRequestId) return;
    lookupStatus.textContent = `Ошибка поиска: ${error.message}`;
    lookupResults.hidden = true;
  } finally {
    if (requestId === lookupRequestId) lookupButton.disabled = false;
  }
}

lookupButton.addEventListener("click", performLookup);

function invalidateLookup() {
  const lookupPending = lookupButton.disabled;
  lookupRequestId += 1;
  lookupButton.disabled = false;
  if (lookupData || lookupPending) {
    lookupData = null;
    lookupResults.replaceChildren();
    lookupResults.hidden = true;
  }
  lookupStatus.textContent = "Данные изменились. Нажмите «Найти размещения в Фо-Во».";
  if (!manualFilename && !filenameSection.hidden) updateFilenamePreview();
}

legalNameInput.addEventListener("input", () => {
  manualLegalNameEdited = true;
  invalidateLookup();
});
periodInput.addEventListener("input", () => {
  manualPeriodEdited = true;
  invalidateLookup();
});
filenameInput.addEventListener("input", () => {
  const safeValue = safeFilename(filenameInput.value);
  if (safeValue !== filenameInput.value) filenameInput.value = safeValue;
  manualFilename = true;
  updateFilenamePreview();
});

downloadButton.addEventListener("click", () => {
  if (!invoiceFile || !filenameInput.value.trim()) return;
  const baseName = safeFilename(filenameInput.value.trim()).replace(/\.pdf$/i, "");
  if (!baseName) return;
  const url = URL.createObjectURL(invoiceFile);
  const link = document.createElement("a");
  link.href = url;
  link.download = `${baseName}.pdf`;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
});
