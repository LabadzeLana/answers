/* =========================================================
   პასუხების კონსტრუქტორი — მთავარი ლოგიკა
   ყველა ოპერაცია სრულდება მხოლოდ ბრაუზერში (სერვერის გარეშე)
   ========================================================= */

(() => {
  'use strict';

  // localStorage-ის გასაღებები
  const STORAGE_KEYS = {
    DATA: 'faq_builder_excel_data_v1',
    TONE: 'faq_builder_tone_v1',
    OVERRIDES: 'faq_builder_template_overrides_v1',
  };

  // სტანდარტული ფურცლებისა და სვეტების სახელები
  const SHEET_NAMES = {
    PRODUCTS: 'პროდუქტები',
    GENERAL: 'ზოგადი ინფორმაცია',
    TEMPLATES: 'შაბლონები',
  };

  const PRICE_COLUMNS = new Set(['ფასი', 'აქციის ფასი']);
  const LATIN_CHECK_COLUMNS = ['მასალა', 'კატეგორია', 'მარაგი'];
  const SPECIAL_FIELDS = new Set(['ყველა ვარიანტი', 'ხელმისაწვდომი ვარიანტები']);
  const KEYWORDS_COLUMN = 'საკვანძო სიტყვები';
  const STALE_DAYS = 7;

  // აპლიკაციის მდგომარეობა
  const state = {
    data: null, // ატვირთული და დამუშავებული Excel მონაცემები
    overrides: {}, // შეცვლილი შაბლონები: { [tplId]: { formal, informal } }
    tone: 'თქვენობით', // არჩეული ტონი: 'თქვენობით' ან 'შენობით'
    searchQuery: '',
    selectedProduct: null, // პროდუქტის სახელი
    selectedVariantIdx: null, // ვარიანტის ინდექსი პროდუქტის ვარიანტებში
    selectedTemplateIdx: null, // მთავარი არჩეული შაბლონის ინდექსი
    selectedTemplateIndices: [], // არჩეული შაბლონების ინდექსები (ერთი ან მეტი)
    recognizedSpans: [], // შეტყობინებაში ნაპოვნი სიტყვების პოზიციები
    recognitionMissing: { product: false, variant: false, question: false },
    showAllAnswers: false,
    currentUnknownSet: new Set(), // მიმდინარე პასუხში არსებული უცნობი {X} ველები
    editingTemplateIdx: null,
  };

  // DOM ელემენტები
  const el = {
    btnUploadNew: document.getElementById('btnUploadNew'),
    btnExportTemplates: document.getElementById('btnExportTemplates'),
    btnClearData: document.getElementById('btnClearData'),
    globalError: document.getElementById('globalError'),

    fileInput: document.getElementById('fileInput'),
    uploadCard: document.getElementById('uploadCard'),
    dropZone: document.getElementById('dropZone'),
    btnChooseFile: document.getElementById('btnChooseFile'),
    fileMetaInline: document.getElementById('fileMetaInline'),
    fileNameDisplay: document.getElementById('fileNameDisplay'),
    fileDateDisplay: document.getElementById('fileDateDisplay'),
    statProducts: document.getElementById('statProducts'),
    statVariants: document.getElementById('statVariants'),
    statTemplates: document.getElementById('statTemplates'),
    staleWarning: document.getElementById('staleWarning'),

    validationDetails: document.getElementById('validationDetails'),
    validationBadge: document.getElementById('validationBadge'),
    validationContent: document.getElementById('validationContent'),

    workspace: document.getElementById('workspace'),
    clientMsgInput: document.getElementById('clientMsgInput'),
    clientMsgBackdrop: document.getElementById('clientMsgBackdrop'),
    btnRecognize: document.getElementById('btnRecognize'),
    recognizeResult: document.getElementById('recognizeResult'),
    recognizeFound: document.getElementById('recognizeFound'),
    recognizeMissing: document.getElementById('recognizeMissing'),
    step1Card: document.getElementById('step1Card'),
    step2Card: document.getElementById('step2Card'),
    step3Card: document.getElementById('step3Card'),
    productSearch: document.getElementById('productSearch'),
    searchCount: document.getElementById('searchCount'),
    productList: document.getElementById('productList'),

    selectedProductLabel: document.getElementById('selectedProductLabel'),
    variantList: document.getElementById('variantList'),

    questionList: document.getElementById('questionList'),
    toneButtons: document.querySelectorAll('.segment-btn'),

    selectionSummary: document.getElementById('selectionSummary'),
    answerEmptyState: document.getElementById('answerEmptyState'),
    singleAnswerView: document.getElementById('singleAnswerView'),
    templateModifiedBadge: document.getElementById('templateModifiedBadge'),
    btnEditTemplate: document.getElementById('btnEditTemplate'),
    answerMissingWarning: document.getElementById('answerMissingWarning'),
    answerUnknownWarning: document.getElementById('answerUnknownWarning'),
    answerUnknownText: document.getElementById('answerUnknownText'),
    answerBoxWrap: document.getElementById('answerBoxWrap'),
    answerBackdrop: document.getElementById('answerBackdrop'),
    answerTextarea: document.getElementById('answerTextarea'),
    btnCopyAnswer: document.getElementById('btnCopyAnswer'),
    btnToggleAllAnswers: document.getElementById('btnToggleAllAnswers'),

    allAnswersSection: document.getElementById('allAnswersSection'),
    allAnswersContext: document.getElementById('allAnswersContext'),
    allAnswersList: document.getElementById('allAnswersList'),
    btnCloseAllAnswers: document.getElementById('btnCloseAllAnswers'),

    templateEditDialog: document.getElementById('templateEditDialog'),
    editTemplateQuestion: document.getElementById('editTemplateQuestion'),
    editFormalInput: document.getElementById('editFormalInput'),
    editInformalInput: document.getElementById('editInformalInput'),
    btnRevertTemplate: document.getElementById('btnRevertTemplate'),

    clearConfirmDialog: document.getElementById('clearConfirmDialog'),
  };

  /* =========================================================
     დამხმარე ფუნქციები
     ========================================================= */

  // სახელის ნორმალიზაცია: ზედმეტი ინტერვალების მოშორება
  function normalizeName(value) {
    if (value === null || value === undefined) return '';
    return String(value).trim().replace(/\s+/g, ' ');
  }

  // უჯრის მნიშვნელობის გასუფთავება (ახალი ხაზების შენარჩუნებით)
  function cleanCellText(value) {
    if (value === null || value === undefined) return '';
    return String(value).replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  }

  // რიცხვის ფორმატირება ფასისთვის: მთელი რიცხვი ან ორი ათწილადი
  function formatPriceNumber(num) {
    if (Math.abs(num - Math.round(num)) < 1e-9) {
      return String(Math.round(num));
    }
    return num.toFixed(2);
  }

  // ფასის ტექსტიდან რიცხვის ამოღება
  function parsePriceCell(rawValue) {
    if (rawValue === null || rawValue === undefined) {
      return { empty: true, numeric: null, formatted: '', wasTextConverted: false, original: '', invalid: false };
    }

    if (typeof rawValue === 'number' && Number.isFinite(rawValue)) {
      return {
        empty: false,
        numeric: rawValue,
        formatted: formatPriceNumber(rawValue),
        wasTextConverted: false,
        original: String(rawValue),
        invalid: false,
      };
    }

    const original = cleanCellText(rawValue);
    if (!original) {
      return { empty: true, numeric: null, formatted: '', wasTextConverted: false, original: '', invalid: false };
    }

    // მოვაშოროთ ვალუტის ნიშანი, სიტყვა „ლარი“ და ყველა ინტერვალი
    let cleaned = original
      .replace(/₾/g, '')
      .replace(/ლარი/gi, '')
      .replace(/[\s\u00A0\u202F]+/g, '');

    const hasComma = cleaned.includes(',');
    const hasDot = cleaned.includes('.');

    if (hasComma && hasDot) {
      // ბოლო სიმბოლო არის ათწილადის გამყოფი
      if (cleaned.lastIndexOf(',') > cleaned.lastIndexOf('.')) {
        cleaned = cleaned.replace(/\./g, '').replace(',', '.');
      } else {
        cleaned = cleaned.replace(/,/g, '');
      }
    } else if (hasComma) {
      // თუ ფორმატია 1,090 (ათასეულების გამყოფი), მოვაშოროთ მძიმე; სხვა შემთხვევაში ათწილადია
      if (/^\d{1,3}(,\d{3})+$/.test(cleaned)) {
        cleaned = cleaned.replace(/,/g, '');
      } else {
        cleaned = cleaned.replace(',', '.');
      }
    }

    if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
      const num = Number.parseFloat(cleaned);
      if (Number.isFinite(num)) {
        return {
          empty: false,
          numeric: num,
          formatted: formatPriceNumber(num),
          wasTextConverted: true,
          original,
          invalid: false,
        };
      }
    }

    // თუ რიცხვი ვერ ამოიცნო, ორიგინალს არ ვცვლით და ვნიშნავთ საეჭვოდ
    return {
      empty: false,
      numeric: null,
      formatted: original,
      wasTextConverted: false,
      original,
      invalid: true,
    };
  }

  // თარიღის ქართული ფორმატირება
  function formatDateKa(isoString) {
    const d = new Date(isoString);
    if (Number.isNaN(d.getTime())) return '';
    const pad = (n) => String(n).padStart(2, '0');
    return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  }

  // ვარიანტის აღწერა შეტყობინებებისთვის
  function getVariantLabel(row) {
    const prod = row['პროდუქტი'] || 'უსახელო პროდუქტი';
    const parts = [row['მასალა'], row['ზომა']].filter(Boolean);
    return parts.length ? `${prod} (${parts.join(', ')})` : prod;
  }

  // გლობალური შეცდომის ჩვენება/დამალვა
  function showGlobalError(message) {
    if (!message) {
      el.globalError.hidden = true;
      el.globalError.textContent = '';
      return;
    }
    el.globalError.textContent = message;
    el.globalError.hidden = false;
  }

  // ტექსტის კოპირება ბუფერში (ფოლბექით)
  async function copyToClipboard(text) {
    if (navigator.clipboard && window.isSecureContext) {
      await navigator.clipboard.writeText(text);
      return;
    }
    const tmp = document.createElement('textarea');
    tmp.value = text;
    tmp.style.position = 'fixed';
    tmp.style.opacity = '0';
    document.body.appendChild(tmp);
    tmp.select();
    document.execCommand('copy');
    tmp.remove();
  }

  // ღილაკზე „დაკოპირდა ✓“ სტატუსის დროებითი ჩვენება
  function flashCopied(button, defaultText = 'დააკოპირე') {
    button.textContent = 'დაკოპირდა ✓';
    button.classList.add('btn-copied');
    clearTimeout(button._copyTimer);
    button._copyTimer = setTimeout(() => {
      button.textContent = defaultText;
      button.classList.remove('btn-copied');
    }, 1800);
  }

  /* =========================================================
     Excel ფაილის წაკითხვა და დამუშავება
     ========================================================= */

  // ფურცლის პოვნა სახელით (ზედმეტი ინტერვალების უგულებელყოფით)
  function findSheetByName(workbook, targetName) {
    const normalizedTarget = normalizeName(targetName);
    const matchedName = workbook.SheetNames.find(
      (name) => normalizeName(name) === normalizedTarget
    );
    return matchedName ? workbook.Sheets[matchedName] : null;
  }

  // ფურცლის 2D მასივად წაკითხვა
  function sheetToRows(sheet) {
    return XLSX.utils.sheet_to_json(sheet, {
      header: 1,
      raw: true,
      defval: '',
      blankrows: false,
    });
  }

  function parseWorkbook(workbook, fileName) {
    const productsSheet = findSheetByName(workbook, SHEET_NAMES.PRODUCTS);
    const generalSheet = findSheetByName(workbook, SHEET_NAMES.GENERAL);
    const templatesSheet = findSheetByName(workbook, SHEET_NAMES.TEMPLATES);

    const missingSheets = [];
    if (!productsSheet) missingSheets.push(`„${SHEET_NAMES.PRODUCTS}“`);
    if (!generalSheet) missingSheets.push(`„${SHEET_NAMES.GENERAL}“`);
    if (!templatesSheet) missingSheets.push(`„${SHEET_NAMES.TEMPLATES}“`);

    if (missingSheets.length > 0) {
      throw new Error(`ფაილში ვერ მოიძებნა საჭირო ფურცლები: ${missingSheets.join(', ')}. გადაამოწმეთ ფურცლების სახელები.`);
    }

    // 1. პროდუქტების ფურცლის დამუშავება (დინამიკური სვეტები)
    const prodMatrix = sheetToRows(productsSheet);
    if (prodMatrix.length < 2) {
      throw new Error('ფურცელი „პროდუქტები“ ცარიელია.');
    }

    const rawProdHeaders = prodMatrix[0];
    const productColumns = [];
    const prodColMap = []; // { index, name }

    rawProdHeaders.forEach((h, idx) => {
      const name = normalizeName(h);
      if (name) {
        productColumns.push(name);
        prodColMap.push({ index: idx, name });
      }
    });

    const products = [];
    const priceConversions = []; // ტექსტად ჩაწერილი ფასები
    const invalidPrices = []; // არასწორი ფორმატის ფასები

    for (let r = 1; r < prodMatrix.length; r++) {
      const rawRow = prodMatrix[r];
      // ცარიელი ხაზების გამოტოვება
      const hasAnyValue = prodColMap.some(({ index }) => cleanCellText(rawRow[index]) !== '');
      if (!hasAnyValue) continue;

      const rowObj = {};
      const rowMeta = { excelRow: r + 1 };

      prodColMap.forEach(({ index, name }) => {
        const cellVal = rawRow[index];
        if (PRICE_COLUMNS.has(name)) {
          const parsed = parsePriceCell(cellVal);
          rowObj[name] = parsed.formatted;
          if (parsed.wasTextConverted) {
            priceConversions.push({
              rowIndex: products.length,
              column: name,
              original: parsed.original,
              formatted: parsed.formatted,
            });
          } else if (parsed.invalid) {
            invalidPrices.push({
              rowIndex: products.length,
              column: name,
              original: parsed.original,
            });
          }
        } else {
          rowObj[name] = cleanCellText(cellVal);
        }
      });

      rowObj._meta = rowMeta;
      products.push(rowObj);
    }

    // 2. ზოგადი ინფორმაციის ფურცლის დამუშავება
    const generalMatrix = sheetToRows(generalSheet);
    const generalInfo = {};
    if (generalMatrix.length >= 2) {
      const genHeaders = generalMatrix[0].map((h) => normalizeName(h));
      let keyCol = genHeaders.indexOf('ველი');
      let valCol = genHeaders.indexOf('მნიშვნელობა');
      if (keyCol === -1) keyCol = 0;
      if (valCol === -1) valCol = 1;

      for (let r = 1; r < generalMatrix.length; r++) {
        const row = generalMatrix[r];
        const key = normalizeName(row[keyCol]);
        if (!key) continue;
        generalInfo[key] = cleanCellText(row[valCol]);
      }
    }

    // 3. შაბლონების ფურცლის დამუშავება
    const tplMatrix = sheetToRows(templatesSheet);
    if (tplMatrix.length < 2) {
      throw new Error('ფურცელი „შაბლონები“ ცარიელია.');
    }

    const rawTplHeaders = tplMatrix[0];
    const templateColumns = [];
    const tplColMap = [];

    rawTplHeaders.forEach((h, idx) => {
      const name = normalizeName(h);
      if (name) {
        templateColumns.push(name);
        tplColMap.push({ index: idx, name });
      }
    });

    const templates = [];
    for (let r = 1; r < tplMatrix.length; r++) {
      const rawRow = tplMatrix[r];
      const hasAnyValue = tplColMap.some(({ index }) => cleanCellText(rawRow[index]) !== '');
      if (!hasAnyValue) continue;

      const tplObj = {};
      tplColMap.forEach(({ index, name }) => {
        tplObj[name] = cleanCellText(rawRow[index]);
      });

      const question = tplObj['კითხვა'] || `შაბლონი #${templates.length + 1}`;
      const id = tplObj['#'] ? `${tplObj['#']}__${question}` : `idx_${templates.length}__${question}`;

      templates.push({
        id,
        question,
        formal: tplObj['თქვენობით'] || '',
        informal: tplObj['შენობით'] || '',
        rawRow: tplObj, // ექსპორტისთვის ყველა სვეტის შესანარჩუნებლად
      });
    }

    return {
      fileName,
      uploadedAt: new Date().toISOString(),
      productColumns,
      products,
      generalInfo,
      templateColumns,
      templates,
      priceConversions,
      invalidPrices,
    };
  }

  /* =========================================================
     მონაცემების შემოწმება (ვალიდაცია)
     ========================================================= */

  function getEffectiveTemplateText(tpl, tone) {
    const ov = state.overrides[tpl.id];
    if (tone === 'თქვენობით') {
      return ov && typeof ov.formal === 'string' ? ov.formal : tpl.formal;
    }
    return ov && typeof ov.informal === 'string' ? ov.informal : tpl.informal;
  }

  function isTemplateModified(tpl) {
    const ov = state.overrides[tpl.id];
    if (!ov) return false;
    return (
      (typeof ov.formal === 'string' && ov.formal !== tpl.formal) ||
      (typeof ov.informal === 'string' && ov.informal !== tpl.informal)
    );
  }

  function runValidation(data) {
    const issues = {
      missingValues: [],
      convertedPrices: [],
      invalidPrices: [],
      latinWarnings: [],
      unexpectedStock: [],
      unknownPlaceholders: [],
    };

    // 1. გამოტოვებული ფასი ან სხვა მნიშვნელობა (აქციის ფასი არასავალდებულოა)
    data.products.forEach((row) => {
      const missingCols = [];
      data.productColumns.forEach((col) => {
        if (col === 'აქციის ფასი') return;
        if (!row[col]) {
          missingCols.push(col);
        }
      });
      if (missingCols.length > 0) {
        issues.missingValues.push({
          label: getVariantLabel(row),
          columns: missingCols,
        });
      }
    });

    // 2. ტექსტად ჩაწერილი ფასები, რომლებიც ავტომატურად გარდაიქმნა
    (data.priceConversions || []).forEach((conv) => {
      const row = data.products[conv.rowIndex];
      if (!row) return;
      issues.convertedPrices.push({
        label: getVariantLabel(row),
        column: conv.column,
        original: conv.original,
        formatted: conv.formatted,
      });
    });

    // არასწორი (არარიცხვითი) ფასები
    (data.invalidPrices || []).forEach((inv) => {
      const row = data.products[inv.rowIndex];
      if (!row) return;
      issues.invalidPrices.push({
        label: getVariantLabel(row),
        column: inv.column,
        original: inv.original,
      });
    });

    // 3. ლათინური ასოები ქართულ სვეტებში (მასალა, კატეგორია, მარაგი)
    LATIN_CHECK_COLUMNS.forEach((col) => {
      if (!data.productColumns.includes(col)) return;
      const values = data.products.map((r) => r[col]).filter(Boolean);
      const hasGeorgian = values.some((v) => /[ა-ჰ]/.test(v));
      if (!hasGeorgian) return;

      const latinItems = [];
      data.products.forEach((row) => {
        const val = row[col];
        if (val && /[A-Za-z]/.test(val)) {
          latinItems.push({ label: getVariantLabel(row), value: val });
        }
      });

      if (latinItems.length > 0) {
        issues.latinWarnings.push({
          column: col,
          items: latinItems,
        });
      }
    });

    // 4. მარაგის სვეტში არასტანდარტული მნიშვნელობები
    if (data.productColumns.includes('მარაგი')) {
      data.products.forEach((row) => {
        const stock = row['მარაგი'];
        if (stock && stock !== 'მარაგშია' && stock !== 'ამოიწურა') {
          issues.unexpectedStock.push({
            label: getVariantLabel(row),
            value: stock,
          });
        }
      });
    }

    // 5. შაბლონებში არსებული უცნობი {X} ველები
    const validFields = new Set([
      ...data.productColumns,
      ...Object.keys(data.generalInfo),
      ...SPECIAL_FIELDS,
    ]);

    data.templates.forEach((tpl) => {
      const foundUnknown = new Set();
      ['თქვენობით', 'შენობით'].forEach((tone) => {
        const text = getEffectiveTemplateText(tpl, tone);
        const matches = text.matchAll(/\{([^{}]+)\}/g);
        for (const m of matches) {
          const fieldName = normalizeName(m[1]);
          if (!validFields.has(fieldName)) {
            foundUnknown.add(`{${m[1]}}`);
          }
        }
      });
      if (foundUnknown.size > 0) {
        issues.unknownPlaceholders.push({
          question: tpl.question,
          fields: Array.from(foundUnknown),
        });
      }
    });

    return issues;
  }

  function renderValidation(data) {
    const issues = runValidation(data);
    const totalCount =
      issues.missingValues.length +
      issues.convertedPrices.length +
      issues.invalidPrices.length +
      issues.latinWarnings.reduce((sum, g) => sum + g.items.length, 0) +
      issues.unexpectedStock.length +
      issues.unknownPlaceholders.length;

    el.validationContent.replaceChildren();
    el.validationDetails.classList.remove('has-issues', 'is-clean');

    if (totalCount === 0) {
      el.validationDetails.classList.add('is-clean');
      el.validationBadge.className = 'validation-badge ok';
      el.validationBadge.textContent = '✓ მონაცემები წესრიგშია';

      const okP = document.createElement('p');
      okP.className = 'validation-ok-msg';
      okP.textContent = '✓ მონაცემები წესრიგშია';
      el.validationContent.appendChild(okP);
      return;
    }

    el.validationDetails.classList.add('has-issues');
    el.validationBadge.className = 'validation-badge warn';
    el.validationBadge.textContent = `ნაპოვნია ${totalCount} შენიშვნა`;

    // დამხმარე ჯგუფის შესაქმნელად
    function addGroup(title, items, options = {}) {
      const group = document.createElement('div');
      group.className = `validation-group${options.isError ? ' group-error' : ''}`;

      const h = document.createElement('p');
      h.className = 'validation-group-title';
      h.textContent = title;
      group.appendChild(h);

      if (options.note) {
        const note = document.createElement('p');
        note.className = 'validation-group-note';
        note.textContent = options.note;
        group.appendChild(note);
      }

      const ul = document.createElement('ul');
      ul.className = 'validation-list';
      items.forEach((itemNode) => {
        const li = document.createElement('li');
        li.appendChild(itemNode);
        ul.appendChild(li);
      });
      group.appendChild(ul);
      el.validationContent.appendChild(group);
    }

    // გამოტოვებული მნიშვნელობები
    if (issues.missingValues.length > 0) {
      const nodes = issues.missingValues.map((item) => {
        const frag = document.createDocumentFragment();
        const strong = document.createElement('strong');
        strong.textContent = item.label;
        frag.append(strong, ` — აკლია: ${item.columns.join(', ')}`);
        return frag;
      });
      addGroup(`⚠️ გამოტოვებული მნიშვნელობები (${issues.missingValues.length})`, nodes);
    }

    // ტექსტად ჩაწერილი ფასები
    if (issues.convertedPrices.length > 0) {
      const nodes = issues.convertedPrices.map((item) => {
        const frag = document.createDocumentFragment();
        const strong = document.createElement('strong');
        strong.textContent = item.label;
        frag.append(strong, ` — ${item.column}: „${item.original} → ${item.formatted}“`);
        return frag;
      });
      addGroup(`ℹ️ ტექსტად ჩაწერილი ფასები ავტომატურად გარდაიქმნა (${issues.convertedPrices.length})`, nodes);
    }

    // საეჭვო არარიცხვითი ფასები
    if (issues.invalidPrices.length > 0) {
      const nodes = issues.invalidPrices.map((item) => {
        const frag = document.createDocumentFragment();
        const strong = document.createElement('strong');
        strong.textContent = item.label;
        frag.append(strong, ` — ${item.column}: „${item.original}“ (რიცხვი ვერ ამოიცნო)`);
        return frag;
      });
      addGroup(`⛔ საეჭვო ფასის მნიშვნელობა (${issues.invalidPrices.length})`, nodes, { isError: true });
    }

    // ლათინური ასოები ქართულ სვეტებში
    issues.latinWarnings.forEach((warnGroup) => {
      const nodes = warnGroup.items.map((item) => {
        const frag = document.createDocumentFragment();
        const strong = document.createElement('strong');
        strong.textContent = item.label;
        frag.append(strong, ` — „${item.value}“`);
        return frag;
      });
      addGroup(
        `⚠️ ლათინური ასოები სვეტში „${warnGroup.column}“ (${warnGroup.items.length})`,
        nodes,
        {
          note: 'შესაძლოა ერთი და იგივე მასალა სხვადასხვა სახელით იყოს ჩაწერილი. გადაამოწმე Excel-ში.',
        }
      );
    });

    // არასტანდარტული მარაგი
    if (issues.unexpectedStock.length > 0) {
      const nodes = issues.unexpectedStock.map((item) => {
        const frag = document.createDocumentFragment();
        const strong = document.createElement('strong');
        strong.textContent = item.label;
        frag.append(strong, ` — „${item.value}“ (უნდა იყოს „მარაგშია“ ან „ამოიწურა“)`);
        return frag;
      });
      addGroup(`⚠️ მარაგის არასტანდარტული მნიშვნელობა (${issues.unexpectedStock.length})`, nodes);
    }

    // უცნობი {X} ველები შაბლონებში
    if (issues.unknownPlaceholders.length > 0) {
      const nodes = issues.unknownPlaceholders.map((item) => {
        const frag = document.createDocumentFragment();
        const strong = document.createElement('strong');
        strong.textContent = item.question;
        frag.append(strong, ` — არარსებული ველები: ${item.fields.join(', ')}`);
        return frag;
      });
      addGroup(`⛔ უცნობი ველები შაბლონებში (${issues.unknownPlaceholders.length})`, nodes, { isError: true });
    }
  }

  /* =========================================================
     შაბლონის გენერატორი
     ========================================================= */

  // ერთი ვარიანტის ფორმატირება სიისთვის
  function formatVariantBullet(row) {
    const descParts = [row['მასალა'], row['ზომა']].filter(Boolean);
    const desc = descParts.length ? descParts.join(', ') : 'ვარიანტი';

    const price = row['ფასი'];
    const promo = row['აქციის ფასი'];
    let missingPrice = false;
    let priceStr = '';

    if (promo && price) {
      priceStr = `${promo} ლარი (ნაცვლად ${price} ლარისა)`;
    } else if (promo) {
      priceStr = `${promo} ლარი`;
    } else if (price) {
      priceStr = `${price} ლარი`;
    } else {
      priceStr = '⚠️ [ფასი] არ არის მითითებული';
      missingPrice = true;
    }

    const outSuffix = row['მარაგი'] === 'ამოიწურა' ? ' (ამოიწურა)' : '';
    return {
      line: `• ${desc} — ${priceStr}${outSuffix}`,
      missingPrice,
    };
  }

  function renderTemplateText(templateText, selectedRow, productVariants) {
    // \n სიმბოლოებისა და რეალური ახალი ხაზების ნორმალიზაცია
    const normalizedTpl = String(templateText || '')
      .replace(/\\n/g, '\n')
      .replace(/\r\n/g, '\n');

    let hasMissing = false;
    const unknownFields = new Set();

    const rendered = normalizedTpl.replace(/\{([^{}]+)\}/g, (fullMatch, rawInner) => {
      const key = normalizeName(rawInner);

      // სპეციალური ველი: {ყველა ვარიანტი}
      if (key === 'ყველა ვარიანტი') {
        const lines = productVariants.map((v) => {
          const res = formatVariantBullet(v);
          if (res.missingPrice) hasMissing = true;
          return res.line;
        });
        return lines.join('\n');
      }

      // სპეციალური ველი: {ხელმისაწვდომი ვარიანტები}
      if (key === 'ხელმისაწვდომი ვარიანტები') {
        const available = productVariants.filter((v) => v['მარაგი'] === 'მარაგშია');
        if (available.length === 0) {
          return 'ამ მოდელის სხვა ვარიანტი ამჟამად მარაგში არ გვაქვს';
        }
        const lines = available.map((v) => {
          const res = formatVariantBullet(v);
          if (res.missingPrice) hasMissing = true;
          return res.line;
        });
        return lines.join('\n');
      }

      // ველი „პროდუქტების“ ფურცლიდან
      if (state.data.productColumns.includes(key)) {
        const val = selectedRow[key];
        if (!val) {
          hasMissing = true;
          return `⚠️ [${key}] არ არის მითითებული`;
        }
        return val;
      }

      // ველი „ზოგადი ინფორმაციის“ ფურცლიდან
      if (Object.prototype.hasOwnProperty.call(state.data.generalInfo, key)) {
        const val = state.data.generalInfo[key];
        if (!val) {
          hasMissing = true;
          return `⚠️ [${key}] არ არის მითითებული`;
        }
        return val;
      }

      // არარსებული ველი — ვტოვებთ {X}-ს წითელი მონიშვნისთვის
      unknownFields.add(fullMatch);
      return fullMatch;
    });

    return {
      text: rendered,
      hasMissing,
      unknownFields: Array.from(unknownFields),
    };
  }

  // ტექსტში ⚠️ და უცნობი {X} ფრაგმენტების უსაფრთხო DOM მონიშვნა
  function buildHighlightedFragment(text, unknownSet) {
    const frag = document.createDocumentFragment();
    const pattern = /(⚠️ \[[^\]]+\] არ არის მითითებული|\{[^{}]+\})/g;
    let lastIdx = 0;

    for (const match of text.matchAll(pattern)) {
      const token = match[0];
      const idx = match.index;

      if (idx > lastIdx) {
        frag.append(document.createTextNode(text.slice(lastIdx, idx)));
      }

      if (token.startsWith('⚠️')) {
        const span = document.createElement('span');
        span.className = 'hl-missing';
        span.textContent = token;
        frag.append(span);
      } else if (unknownSet.has(token)) {
        const span = document.createElement('span');
        span.className = 'hl-unknown';
        span.textContent = token;
        frag.append(span);
      } else {
        frag.append(document.createTextNode(token));
      }

      lastIdx = idx + token.length;
    }

    if (lastIdx < text.length) {
      frag.append(document.createTextNode(text.slice(lastIdx)));
    }

    // ბოლოში ცარიელი ხაზის სწორი სიმაღლისთვის
    if (text.endsWith('\n')) {
      frag.append(document.createTextNode('\n'));
    }

    return frag;
  }

  /* =========================================================
     კლიენტის შეტყობინების ამოცნობა (AI-ს გარეშე)
     ========================================================= */

  // ტექსტის დაყოფა სიტყვებად ზუსტი პოზიციების შენარჩუნებით
  function tokenizeText(text) {
    const tokens = [];
    const regex = /[\p{L}\p{N}]+/gu;
    for (const m of String(text || '').matchAll(regex)) {
      tokens.push({
        raw: m[0],
        lower: m[0].toLowerCase(),
        start: m.index,
        end: m.index + m[0].length,
      });
    }
    return tokens;
  }

  // რეგულარული გამოსახულების სიმბოლოების ეკრანირება
  function escapeRegex(str) {
    return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }

  // ქართული დაბოლოებების გათვალისწინებით სიტყვების შედარება (პირველი 5 ასო)
  function wordsMatchWithStem(msgWordLower, targetWordLower, options = {}) {
    if (!msgWordLower || !targetWordLower) return null;

    if (msgWordLower === targetWordLower) {
      return { quality: 3, commonLen: targetWordLower.length };
    }

    if (options.exactOnly) return null;

    if (options.excludePrefix && msgWordLower.startsWith(options.excludePrefix)) {
      return null;
    }

    // 5 ან მეტასოიანი სიტყვები: საკმარისია პირველი 5 ასოს დამთხვევა
    if (targetWordLower.length >= 5) {
      const prefix5 = targetWordLower.slice(0, 5);
      if (msgWordLower.startsWith(prefix5)) {
        let commonLen = 5;
        const maxLen = Math.min(msgWordLower.length, targetWordLower.length);
        while (commonLen < maxLen && msgWordLower[commonLen] === targetWordLower[commonLen]) {
          commonLen++;
        }
        return { quality: 2, commonLen };
      }

      // 5-ასოიანი ხმოვანზე დასრულებული ქართული სიტყვებისთვის (მაგ. პლედი→პლედს, აქცია→აქციის, მოვლა→მოვლის)
      if (targetWordLower.length === 5 && /[აიეოუ]$/.test(targetWordLower)) {
        const stem4 = targetWordLower.slice(0, 4);
        if (msgWordLower.startsWith(stem4) && msgWordLower.length >= 4 && msgWordLower.length <= 9) {
          return { quality: 1.5, commonLen: 4 };
        }
      }
      return null;
    }

    // 4-ასოიანი სიტყვები (მაგ. ზომა→ზომის, ფერი→ფერის, ფასი→ფასის, შალი→შალის)
    if (targetWordLower.length === 4) {
      if (msgWordLower.startsWith(targetWordLower) && msgWordLower.length <= 7) {
        return { quality: 2, commonLen: 4 };
      }
      if (/[აი]$/.test(targetWordLower)) {
        const stem3 = targetWordLower.slice(0, 3);
        if (msgWordLower.startsWith(stem3) && msgWordLower.length <= 7) {
          return { quality: 1.5, commonLen: 3 };
        }
      }
    }

    return null;
  }

  // განზომილების ფორმატის (მაგ. 140x200, 140×200, 140*200) პოვნა ტექსტში
  function extractDimensions(text) {
    const dims = [];
    const regex = /(\d+)\s*[x×х*\/\-]\s*(\d+)/gi;
    for (const m of String(text || '').matchAll(regex)) {
      dims.push({
        key: `${m[1]}x${m[2]}`,
        start: m.index,
        end: m.index + m[0].length,
      });
    }
    return dims;
  }

  // პროდუქტის ამოცნობა შეტყობინებიდან
  function recognizeProduct(msgText, msgTokens, uniqueProducts) {
    if (!uniqueProducts.length || !msgTokens.length) {
      return { product: null, spans: [] };
    }

    const msgLower = msgText.toLowerCase();

    // თითოეული სიტყვის სიხშირე პროდუქტებში (უნიკალურ სიტყვებს მეტი წონა აქვს)
    const wordDocFreq = new Map();
    const productTokensList = uniqueProducts.map((prod) => {
      const tokens = tokenizeText(prod.name);
      const uniqueWords = new Set(tokens.map((t) => (t.lower.length >= 5 ? t.lower.slice(0, 5) : t.lower)));
      uniqueWords.forEach((w) => {
        wordDocFreq.set(w, (wordDocFreq.get(w) || 0) + 1);
      });
      return tokens;
    });

    let bestProduct = null;
    let bestScore = 0;
    let bestSpans = [];

    uniqueProducts.forEach((prod, pIdx) => {
      const pTokens = productTokensList[pIdx];
      if (!pTokens.length) return;

      let score = 0;
      let matchedWordsCount = 0;
      const spans = [];

      pTokens.forEach((pt) => {
        let bestMatchForWord = null;
        let bestMsgTok = null;

        msgTokens.forEach((mt) => {
          const m = wordsMatchWithStem(mt.lower, pt.lower);
          if (m) {
            if (
              !bestMatchForWord ||
              m.quality > bestMatchForWord.quality ||
              (m.quality === bestMatchForWord.quality && m.commonLen > bestMatchForWord.commonLen)
            ) {
              bestMatchForWord = m;
              bestMsgTok = mt;
            }
          }
        });

        if (bestMatchForWord && bestMsgTok) {
          matchedWordsCount++;
          const key = pt.lower.length >= 5 ? pt.lower.slice(0, 5) : pt.lower;
          const freq = wordDocFreq.get(key) || 1;
          const idfWeight = 1 / freq;
          score += idfWeight * (bestMatchForWord.quality + bestMatchForWord.commonLen * 0.05);
          spans.push({ start: bestMsgTok.start, end: bestMsgTok.end });
        }
      });

      if (matchedWordsCount > 0) {
        // პროდუქტის სახელის სრულად ან მაღალი პროცენტით დამთხვევის ბონუსი
        score += (matchedWordsCount / pTokens.length) * 0.8;
        const prodNameLower = prod.name.toLowerCase();
        if (prodNameLower.length >= 4 && msgLower.includes(prodNameLower)) {
          score += 2;
        }

        if (score > bestScore) {
          bestScore = score;
          bestProduct = prod;
          bestSpans = spans;
        }
      }
    });

    return { product: bestProduct, spans: bestSpans };
  }

  // ვარიანტის (მასალა და ზომა) ამოცნობა არჩეული პროდუქტის ვარიანტებიდან
  function recognizeVariant(msgText, msgTokens, product) {
    if (!product || !product.variants.length || !msgTokens.length) {
      return { variantIdx: null, spans: [] };
    }

    const msgDims = extractDimensions(msgText);

    function matchFieldValue(fieldValue) {
      if (!fieldValue) return { matched: false, score: 0, spans: [] };

      const spans = [];
      let score = 0;

      // 1. განზომილებების შედარება (მაგ. 140x200)
      const valDims = extractDimensions(fieldValue);
      if (valDims.length > 0 && msgDims.length > 0) {
        valDims.forEach((vd) => {
          const hit = msgDims.find((md) => md.key === vd.key);
          if (hit) {
            score += 4;
            spans.push({ start: hit.start, end: hit.end });
          }
        });
      }

      // 2. სიტყვების შედარება (იგივე 5-ასოიანი წესით)
      const valTokens = tokenizeText(fieldValue);
      let matchedCount = 0;

      valTokens.forEach((vt) => {
        // განზომილების რიცხვები უკვე დაემთხვა თუ არა
        let bestMatch = null;
        let bestTok = null;
        msgTokens.forEach((mt) => {
          const m = wordsMatchWithStem(mt.lower, vt.lower);
          if (m) {
            if (
              !bestMatch ||
              m.quality > bestMatch.quality ||
              (m.quality === bestMatch.quality && m.commonLen > bestMatch.commonLen)
            ) {
              bestMatch = m;
              bestTok = mt;
            }
          }
        });

        if (bestMatch && bestTok) {
          matchedCount++;
          score += bestMatch.quality + bestMatch.commonLen * 0.05;
          spans.push({ start: bestTok.start, end: bestTok.end });
        }
      });

      if (valTokens.length > 0 && matchedCount > 0) {
        score += (matchedCount / valTokens.length) * 0.5;
      }

      return { matched: score > 0, score, spans };
    }

    let bestIdx = null;
    let bestScore = 0;
    let bestSpans = [];

    product.variants.forEach((variant, idx) => {
      const matRes = matchFieldValue(variant['მასალა']);
      const sizeRes = matchFieldValue(variant['ზომა']);

      if (!matRes.matched && !sizeRes.matched) return;

      let totalScore = matRes.score + sizeRes.score;
      // ორივეს (მასალა + ზომა) დამთხვევას უპირატესობა აქვს
      if (matRes.matched && sizeRes.matched) {
        totalScore += 3;
      }

      if (totalScore > bestScore) {
        bestScore = totalScore;
        bestIdx = idx;
        bestSpans = [...matRes.spans, ...sizeRes.spans];
      }
    });

    return { variantIdx: bestIdx, spans: bestSpans };
  }

  // შაბლონის „საკვანძო სიტყვები“ სვეტის დაყოფა მძიმით
  function parseTemplateKeywords(tpl) {
    const raw = tpl && tpl.rawRow ? tpl.rawRow[KEYWORDS_COLUMN] : '';
    if (!raw) return [];
    return String(raw)
      .split(',')
      .map((item) => normalizeName(item))
      .filter(Boolean);
  }

  // არის თუ არა შაბლონი ფასის კითხვა (პასუხების რიგისთვის)
  function isPriceQuestionTemplate(tpl) {
    const q = normalizeName(tpl && tpl.question).toLowerCase();
    return (q.includes('ფას') && !q.includes('ფასდაკლ')) || q.includes('ღირს');
  }

  // არის თუ არა შაბლონი „არის მარაგში?“
  function isInStockQuestionTemplate(tpl) {
    const q = normalizeName(tpl && tpl.question).toLowerCase().replace(/\?+$/, '').trim();
    return q === 'არის მარაგში';
  }

  // „ამოიწურა: ალტერნატივა“ შაბლონის ინდექსის პოვნა
  function findOutOfStockAlternativeIndex(templates) {
    const exactIdx = templates.findIndex(
      (tpl) => normalizeName(tpl.question).toLowerCase() === 'ამოიწურა: ალტერნატივა'
    );
    if (exactIdx !== -1) return exactIdx;

    return templates.findIndex((tpl) => {
      const q = normalizeName(tpl.question).toLowerCase();
      return q.includes('ამოიწურა') && q.includes('ალტერნატივ');
    });
  }

  // კითხვების ამოცნობა Excel-ის „შაბლონების“ ფურცლის „საკვანძო სიტყვები“ სვეტით
  function recognizeQuestions(msgText, msgTokens, templates, templateColumns, selectedVariant) {
    const hasKeywordsColumn = Array.isArray(templateColumns) && templateColumns.includes(KEYWORDS_COLUMN);
    if (!hasKeywordsColumn) {
      return {
        hasKeywordsColumn: false,
        matchedQuestions: [],
        templateIndices: [],
        spans: [],
      };
    }

    if (!templates.length || !msgText.trim()) {
      return {
        hasKeywordsColumn: true,
        matchedQuestions: [],
        templateIndices: [],
        spans: [],
      };
    }

    // 1. თითოეული შაბლონისთვის მოვძებნოთ ყველა დამთხვეული საკვანძო სიტყვა/ფრაზა
    const candidates = [];

    templates.forEach((tpl, tplIdx) => {
      const keywords = parseTemplateKeywords(tpl);
      if (!keywords.length) return;

      const hits = [];
      const matchedKeywordSet = new Set();

      keywords.forEach((kw) => {
        const kwLower = kw.toLowerCase();
        if (kwLower.includes(' ')) {
          // მრავალსიტყვიანი ფრაზა: შეტყობინებაში უნდა გვხვდებოდეს მთლიანად
          const parts = kwLower.split(/\s+/).map(escapeRegex);
          const phraseRegex = new RegExp(`(?<![\\p{L}\\p{N}])${parts.join('\\s+')}(?![\\p{L}\\p{N}])`, 'giu');
          for (const m of msgText.matchAll(phraseRegex)) {
            matchedKeywordSet.add(kwLower);
            hits.push({
              start: m.index,
              end: m.index + m[0].length,
              matchedText: m[0],
              kw,
            });
          }
        } else {
          // ერთსიტყვიანი საკვანძო სიტყვა: შეტყობინების სიტყვა უნდა იწყებოდეს მისით
          msgTokens.forEach((mt) => {
            if (mt.lower.startsWith(kwLower)) {
              matchedKeywordSet.add(kwLower);
              hits.push({
                start: mt.start,
                end: mt.end,
                matchedText: mt.raw,
                kw,
              });
            }
          });
        }
      });

      if (hits.length > 0) {
        candidates.push({
          tplIdx,
          matchCount: matchedKeywordSet.size,
          hits,
        });
      }
    });

    // 2. გადაფარული სიტყვის/ფრაზის კონფლიქტის გადაწყვეტა:
    // იგებს კითხვა, რომელსაც შეტყობინებაში მეტი საკვანძო სიტყვა ემთხვევა;
    // თანაბარ შემთხვევაში იგებს ის, რომელიც შაბლონებში უფრო ზემოთაა (ნაკლები tplIdx).
    const resolved = [];

    candidates.forEach((cand) => {
      const winningHits = cand.hits.filter((hit) => {
        const beatenByOther = candidates.some((other) => {
          if (other.tplIdx === cand.tplIdx) return false;
          const otherRanksHigher =
            other.matchCount > cand.matchCount ||
            (other.matchCount === cand.matchCount && other.tplIdx < cand.tplIdx);
          if (!otherRanksHigher) return false;
          return other.hits.some((oh) => oh.start < hit.end && hit.start < oh.end);
        });
        return !beatenByOther;
      });

      if (winningHits.length > 0) {
        const firstPos = Math.min(...winningHits.map((h) => h.start));
        const matchedWords = [];
        const seenWords = new Set();
        winningHits
          .slice()
          .sort((a, b) => a.start - b.start)
          .forEach((h) => {
            const key = h.matchedText.toLowerCase();
            if (!seenWords.has(key)) {
              seenWords.add(key);
              matchedWords.push(h.matchedText);
            }
          });

        resolved.push({
          tplIdx: cand.tplIdx,
          firstPos,
          matchedWords,
          spans: winningHits.map((h) => ({ start: h.start, end: h.end })),
        });
      }
    });

    // 3. თუ ამოცნობილი კითხვაა „არის მარაგში?“ და არჩეული ვარიანტი ამოწურულია,
    // ავტომატურად ჩანაცვლდეს შაბლონით „ამოიწურა: ალტერნატივა“
    const isOutOfStock = Boolean(selectedVariant && selectedVariant['მარაგი'] === 'ამოიწურა');
    const altTplIdx = isOutOfStock ? findOutOfStockAlternativeIndex(templates) : -1;

    if (isOutOfStock && altTplIdx !== -1) {
      resolved.forEach((item) => {
        if (isInStockQuestionTemplate(templates[item.tplIdx])) {
          item.tplIdx = altTplIdx;
        }
      });
    }

    // 4. დალაგება: ჯერ ფასის კითხვა, შემდეგ დანარჩენი შეტყობინებაში გამოჩენის რიგით
    resolved.sort((a, b) => {
      const aPrice = isPriceQuestionTemplate(templates[a.tplIdx]) ? 0 : 1;
      const bPrice = isPriceQuestionTemplate(templates[b.tplIdx]) ? 0 : 1;
      if (aPrice !== bPrice) return aPrice - bPrice;
      return a.firstPos - b.firstPos;
    });

    // დუბლიკატი შაბლონების გაერთიანება
    const mergedByTpl = new Map();
    const matchedQuestions = [];
    const spans = [];

    resolved.forEach((item) => {
      spans.push(...item.spans);
      if (mergedByTpl.has(item.tplIdx)) {
        const existing = mergedByTpl.get(item.tplIdx);
        item.matchedWords.forEach((w) => {
          if (!existing.matchedWords.some((ew) => ew.toLowerCase() === w.toLowerCase())) {
            existing.matchedWords.push(w);
          }
        });
      } else {
        const entry = {
          tplIdx: item.tplIdx,
          matchedWords: [...item.matchedWords],
        };
        mergedByTpl.set(item.tplIdx, entry);
        matchedQuestions.push(entry);
      }
    });

    return {
      hasKeywordsColumn: true,
      matchedQuestions,
      templateIndices: matchedQuestions.map((q) => q.tplIdx),
      spans,
    };
  }

  // განმეორებითი მისალმების („გამარჯობა!“) მოცილება მეორე და მომდევნო პასუხებიდან
  function combineRenderedAnswers(texts) {
    if (!texts.length) return '';
    if (texts.length === 1) return texts[0];

    const greetingPrefixRegex = /^\s*(?:[^\p{L}\p{N}\n]{0,4}\s*)?გამარჯობათ?[!.,:;\-–—]*[ \t]*(?:\n+)?/iu;
    let hasGreeting = greetingPrefixRegex.test(texts[0]);

    const cleaned = [texts[0]];
    for (let i = 1; i < texts.length; i++) {
      let part = texts[i];
      if (hasGreeting) {
        part = part.replace(greetingPrefixRegex, '');
      } else if (greetingPrefixRegex.test(part)) {
        hasGreeting = true;
      }
      if (part.trim()) {
        cleaned.push(part);
      }
    }

    return cleaned.join('\n\n');
  }

  // გადაფარული პოზიციების გაერთიანება და იასამნისფერი მონიშვნის DOM-ის აგება
  function buildClientMsgHighlightFragment(text, spans) {
    const frag = document.createDocumentFragment();
    if (!text) return frag;

    if (!spans || spans.length === 0) {
      frag.append(document.createTextNode(text));
      if (text.endsWith('\n')) frag.append(document.createTextNode('\n'));
      return frag;
    }

    const sorted = spans
      .filter((s) => s.start >= 0 && s.end > s.start && s.end <= text.length)
      .sort((a, b) => a.start - b.start || a.end - b.end);

    const merged = [];
    sorted.forEach((s) => {
      if (!merged.length || s.start > merged[merged.length - 1].end) {
        merged.push({ start: s.start, end: s.end });
      } else if (s.end > merged[merged.length - 1].end) {
        merged[merged.length - 1].end = s.end;
      }
    });

    let lastIdx = 0;
    merged.forEach((s) => {
      if (s.start > lastIdx) {
        frag.append(document.createTextNode(text.slice(lastIdx, s.start)));
      }
      const mark = document.createElement('span');
      mark.className = 'hl-recognized';
      mark.textContent = text.slice(s.start, s.end);
      frag.append(mark);
      lastIdx = s.end;
    });

    if (lastIdx < text.length) {
      frag.append(document.createTextNode(text.slice(lastIdx)));
    }
    if (text.endsWith('\n')) {
      frag.append(document.createTextNode('\n'));
    }

    return frag;
  }

  function syncClientMsgBackdrop() {
    const text = el.clientMsgInput.value;
    el.clientMsgBackdrop.replaceChildren(buildClientMsgHighlightFragment(text, state.recognizedSpans));
    el.clientMsgBackdrop.scrollTop = el.clientMsgInput.scrollTop;
    el.clientMsgBackdrop.scrollLeft = el.clientMsgInput.scrollLeft;
  }

  function updateStepAttentionHighlights() {
    el.step1Card.classList.toggle('step-needs-attention', state.recognitionMissing.product);
    el.step2Card.classList.toggle('step-needs-attention', state.recognitionMissing.variant);
    el.step3Card.classList.toggle('step-needs-attention', state.recognitionMissing.question);
  }

  function resetRecognitionUI() {
    state.recognizedSpans = [];
    state.recognitionMissing = { product: false, variant: false, question: false };
    el.clientMsgInput.value = '';
    el.clientMsgBackdrop.replaceChildren();
    el.recognizeResult.hidden = true;
    el.recognizeFound.hidden = true;
    el.recognizeFound.textContent = '';
    el.recognizeMissing.hidden = true;
    el.recognizeMissing.textContent = '';
    updateStepAttentionHighlights();
  }

  function runClientMessageRecognition() {
    if (!state.data) return;

    const msgText = el.clientMsgInput.value;
    if (!msgText.trim()) {
      state.recognizedSpans = [];
      state.recognitionMissing = { product: false, variant: false, question: false };
      el.recognizeResult.hidden = true;
      el.recognizeFound.hidden = true;
      el.recognizeMissing.hidden = true;
      syncClientMsgBackdrop();
      updateStepAttentionHighlights();
      el.clientMsgInput.focus();
      return;
    }

    const msgTokens = tokenizeText(msgText);
    const uniqueProducts = getUniqueProducts();

    // 1. პროდუქტი
    const prodRes = recognizeProduct(msgText, msgTokens, uniqueProducts);

    // 2. ვარიანტი (მასალა და ზომა)
    const varRes = recognizeVariant(msgText, msgTokens, prodRes.product);
    const selectedVariant =
      prodRes.product && varRes.variantIdx !== null
        ? prodRes.product.variants[varRes.variantIdx]
        : null;

    // 3. კითხვა (შეიძლება იყოს ერთი ან რამდენიმე)
    const qRes = recognizeQuestions(
      msgText,
      msgTokens,
      state.data.templates,
      state.data.templateColumns,
      selectedVariant
    );

    // მდგომარეობის განახლება
    state.selectedProduct = prodRes.product ? prodRes.product.name : null;
    state.selectedVariantIdx = varRes.variantIdx;
    state.selectedTemplateIndices = qRes.templateIndices;
    state.selectedTemplateIdx = qRes.templateIndices.length > 0 ? qRes.templateIndices[0] : null;

    // თუ ძებნის ველი ფილტრავს ნაპოვნ პროდუქტს, გავასუფთავოთ ძებნა რომ გამოჩნდეს
    if (prodRes.product && state.searchQuery.trim()) {
      const q = state.searchQuery.trim().toLowerCase();
      const visible =
        prodRes.product.name.toLowerCase().includes(q) ||
        prodRes.product.category.toLowerCase().includes(q);
      if (!visible) {
        state.searchQuery = '';
        el.productSearch.value = '';
      }
    }

    // თუ ყველაფერი იცნო, მარჯვენა პანელში მაშინვე ერთიანი პასუხი გამოჩნდეს
    if (prodRes.product && varRes.variantIdx !== null && qRes.templateIndices.length > 0) {
      state.showAllAnswers = false;
      el.btnToggleAllAnswers.setAttribute('aria-expanded', 'false');
    }

    // იასამნისფერი მონიშვნის პოზიციები შეტყობინებაში
    state.recognizedSpans = [...prodRes.spans, ...varRes.spans, ...qRes.spans];
    syncClientMsgBackdrop();

    // ნაპოვნი და ვერნაპოვნი ნაწილების სტატუსი
    const foundParts = [];
    const missingLabels = [];

    if (prodRes.product) {
      foundParts.push(prodRes.product.name);
      state.recognitionMissing.product = false;
    } else {
      missingLabels.push('პროდუქტი');
      state.recognitionMissing.product = true;
    }

    if (prodRes.product && varRes.variantIdx !== null) {
      const v = prodRes.product.variants[varRes.variantIdx];
      const vDesc = [v['მასალა'], v['ზომა']].filter(Boolean).join(', ');
      foundParts.push(vDesc || 'ვარიანტი');
      state.recognitionMissing.variant = false;
    } else {
      missingLabels.push('ვარიანტი');
      state.recognitionMissing.variant = true;
    }

    if (qRes.matchedQuestions.length > 0) {
      const qLabels = qRes.matchedQuestions.map((item) => {
        const qName = state.data.templates[item.tplIdx].question;
        const wordsText = item.matchedWords.join(', ');
        return wordsText ? `${qName} ← ${wordsText}` : qName;
      });
      foundParts.push(qLabels.join(' + '));
      state.recognitionMissing.question = false;
    } else {
      if (qRes.hasKeywordsColumn) {
        missingLabels.push('კითხვა');
      }
      state.recognitionMissing.question = true;
    }

    el.recognizeResult.hidden = false;

    if (foundParts.length > 0) {
      el.recognizeFound.textContent = `ვიცანი: ${foundParts.join(' · ')}`;
      el.recognizeFound.hidden = false;
    } else {
      el.recognizeFound.hidden = true;
      el.recognizeFound.textContent = '';
    }

    const missingMessages = [];
    if (missingLabels.length > 0) {
      missingMessages.push(`ვერ ვიცანი ${missingLabels.join(', ')}, აირჩიე ხელით`);
    }
    if (!qRes.hasKeywordsColumn) {
      missingMessages.push('საკვანძო სიტყვების სვეტი არ მოიძებნა, აირჩიე კითხვა ხელით');
    }

    if (missingMessages.length > 0) {
      el.recognizeMissing.textContent = missingMessages.join(' · ');
      el.recognizeMissing.hidden = false;
    } else {
      el.recognizeMissing.hidden = true;
      el.recognizeMissing.textContent = '';
    }

    updateStepAttentionHighlights();
    renderProductList();
    renderVariantList();
    renderQuestionList();
    renderAnswer();

    // არჩეული პროდუქტის ხილვად ზონაში გადაადგილება სიაში
    if (prodRes.product) {
      const selectedBtn = el.productList.querySelector('.product-item.selected');
      if (selectedBtn) {
        selectedBtn.scrollIntoView({ block: 'nearest' });
      }
    }
  }

  /* =========================================================
     ინტერფეისის რენდერი
     ========================================================= */

  function getUniqueProducts() {
    if (!state.data) return [];
    const map = new Map();
    state.data.products.forEach((row) => {
      const name = row['პროდუქტი'] || 'უსახელო პროდუქტი';
      if (!map.has(name)) {
        map.set(name, {
          name,
          category: row['კატეგორია'] || '',
          variants: [],
        });
      }
      map.get(name).variants.push(row);
    });
    return Array.from(map.values());
  }

  function getSelectedProductObj() {
    const all = getUniqueProducts();
    return all.find((p) => p.name === state.selectedProduct) || null;
  }

  function renderFileStatus() {
    if (!state.data) {
      el.uploadCard.hidden = false;
      el.fileMetaInline.hidden = true;
      el.btnUploadNew.textContent = 'ფაილის ატვირთვა';
      el.btnExportTemplates.hidden = true;
      el.btnClearData.hidden = true;
      el.staleWarning.hidden = true;
      el.validationDetails.hidden = true;
      el.workspace.hidden = true;
      return;
    }

    el.uploadCard.hidden = true;
    el.fileMetaInline.hidden = false;
    el.btnUploadNew.textContent = 'ახალი ფაილის ატვირთვა';
    el.btnExportTemplates.hidden = false;
    el.btnClearData.hidden = false;
    el.validationDetails.hidden = false;
    el.validationDetails.open = false; // საწყისად ჩაკეცილი
    el.workspace.hidden = false;

    const uniqueProducts = getUniqueProducts();
    el.fileNameDisplay.textContent = `📄 ${state.data.fileName}`;
    el.fileDateDisplay.textContent = `მონაცემები ატვირთულია: ${formatDateKa(state.data.uploadedAt)}`;
    el.statProducts.textContent = String(uniqueProducts.length);
    el.statVariants.textContent = String(state.data.products.length);
    el.statTemplates.textContent = String(state.data.templates.length);

    // 7 დღეზე მეტი გავიდა თუ არა
    const uploadedMs = new Date(state.data.uploadedAt).getTime();
    const daysPassed = (Date.now() - uploadedMs) / (1000 * 60 * 60 * 24);
    el.staleWarning.hidden = !(daysPassed > STALE_DAYS);

    renderValidation(state.data);
  }

  function renderProductList() {
    const allProducts = getUniqueProducts();
    const query = state.searchQuery.trim().toLowerCase();

    const filtered = query
      ? allProducts.filter(
          (p) =>
            p.name.toLowerCase().includes(query) ||
            p.category.toLowerCase().includes(query)
        )
      : allProducts;

    el.searchCount.textContent = `${filtered.length} / ${allProducts.length}`;
    el.productList.replaceChildren();

    if (filtered.length === 0) {
      const p = document.createElement('p');
      p.className = 'empty-state';
      p.textContent = 'ძებნის შედეგი არ მოიძებნა.';
      el.productList.appendChild(p);
      return;
    }

    filtered.forEach((prod) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `product-item${prod.name === state.selectedProduct ? ' selected' : ''}`;
      btn.setAttribute('role', 'option');
      btn.setAttribute('aria-selected', String(prod.name === state.selectedProduct));

      const nameEl = document.createElement('span');
      nameEl.className = 'product-item-name';
      nameEl.textContent = prod.name;

      const metaEl = document.createElement('span');
      metaEl.className = 'product-item-meta';

      const catEl = document.createElement('span');
      catEl.textContent = prod.category || 'კატეგორიის გარეშე';

      const countEl = document.createElement('span');
      countEl.textContent = `${prod.variants.length} ვარ.`;

      metaEl.append(catEl, countEl);
      btn.append(nameEl, metaEl);

      btn.addEventListener('click', () => {
        const hadVariant = state.selectedVariantIdx !== null;
        state.selectedProduct = prod.name;
        state.selectedVariantIdx = hadVariant ? 0 : null;
        state.recognitionMissing.product = false;
        if (state.selectedVariantIdx !== null) {
          state.recognitionMissing.variant = false;
        }
        updateStepAttentionHighlights();
        renderProductList();
        renderVariantList();
        renderAnswer();
        if (state.showAllAnswers) renderAllAnswers();
      });

      el.productList.appendChild(btn);
    });
  }

  function renderVariantList() {
    const prod = getSelectedProductObj();
    el.variantList.replaceChildren();

    if (!prod) {
      el.selectedProductLabel.textContent = '';
      el.selectedProductLabel.hidden = true;
      const p = document.createElement('p');
      p.className = 'empty-state';
      p.textContent = 'ვარიანტების სანახავად აირჩიეთ პროდუქტი ზემოთ.';
      el.variantList.appendChild(p);
      return;
    }

    el.selectedProductLabel.textContent = prod.name;
    el.selectedProductLabel.hidden = false;

    if (state.selectedVariantIdx !== null && state.selectedVariantIdx >= prod.variants.length) {
      state.selectedVariantIdx = 0;
    }

    prod.variants.forEach((variant, idx) => {
      const isSelected = idx === state.selectedVariantIdx;
      const isOutOfStock = variant['მარაგი'] === 'ამოიწურა';
      const hasPromo = Boolean(variant['აქციის ფასი']);
      const hasPrice = Boolean(variant['ფასი']);

      const card = document.createElement('button');
      card.type = 'button';
      card.className = `variant-card${isSelected ? ' selected' : ''}${isOutOfStock ? ' out-of-stock' : ''}`;
      card.setAttribute('aria-pressed', String(isSelected));

      const top = document.createElement('div');
      top.className = 'variant-top';

      const matEl = document.createElement('span');
      matEl.className = 'variant-material';
      matEl.textContent = variant['მასალა'] || 'მასალა მითითებული არ არის';
      top.appendChild(matEl);

      if (isOutOfStock) {
        const badge = document.createElement('span');
        badge.className = 'stock-badge-out';
        badge.textContent = 'ამოიწურა';
        top.appendChild(badge);
      }

      const sizeEl = document.createElement('span');
      sizeEl.className = 'variant-size';
      sizeEl.textContent = variant['ზომა'] || 'ზომა მითითებული არ არის';

      const priceRow = document.createElement('div');
      priceRow.className = 'variant-price-row';

      if (hasPromo && hasPrice) {
        const promoSpan = document.createElement('span');
        promoSpan.className = 'variant-price';
        promoSpan.textContent = `${variant['აქციის ფასი']} ₾`;

        const oldSpan = document.createElement('span');
        oldSpan.className = 'variant-price-old';
        oldSpan.textContent = `${variant['ფასი']} ₾`;

        priceRow.append(promoSpan, oldSpan);
      } else if (hasPrice) {
        const priceSpan = document.createElement('span');
        priceSpan.className = 'variant-price';
        priceSpan.textContent = `${variant['ფასი']} ₾`;
        priceRow.appendChild(priceSpan);
      } else if (hasPromo) {
        const promoSpan = document.createElement('span');
        promoSpan.className = 'variant-price';
        promoSpan.textContent = `${variant['აქციის ფასი']} ₾`;
        priceRow.appendChild(promoSpan);
      } else {
        const warnSpan = document.createElement('span');
        warnSpan.className = 'variant-price-missing';
        warnSpan.textContent = '⚠️ ფასი აკლია';
        priceRow.appendChild(warnSpan);
      }

      card.append(top, sizeEl, priceRow);

      card.addEventListener('click', () => {
        state.selectedVariantIdx = idx;
        state.recognitionMissing.variant = false;
        updateStepAttentionHighlights();
        renderVariantList();
        renderAnswer();
        if (state.showAllAnswers) renderAllAnswers();
      });

      el.variantList.appendChild(card);
    });
  }

  function renderQuestionList() {
    el.questionList.replaceChildren();
    if (!state.data || state.data.templates.length === 0) return;

    if (state.selectedTemplateIdx !== null && state.selectedTemplateIdx >= state.data.templates.length) {
      state.selectedTemplateIdx = 0;
    }
    state.selectedTemplateIndices = state.selectedTemplateIndices.filter(
      (i) => i >= 0 && i < state.data.templates.length
    );

    state.data.templates.forEach((tpl, idx) => {
      const isSelected = state.selectedTemplateIndices.includes(idx);
      const modified = isTemplateModified(tpl);

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `question-btn${isSelected ? ' selected' : ''}`;
      btn.setAttribute('aria-pressed', String(isSelected));

      const label = document.createElement('span');
      label.textContent = tpl.question;
      btn.appendChild(label);

      if (modified) {
        const badge = document.createElement('span');
        badge.className = 'badge-modified';
        badge.textContent = 'შეცვლილია';
        btn.appendChild(badge);
      }

      btn.addEventListener('click', () => {
        if (isSelected) {
          state.selectedTemplateIndices = state.selectedTemplateIndices.filter((i) => i !== idx);
          state.selectedTemplateIdx =
            state.selectedTemplateIndices.length > 0 ? state.selectedTemplateIndices[0] : null;
        } else {
          state.selectedTemplateIdx = idx;
          state.selectedTemplateIndices = [idx];
          state.recognitionMissing.question = false;
          updateStepAttentionHighlights();
        }
        renderQuestionList();
        renderAnswer();
      });

      el.questionList.appendChild(btn);
    });
  }

  function renderToneButtons() {
    el.toneButtons.forEach((btn) => {
      const isActive = btn.dataset.tone === state.tone;
      btn.setAttribute('aria-pressed', String(isActive));
    });
  }

  function syncAnswerBackdrop() {
    const text = el.answerTextarea.value;
    el.answerBackdrop.replaceChildren(buildHighlightedFragment(text, state.currentUnknownSet));
    el.answerBackdrop.scrollTop = el.answerTextarea.scrollTop;
    el.answerBackdrop.scrollLeft = el.answerTextarea.scrollLeft;
  }

  function renderSelectionSummary(prod, variant, selectedTemplates) {
    el.selectionSummary.replaceChildren();

    const parts = [];
    if (prod) parts.push(prod.name);
    if (variant) {
      const vDesc = [variant['მასალა'], variant['ზომა']].filter(Boolean).join(', ');
      parts.push(vDesc || 'ვარიანტი');
    }
    if (selectedTemplates && selectedTemplates.length > 0) {
      parts.push(selectedTemplates.map((t) => t.question).join(' + '));
    }

    if (parts.length === 0) {
      const ph = document.createElement('span');
      ph.className = 'summary-placeholder';
      ph.textContent = 'არჩევანი არ არის გაკეთებული';
      el.selectionSummary.appendChild(ph);
      return;
    }

    parts.forEach((text, i) => {
      if (i > 0) {
        const sep = document.createElement('span');
        sep.className = 'summary-sep';
        sep.setAttribute('aria-hidden', 'true');
        sep.textContent = '·';
        el.selectionSummary.appendChild(sep);
      }
      const chip = document.createElement('span');
      chip.className = 'summary-chip';
      chip.textContent = text;
      el.selectionSummary.appendChild(chip);
    });
  }

  function renderAnswer() {
    const prod = getSelectedProductObj();
    const variant = prod && state.selectedVariantIdx !== null ? prod.variants[state.selectedVariantIdx] : null;
    const selectedTemplates = state.data
      ? state.selectedTemplateIndices
          .map((idx) => state.data.templates[idx])
          .filter(Boolean)
      : [];

    renderSelectionSummary(prod, variant, selectedTemplates);

    // სანამ პროდუქტი, ვარიანტი და კითხვა არჩეული არ არის — ვაჩვენებთ მშვიდ მინიშნებას
    if (!prod || !variant || selectedTemplates.length === 0) {
      el.answerEmptyState.hidden = false;
      el.singleAnswerView.hidden = true;
      el.allAnswersSection.hidden = true;
      el.answerTextarea.value = '';
      el.answerBackdrop.replaceChildren();
      el.btnCopyAnswer.disabled = true;
      el.btnEditTemplate.hidden = true;
      el.templateModifiedBadge.hidden = true;
      el.answerMissingWarning.hidden = true;
      el.answerUnknownWarning.hidden = true;
      el.answerBoxWrap.classList.remove('has-missing', 'has-unknown');
      return;
    }

    el.answerEmptyState.hidden = true;

    const results = selectedTemplates.map((tpl) => {
      const tplText = getEffectiveTemplateText(tpl, state.tone);
      return renderTemplateText(tplText, variant, prod.variants);
    });

    const combinedText = combineRenderedAnswers(results.map((r) => r.text));
    const combinedHasMissing = results.some((r) => r.hasMissing);
    const combinedUnknownFields = Array.from(new Set(results.flatMap((r) => r.unknownFields)));

    state.currentUnknownSet = new Set(combinedUnknownFields);

    el.answerTextarea.value = combinedText;
    el.btnCopyAnswer.disabled = false;
    el.btnEditTemplate.hidden = selectedTemplates.length !== 1;
    el.templateModifiedBadge.hidden = !selectedTemplates.some((tpl) => isTemplateModified(tpl));

    el.answerMissingWarning.hidden = !combinedHasMissing;
    el.answerBoxWrap.classList.toggle('has-missing', combinedHasMissing);

    if (combinedUnknownFields.length > 0) {
      el.answerUnknownText.textContent = `შაბლონში ნაპოვნია არარსებული ველები: ${combinedUnknownFields.join(', ')}`;
      el.answerUnknownWarning.hidden = false;
      el.answerBoxWrap.classList.add('has-unknown');
    } else {
      el.answerUnknownWarning.hidden = true;
      el.answerBoxWrap.classList.remove('has-unknown');
    }

    syncAnswerBackdrop();

    // თუ „ყველა პასუხის გადახედვა“ ჩართულია, მარჯვენა სვეტში ვაჩვენებთ სიას
    el.singleAnswerView.hidden = state.showAllAnswers;
    el.allAnswersSection.hidden = !state.showAllAnswers;
  }

  function renderAllAnswers() {
    const prod = getSelectedProductObj();
    el.allAnswersList.replaceChildren();

    if (!prod || state.selectedVariantIdx === null || !state.data) {
      el.allAnswersSection.hidden = true;
      return;
    }

    const variant = prod.variants[state.selectedVariantIdx];
    el.allAnswersContext.textContent = `${getVariantLabel(variant)} • ${state.tone}`;

    state.data.templates.forEach((tpl, idx) => {
      const tplText = getEffectiveTemplateText(tpl, state.tone);
      const res = renderTemplateText(tplText, variant, prod.variants);
      const unknownSet = new Set(res.unknownFields);

      const card = document.createElement('article');
      card.className = `preview-item${res.hasMissing ? ' has-missing' : ''}${res.unknownFields.length ? ' has-unknown' : ''}`;

      const header = document.createElement('div');
      header.className = 'preview-item-header';

      const title = document.createElement('div');
      title.className = 'preview-item-title';
      title.textContent = tpl.question;

      if (res.hasMissing) {
        const warnTag = document.createElement('span');
        warnTag.className = 'variant-price-missing';
        warnTag.textContent = '⚠️ გამოტოვებული ველი';
        title.appendChild(warnTag);
      }

      if (res.unknownFields.length > 0) {
        const errTag = document.createElement('span');
        errTag.className = 'hl-unknown';
        errTag.style.padding = '2px 8px';
        errTag.style.fontSize = '0.78rem';
        errTag.textContent = `უცნობი: ${res.unknownFields.join(', ')}`;
        title.appendChild(errTag);
      }

      if (isTemplateModified(tpl)) {
        const modTag = document.createElement('span');
        modTag.className = 'badge-modified';
        modTag.textContent = 'შეცვლილია';
        title.appendChild(modTag);
      }

      const actions = document.createElement('div');
      actions.style.display = 'flex';
      actions.style.gap = '8px';

      const editBtn = document.createElement('button');
      editBtn.type = 'button';
      editBtn.className = 'btn btn-secondary btn-sm';
      editBtn.textContent = 'შაბლონის შეცვლა';
      editBtn.addEventListener('click', () => openTemplateEditor(idx));

      const copyBtn = document.createElement('button');
      copyBtn.type = 'button';
      copyBtn.className = 'btn btn-primary btn-sm';
      copyBtn.textContent = 'დააკოპირე';
      copyBtn.addEventListener('click', async () => {
        try {
          await copyToClipboard(res.text);
          flashCopied(copyBtn);
        } catch {
          showGlobalError('კოპირება ვერ მოხერხდა.');
        }
      });

      actions.append(editBtn, copyBtn);
      header.append(title, actions);

      const body = document.createElement('p');
      body.className = 'preview-item-body';
      body.appendChild(buildHighlightedFragment(res.text, unknownSet));

      card.append(header, body);
      el.allAnswersList.appendChild(card);
    });
  }

  /* =========================================================
     შაბლონის რედაქტირება და ექსპორტი
     ========================================================= */

  function openTemplateEditor(tplIdx) {
    if (!state.data || tplIdx === null || !state.data.templates[tplIdx]) return;
    const tpl = state.data.templates[tplIdx];
    state.editingTemplateIdx = tplIdx;

    el.editTemplateQuestion.textContent = `კითხვა: ${tpl.question}`;
    el.editFormalInput.value = getEffectiveTemplateText(tpl, 'თქვენობით');
    el.editInformalInput.value = getEffectiveTemplateText(tpl, 'შენობით');
    el.btnRevertTemplate.hidden = !isTemplateModified(tpl);

    el.templateEditDialog.showModal();
  }

  function exportTemplatesToXlsx() {
    if (!state.data || !state.data.templates.length) return;

    const headers = state.data.templateColumns.length
      ? state.data.templateColumns
      : ['#', 'კითხვა', 'თქვენობით', 'შენობით', 'საჭირო ველები'];

    const rows = [headers];
    state.data.templates.forEach((tpl) => {
      const rowValues = headers.map((col) => {
        if (col === 'თქვენობით') return getEffectiveTemplateText(tpl, 'თქვენობით');
        if (col === 'შენობით') return getEffectiveTemplateText(tpl, 'შენობით');
        return tpl.rawRow && tpl.rawRow[col] !== undefined ? tpl.rawRow[col] : '';
      });
      rows.push(rowValues);
    });

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, SHEET_NAMES.TEMPLATES);
    XLSX.writeFile(wb, 'შაბლონები.xlsx');
  }

  /* =========================================================
     localStorage-ში შენახვა და ჩატვირთვა
     ========================================================= */

  function saveToStorage() {
    try {
      if (state.data) {
        localStorage.setItem(STORAGE_KEYS.DATA, JSON.stringify(state.data));
      } else {
        localStorage.removeItem(STORAGE_KEYS.DATA);
      }
      localStorage.setItem(STORAGE_KEYS.OVERRIDES, JSON.stringify(state.overrides));
      localStorage.setItem(STORAGE_KEYS.TONE, state.tone);
    } catch {
      showGlobalError('მონაცემების ბრაუზერში შენახვა ვერ მოხერხდა (შესაძლოა მეხსიერება სავსეა).');
    }
  }

  function loadFromStorage() {
    try {
      const savedTone = localStorage.getItem(STORAGE_KEYS.TONE);
      if (savedTone === 'თქვენობით' || savedTone === 'შენობით') {
        state.tone = savedTone;
      }

      const savedOverrides = localStorage.getItem(STORAGE_KEYS.OVERRIDES);
      if (savedOverrides) {
        state.overrides = JSON.parse(savedOverrides) || {};
      }

      const savedData = localStorage.getItem(STORAGE_KEYS.DATA);
      if (savedData) {
        state.data = JSON.parse(savedData);
      }
    } catch {
      state.data = null;
      state.overrides = {};
    }
  }

  function initializeAfterDataLoad() {
    state.searchQuery = '';
    el.productSearch.value = '';
    state.selectedProduct = null;
    state.selectedVariantIdx = null;
    state.selectedTemplateIdx = null;
    state.selectedTemplateIndices = [];
    state.showAllAnswers = false;
    el.allAnswersSection.hidden = true;
    el.btnToggleAllAnswers.setAttribute('aria-expanded', 'false');
    resetRecognitionUI();

    renderFileStatus();
    renderToneButtons();
    renderProductList();
    renderVariantList();
    renderQuestionList();
    renderAnswer();
  }

  /* =========================================================
     ფაილის ატვირთვის დამუშავება
     ========================================================= */

  function handleFile(file) {
    if (!file) return;
    showGlobalError('');

    const ext = file.name.toLowerCase();
    if (!ext.endsWith('.xlsx') && !ext.endsWith('.xls')) {
      showGlobalError('გთხოვთ აირჩიოთ Excel ფაილი (.xlsx).');
      return;
    }

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const bytes = new Uint8Array(event.target.result);
        const workbook = XLSX.read(bytes, { type: 'array' });
        const parsed = parseWorkbook(workbook, file.name);
        state.data = parsed;
        saveToStorage();
        initializeAfterDataLoad();
      } catch (err) {
        showGlobalError(err.message || 'ფაილის წაკითხვა ვერ მოხერხდა. გადაამოწმეთ Excel ფაილის სტრუქტურა.');
      }
    };
    reader.onerror = () => {
      showGlobalError('ფაილის წაკითხვისას მოხდა შეცდომა.');
    };
    reader.readAsArrayBuffer(file);
  }

  /* =========================================================
     მოვლენების მიბმა
     ========================================================= */

  function bindEvents() {
    // ფაილის არჩევა ღილაკით და Drag & Drop-ით
    el.btnChooseFile.addEventListener('click', (e) => {
      e.stopPropagation();
      el.fileInput.click();
    });

    el.dropZone.addEventListener('click', () => el.fileInput.click());
    el.dropZone.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        el.fileInput.click();
      }
    });

    el.btnUploadNew.addEventListener('click', () => el.fileInput.click());

    el.fileInput.addEventListener('change', () => {
      const file = el.fileInput.files && el.fileInput.files[0];
      if (file) handleFile(file);
      el.fileInput.value = '';
    });

    ['dragenter', 'dragover'].forEach((evt) => {
      el.dropZone.addEventListener(evt, (e) => {
        e.preventDefault();
        el.dropZone.classList.add('drag-over');
      });
    });

    ['dragleave', 'drop'].forEach((evt) => {
      el.dropZone.addEventListener(evt, (e) => {
        e.preventDefault();
        el.dropZone.classList.remove('drag-over');
      });
    });

    el.dropZone.addEventListener('drop', (e) => {
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) handleFile(file);
    });

    // კლიენტის შეტყობინების ამოცნობა
    el.btnRecognize.addEventListener('click', runClientMessageRecognition);

    el.clientMsgInput.addEventListener('input', () => {
      state.recognizedSpans = [];
      syncClientMsgBackdrop();
    });

    el.clientMsgInput.addEventListener('scroll', () => {
      el.clientMsgBackdrop.scrollTop = el.clientMsgInput.scrollTop;
      el.clientMsgBackdrop.scrollLeft = el.clientMsgInput.scrollLeft;
    });

    el.clientMsgInput.addEventListener('keydown', (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
        e.preventDefault();
        runClientMessageRecognition();
      }
    });

    // პროდუქტის ძებნა
    el.productSearch.addEventListener('input', () => {
      state.searchQuery = el.productSearch.value;
      renderProductList();
    });

    // ტონის გადამრთველი
    el.toneButtons.forEach((btn) => {
      btn.addEventListener('click', () => {
        state.tone = btn.dataset.tone;
        saveToStorage();
        renderToneButtons();
        renderAnswer();
        if (state.showAllAnswers) renderAllAnswers();
      });
    });

    // ტექსტური ველის ხელით რედაქტირება და სქროლის სინქრონიზაცია
    el.answerTextarea.addEventListener('input', () => {
      syncAnswerBackdrop();
    });
    el.answerTextarea.addEventListener('scroll', () => {
      el.answerBackdrop.scrollTop = el.answerTextarea.scrollTop;
      el.answerBackdrop.scrollLeft = el.answerTextarea.scrollLeft;
    });

    // პასუხის კოპირება
    el.btnCopyAnswer.addEventListener('click', async () => {
      try {
        await copyToClipboard(el.answerTextarea.value);
        flashCopied(el.btnCopyAnswer);
      } catch {
        showGlobalError('კოპირება ვერ მოხერხდა.');
      }
    });

    // ყველა პასუხის გადახედვა (მარჯვენა სვეტში)
    el.btnToggleAllAnswers.addEventListener('click', () => {
      state.showAllAnswers = !state.showAllAnswers;
      el.btnToggleAllAnswers.setAttribute('aria-expanded', String(state.showAllAnswers));
      if (state.showAllAnswers) {
        renderAllAnswers();
      }
      renderAnswer();
    });

    el.btnCloseAllAnswers.addEventListener('click', () => {
      state.showAllAnswers = false;
      el.btnToggleAllAnswers.setAttribute('aria-expanded', 'false');
      renderAnswer();
    });

    // შაბლონის რედაქტირების მოდალი
    el.btnEditTemplate.addEventListener('click', () => {
      openTemplateEditor(state.selectedTemplateIdx);
    });

    el.btnRevertTemplate.addEventListener('click', () => {
      if (state.editingTemplateIdx === null || !state.data) return;
      const tpl = state.data.templates[state.editingTemplateIdx];
      delete state.overrides[tpl.id];
      el.editFormalInput.value = tpl.formal;
      el.editInformalInput.value = tpl.informal;
      el.btnRevertTemplate.hidden = true;
      saveToStorage();
      renderValidation(state.data);
      renderQuestionList();
      renderAnswer();
      if (state.showAllAnswers) renderAllAnswers();
    });

    el.templateEditDialog.addEventListener('close', () => {
      const action = el.templateEditDialog.returnValue;
      el.templateEditDialog.returnValue = '';

      if (action === 'save' && state.editingTemplateIdx !== null && state.data) {
        const tpl = state.data.templates[state.editingTemplateIdx];
        const newFormal = el.editFormalInput.value.trim();
        const newInformal = el.editInformalInput.value.trim();

        if (newFormal === tpl.formal && newInformal === tpl.informal) {
          delete state.overrides[tpl.id];
        } else {
          state.overrides[tpl.id] = {
            formal: newFormal,
            informal: newInformal,
          };
        }

        saveToStorage();
        renderValidation(state.data);
        renderQuestionList();
        renderAnswer();
        if (state.showAllAnswers) renderAllAnswers();
      }
      state.editingTemplateIdx = null;
    });

    // შაბლონების ექსპორტი .xlsx ფაილად
    el.btnExportTemplates.addEventListener('click', exportTemplatesToXlsx);

    // მონაცემების წაშლა ბრაუზერიდან
    el.btnClearData.addEventListener('click', () => {
      el.clearConfirmDialog.showModal();
    });

    el.clearConfirmDialog.addEventListener('close', () => {
      const action = el.clearConfirmDialog.returnValue;
      el.clearConfirmDialog.returnValue = '';

      if (action === 'confirm') {
        state.data = null;
        state.overrides = {};
        state.selectedProduct = null;
        state.selectedVariantIdx = null;
        state.selectedTemplateIdx = null;
        state.selectedTemplateIndices = [];
        state.showAllAnswers = false;
        el.allAnswersSection.hidden = true;
        resetRecognitionUI();
        showGlobalError('');
        saveToStorage();
        renderFileStatus();
      }
    });

    // ფოლბექი <dialog closedby="any">-სთვის ბრაუზერებში, სადაც closedBy არ არის მხარდაჭერილი
    if (!('closedBy' in HTMLDialogElement.prototype)) {
      const isOutside = (e, dialog) => {
        const r = dialog.getBoundingClientRect();
        return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
      };
      document.querySelectorAll('dialog[closedby="any"]').forEach((dialog) => {
        let pressedOutside = false;
        dialog.addEventListener('pointerdown', (e) => {
          pressedOutside = isOutside(e, dialog);
        });
        dialog.addEventListener('pointerup', (e) => {
          if (pressedOutside && isOutside(e, dialog)) {
            dialog.close();
          }
        });
      });
    }
  }

  /* =========================================================
     ინიციალიზაცია
     ========================================================= */

  loadFromStorage();
  bindEvents();
  renderToneButtons();

  if (state.data) {
    initializeAfterDataLoad();
  } else {
    renderFileStatus();
  }
})();
