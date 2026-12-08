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
  const STALE_DAYS = 7;

  // აპლიკაციის მდგომარეობა
  const state = {
    data: null, // ატვირთული და დამუშავებული Excel მონაცემები
    overrides: {}, // შეცვლილი შაბლონები: { [tplId]: { formal, informal } }
    tone: 'თქვენობით', // არჩეული ტონი: 'თქვენობით' ან 'შენობით'
    searchQuery: '',
    selectedProduct: null, // პროდუქტის სახელი
    selectedVariantIdx: null, // ვარიანტის ინდექსი პროდუქტის ვარიანტებში
    selectedTemplateIdx: null, // შაბლონის ინდექსი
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

    state.data.templates.forEach((tpl, idx) => {
      const isSelected = idx === state.selectedTemplateIdx;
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
        state.selectedTemplateIdx = idx;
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

  function renderSelectionSummary(prod, variant, tpl) {
    el.selectionSummary.replaceChildren();

    const parts = [];
    if (prod) parts.push(prod.name);
    if (variant) {
      const vDesc = [variant['მასალა'], variant['ზომა']].filter(Boolean).join(', ');
      parts.push(vDesc || 'ვარიანტი');
    }
    if (tpl) parts.push(tpl.question);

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
    const tpl = state.data && state.selectedTemplateIdx !== null
      ? state.data.templates[state.selectedTemplateIdx]
      : null;

    renderSelectionSummary(prod, variant, tpl);

    // სანამ პროდუქტი, ვარიანტი და კითხვა არჩეული არ არის — ვაჩვენებთ მშვიდ მინიშნებას
    if (!prod || !variant || !tpl) {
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

    const tplText = getEffectiveTemplateText(tpl, state.tone);
    const result = renderTemplateText(tplText, variant, prod.variants);

    state.currentUnknownSet = new Set(result.unknownFields);

    el.answerTextarea.value = result.text;
    el.btnCopyAnswer.disabled = false;
    el.btnEditTemplate.hidden = false;
    el.templateModifiedBadge.hidden = !isTemplateModified(tpl);

    el.answerMissingWarning.hidden = !result.hasMissing;
    el.answerBoxWrap.classList.toggle('has-missing', result.hasMissing);

    if (result.unknownFields.length > 0) {
      el.answerUnknownText.textContent = `შაბლონში ნაპოვნია არარსებული ველები: ${result.unknownFields.join(', ')}`;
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
    state.showAllAnswers = false;
    el.allAnswersSection.hidden = true;
    el.btnToggleAllAnswers.setAttribute('aria-expanded', 'false');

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
        state.showAllAnswers = false;
        el.allAnswersSection.hidden = true;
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
