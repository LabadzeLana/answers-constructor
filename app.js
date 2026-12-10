/* answers constructor — მთავარი ლოგიკა (მხოლოდ ბრაუზერში) */
(() => {
  'use strict';

  // localStorage-ის გასაღებები
  const STORAGE_KEYS = {
    DATA: 'answers_constructor_data_v1',
    TONE: 'answers_constructor_tone_v1',
    OVERRIDES: 'answers_constructor_template_overrides_v1'
  };

  // სტანდარტული ფურცლებისა და სვეტების სახელები
  const SHEET_NAMES = {
    PRODUCTS: 'პროდუქტები',
    GENERAL: 'ზოგადი ინფორმაცია',
    TEMPLATES: 'შაბლონები'
  };

  const PRICE_COLUMNS = ['ფასი', 'აქციის ფასი'];
  const SPECIAL_FIELDS = ['ყველა ვარიანტი', 'ხელმისაწვდომი ვარიანტები'];
  const LATIN_CHECK_COLUMNS = ['მასალა', 'კატეგორია', 'მარაგი'];
  const STOCK_IN = 'მარაგშია';
  const STOCK_OUT = 'ამოიწურა';
  const STALE_DAYS = 7;

  // აპლიკაციის მდგომარეობა
  const state = {
    data: null,               // ატვირთული და დამუშავებული Excel მონაცემები
    templateOverrides: {},    // მომხმარებლის მიერ შეცვლილი შაბლონები
    tone: 'თქვენობით',        // 'თქვენობით' | 'შენობით'
    searchQuery: '',
    selectedProduct: null,    // პროდუქტის სახელი
    selectedVariantIdx: null, // არჩეული ვარიანტის ინდექსი data.products-ში
    selectedTemplateId: null, // არჩეული შაბლონის ID
    previewAllMode: false,
    lastFocusedTextarea: null
  };

  // DOM ელემენტების შეგროვება
  const dom = {
    fileInput: document.getElementById('file-input'),
    uploadZone: document.getElementById('upload-zone'),
    uploadBtnLabel: document.getElementById('upload-btn-label'),
    emptyDropZone: document.getElementById('empty-drop-zone'),
    emptyUploadBtn: document.getElementById('empty-upload-btn'),
    emptyUploadState: document.getElementById('empty-upload-state'),
    topActions: document.getElementById('top-actions'),
    exportTemplatesBtn: document.getElementById('export-templates-btn'),
    clearDataBtn: document.getElementById('clear-data-btn'),
    metaBar: document.getElementById('meta-bar'),
    metaFileName: document.getElementById('meta-file-name'),
    metaUploadDate: document.getElementById('meta-upload-date'),
    statProducts: document.getElementById('stat-products'),
    statVariants: document.getElementById('stat-variants'),
    statTemplates: document.getElementById('stat-templates'),
    staleWarning: document.getElementById('stale-warning'),
    uploadError: document.getElementById('upload-error'),
    validationPanel: document.getElementById('validation-panel'),
    validationBadge: document.getElementById('validation-badge'),
    validationBody: document.getElementById('validation-body'),
    columns: document.getElementById('columns'),
    productSearch: document.getElementById('product-search'),
    productList: document.getElementById('product-list'),
    productListEmpty: document.getElementById('product-list-empty'),
    variantPlaceholder: document.getElementById('variant-placeholder'),
    variantList: document.getElementById('variant-list'),
    questionList: document.getElementById('question-list'),
    toneFormal: document.getElementById('tone-formal'),
    toneInformal: document.getElementById('tone-informal'),
    selectionSummary: document.getElementById('selection-summary'),
    answerEmpty: document.getElementById('answer-empty'),
    singleAnswerView: document.getElementById('single-answer-view'),
    answerAlerts: document.getElementById('answer-alerts'),
    templateStatusRow: document.getElementById('template-status-row'),
    quickResetTemplateBtn: document.getElementById('quick-reset-template-btn'),
    answerEditor: document.getElementById('answer-editor'),
    copyBtn: document.getElementById('copy-btn'),
    editTemplateBtn: document.getElementById('edit-template-btn'),
    previewAllBtn: document.getElementById('preview-all-btn'),
    allAnswersView: document.getElementById('all-answers-view'),
    backToSingleBtn: document.getElementById('back-to-single-btn'),
    allAnswersList: document.getElementById('all-answers-list'),
    // მოდალები
    templateDialog: document.getElementById('template-dialog'),
    templateDialogQuestion: document.getElementById('template-dialog-question'),
    templateDialogClose: document.getElementById('template-dialog-close'),
    editFormal: document.getElementById('edit-formal'),
    editInformal: document.getElementById('edit-informal'),
    fieldChips: document.getElementById('field-chips'),
    resetTemplateBtn: document.getElementById('reset-template-btn'),
    cancelTemplateBtn: document.getElementById('cancel-template-btn'),
    saveTemplateBtn: document.getElementById('save-template-btn'),
    confirmClearDialog: document.getElementById('confirm-clear-dialog'),
    confirmClearClose: document.getElementById('confirm-clear-close')
  };

  /* ---------------------------------------------------------
     დამხმარე ფუნქციები: ტექსტი, ფასები, თარიღი
     --------------------------------------------------------- */

  // სახელების შედარებისას ზედმეტი ინტერვალების მოშორება
  function normalizeKey(value) {
    return String(value == null ? '' : value)
      .replace(/\u00A0/g, ' ')
      .trim()
      .replace(/\s+/g, ' ');
  }

  // ტექსტური უჯრის გასუფთავება (შიდა ახალი ხაზების შენარჩუნებით)
  function cleanText(value) {
    if (value == null) return '';
    return String(value)
      .replace(/\r\n/g, '\n')
      .replace(/\r/g, '\n')
      .trim();
  }

  // შაბლონში არსებული \n ტექსტური სიმბოლოების ნამდვილ ახალ ხაზად გარდაქმნა
  function normalizeNewlines(text) {
    return String(text == null ? '' : text)
      .replace(/\r\n/g, '\n')
      .replace(/\r/g, '\n')
      .replace(/\\n/g, '\n');
  }

  // ფასის ფორმატირება: მთელი რიცხვი ან 2 ათწილადი თეთრის არსებობისას
  function formatPrice(num) {
    const rounded = Math.round(num * 100) / 100;
    if (Math.abs(rounded - Math.round(rounded)) < 1e-9) {
      return String(Math.round(rounded));
    }
    return rounded.toFixed(2);
  }

  // ფასის უჯრის წაკითხვა და ტექსტიდან რიცხვის ამოღება
  function parsePriceCell(rawVal) {
    if (rawVal === null || rawVal === undefined) {
      return { value: null, formatted: '', rawText: '', wasTextConverted: false, isInvalid: false };
    }

    if (typeof rawVal === 'number' && Number.isFinite(rawVal)) {
      return {
        value: rawVal,
        formatted: formatPrice(rawVal),
        rawText: String(rawVal),
        wasTextConverted: false,
        isInvalid: false
      };
    }

    const trimmed = String(rawVal).trim();
    if (!trimmed) {
      return { value: null, formatted: '', rawText: '', wasTextConverted: false, isInvalid: false };
    }

    // მოვაშოროთ ვალუტის აღნიშვნები და ინტერვალები
    let cleaned = trimmed
      .replace(/₾/g, '')
      .replace(/ლარი/gi, '')
      .replace(/GEL/gi, '')
      .replace(/ლ\./gi, '')
      .replace(/[\s\u00A0\u202F]+/g, '');

    // მძიმისა და წერტილის დამუშავება (მაგ. "95,50", "1,090", "1,090.50")
    if (cleaned.includes(',') && cleaned.includes('.')) {
      if (cleaned.lastIndexOf(',') > cleaned.lastIndexOf('.')) {
        cleaned = cleaned.replace(/\./g, '').replace(',', '.');
      } else {
        cleaned = cleaned.replace(/,/g, '');
      }
    } else if (cleaned.includes(',')) {
      const parts = cleaned.split(',');
      if (parts.length === 2 && parts[1].length <= 2) {
        cleaned = parts[0] + '.' + parts[1];
      } else if (parts.slice(1).every((p) => p.length === 3)) {
        cleaned = parts.join('');
      } else {
        cleaned = cleaned.replace(',', '.');
      }
    }

    // თუ სუფთა რიცხვი არ არის, ვცადოთ პირველი რიცხვითი ნაწილის ამოღება
    let match = cleaned.match(/^-?\d+(?:\.\d+)?$/);
    if (!match) {
      match = cleaned.match(/\d+(?:\.\d+)?/);
    }

    if (match) {
      const num = Number(match[0]);
      if (Number.isFinite(num)) {
        return {
          value: num,
          formatted: formatPrice(num),
          rawText: trimmed,
          wasTextConverted: true,
          isInvalid: false
        };
      }
    }

    return { value: null, formatted: '', rawText: trimmed, wasTextConverted: false, isInvalid: true };
  }

  // თარიღის ქართული ფორმატირება
  function formatDateKa(isoString) {
    const d = new Date(isoString);
    if (Number.isNaN(d.getTime())) return '';
    const pad = (n) => String(n).padStart(2, '0');
    return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  }

  // ვარიანტის მოკლე აღწერა (მასალა, ზომა)
  function getVariantLabel(row, fallbackIndex) {
    const material = row.fields['მასალა'] || '';
    const size = row.fields['ზომა'] || '';
    const joined = [material, size].filter(Boolean).join(', ');
    if (joined) return joined;
    return `ვარიანტი ${fallbackIndex != null ? fallbackIndex + 1 : ''}`.trim();
  }

  // პროდუქტის სახელის სვეტის პოვნა (თუ სვეტს სახელი გადაერქვა, გამოიყენოს პირველი სვეტი)
  function getProductNameColumn(headers) {
    if (headers.includes('პროდუქტი')) return 'პროდუქტი';
    return headers[0] || 'პროდუქტი';
  }

  /* ---------------------------------------------------------
     Excel ფაილის წაკითხვა (SheetJS)
     --------------------------------------------------------- */

  // ფურცლის პოვნა სახელით (ზედმეტი ინტერვალების იგნორირებით)
  function findSheetByName(workbook, targetName) {
    const normalizedTarget = normalizeKey(targetName);
    const actualName = workbook.SheetNames.find((name) => normalizeKey(name) === normalizedTarget);
    return actualName ? workbook.Sheets[actualName] : null;
  }

  function parseWorkbook(workbook, fileName) {
    const productsSheet = findSheetByName(workbook, SHEET_NAMES.PRODUCTS);
    const generalSheet = findSheetByName(workbook, SHEET_NAMES.GENERAL);
    const templatesSheet = findSheetByName(workbook, SHEET_NAMES.TEMPLATES);

    const missingSheets = [];
    if (!productsSheet) missingSheets.push(`„${SHEET_NAMES.PRODUCTS}“`);
    if (!templatesSheet) missingSheets.push(`„${SHEET_NAMES.TEMPLATES}“`);

    if (missingSheets.length > 0) {
      throw new Error(`ფაილში ვერ მოიძებნა საჭირო ფურცელი: ${missingSheets.join(', ')}.`);
    }

    // 1. ფურცელი „პროდუქტები“
    const prodAoA = XLSX.utils.sheet_to_json(productsSheet, { header: 1, raw: true, defval: '' });
    if (prodAoA.length === 0) {
      throw new Error(`ფურცელი „${SHEET_NAMES.PRODUCTS}“ ცარიელია.`);
    }

    const rawProdHeaders = prodAoA[0] || [];
    const prodColMeta = [];
    const productHeaders = [];

    rawProdHeaders.forEach((cell, colIdx) => {
      const name = normalizeKey(cell);
      if (name) {
        prodColMeta.push({ colIdx, name });
        productHeaders.push(name);
      }
    });

    if (productHeaders.length === 0) {
      throw new Error(`ფურცელ „${SHEET_NAMES.PRODUCTS}“-ში სვეტების სათაურები ვერ მოიძებნა.`);
    }

    const productNameCol = getProductNameColumn(productHeaders);
    const products = [];

    for (let r = 1; r < prodAoA.length; r++) {
      const rowArr = prodAoA[r] || [];
      const hasAnyValue = prodColMeta.some(({ colIdx }) => cleanText(rowArr[colIdx]) !== '');
      if (!hasAnyValue) continue;

      const fields = {};
      const priceMeta = {};

      for (const { colIdx, name } of prodColMeta) {
        const rawVal = rowArr[colIdx];
        if (PRICE_COLUMNS.includes(name)) {
          const parsed = parsePriceCell(rawVal);
          fields[name] = parsed.formatted;
          priceMeta[name] = parsed;
        } else {
          fields[name] = cleanText(rawVal);
        }
      }

      products.push({
        rowIndex: r + 1,
        productName: fields[productNameCol] || '',
        fields,
        priceMeta
      });
    }

    // 2. ფურცელი „ზოგადი ინფორმაცია“
    const generalInfo = {};
    const generalKeys = [];

    if (generalSheet) {
      const genAoA = XLSX.utils.sheet_to_json(generalSheet, { header: 1, raw: true, defval: '' });
      if (genAoA.length > 0) {
        const genHeaders = (genAoA[0] || []).map((c) => normalizeKey(c));
        let keyIdx = genHeaders.indexOf('ველი');
        let valIdx = genHeaders.indexOf('მნიშვნელობა');
        let startRow = 1;

        if (keyIdx === -1 || valIdx === -1) {
          keyIdx = 0;
          valIdx = 1;
          // თუ პირველი ხაზი სათაური არ ჰგავს, მაინც გამოვიყენოთ 1-დან
        }

        for (let r = startRow; r < genAoA.length; r++) {
          const rowArr = genAoA[r] || [];
          const key = normalizeKey(rowArr[keyIdx]);
          if (!key) continue;
          const val = cleanText(rowArr[valIdx]);
          if (!generalKeys.includes(key)) {
            generalKeys.push(key);
          }
          generalInfo[key] = val;
        }
      }
    }

    // 3. ფურცელი „შაბლონები“
    const tplAoA = XLSX.utils.sheet_to_json(templatesSheet, { header: 1, raw: true, defval: '' });
    if (tplAoA.length === 0) {
      throw new Error(`ფურცელი „${SHEET_NAMES.TEMPLATES}“ ცარიელია.`);
    }

    const rawTplHeaders = tplAoA[0] || [];
    const tplColMeta = [];
    const templateHeaders = [];

    rawTplHeaders.forEach((cell, colIdx) => {
      const name = normalizeKey(cell);
      if (name) {
        tplColMeta.push({ colIdx, name });
        templateHeaders.push(name);
      }
    });

    const templates = [];
    for (let r = 1; r < tplAoA.length; r++) {
      const rowArr = tplAoA[r] || [];
      const hasAnyValue = tplColMeta.some(({ colIdx }) => cleanText(rowArr[colIdx]) !== '');
      if (!hasAnyValue) continue;

      const rawRow = {};
      for (const { colIdx, name } of tplColMeta) {
        rawRow[name] = cleanText(rowArr[colIdx]);
      }

      const num = rawRow['#'] || String(templates.length + 1);
      const question = rawRow['კითხვა'] || `შაბლონი ${num}`;
      const id = `${num}::${question}`;

      templates.push({
        id,
        num,
        question,
        formal: rawRow['თქვენობით'] || '',
        informal: rawRow['შენობით'] || '',
        requiredFields: rawRow['საჭირო ველები'] || '',
        rawRow
      });
    }

    return {
      fileName,
      uploadedAt: new Date().toISOString(),
      productHeaders,
      productNameCol,
      products,
      generalKeys,
      generalInfo,
      templateHeaders,
      templates
    };
  }

  /* ---------------------------------------------------------
     მონაცემების შემოწმება (ვალიდაცია)
     --------------------------------------------------------- */

  // ეფექტური შაბლონის ტექსტის მიღება (შეცვლილი ვერსიის გათვალისწინებით)
  function getEffectiveTemplate(tpl) {
    const override = state.templateOverrides[tpl.id];
    if (!override) {
      return {
        formal: tpl.formal,
        informal: tpl.informal,
        isEdited: false
      };
    }
    return {
      formal: override.formal,
      informal: override.informal,
      isEdited: true
    };
  }

  function validateData(data) {
    const missingValues = [];
    const convertedPrices = [];
    const invalidPrices = [];
    const latinIssues = [];
    const unexpectedStock = [];
    const unknownPlaceholders = [];

    // 1 და 2: ცარიელი მნიშვნელობები და ტექსტად ჩაწერილი ფასები
    data.products.forEach((row, idx) => {
      const pName = row.productName || `(უსახელო პროდუქტი, ხაზი ${row.rowIndex})`;
      const vLabel = getVariantLabel(row, idx);
      const missingCols = [];

      for (const col of data.productHeaders) {
        // „აქციის ფასი“ არასავალდებულო სვეტია — ცარიელზე არ ვაფრთხილებთ
        if (col === 'აქციის ფასი') continue;
        if (!row.fields[col]) {
          missingCols.push(col);
        }
      }

      if (missingCols.length > 0) {
        missingValues.push({
          label: `${pName} (${vLabel})`,
          detail: `აკლია: ${missingCols.join(', ')}`
        });
      }

      for (const priceCol of PRICE_COLUMNS) {
        const meta = row.priceMeta && row.priceMeta[priceCol];
        if (!meta) continue;
        if (meta.wasTextConverted) {
          convertedPrices.push({
            label: `${pName} (${vLabel})`,
            detail: `${priceCol}: ${meta.rawText} → ${meta.formatted}`
          });
        } else if (meta.isInvalid) {
          invalidPrices.push({
            label: `${pName} (${vLabel})`,
            detail: `${priceCol}: „${meta.rawText}“ რიცხვად ვერ გარდაიქმნა`
          });
        }
      }
    });

    // ზოგადი ინფორმაციის ცარიელი მნიშვნელობები
    for (const key of data.generalKeys) {
      if (!data.generalInfo[key]) {
        missingValues.push({
          label: `ზოგადი ინფორმაცია — ${key}`,
          detail: 'მნიშვნელობა ცარიელია'
        });
      }
    }

    // 3: ლათინური ასოები „მასალა“, „კატეგორია“ და „მარაგი“ სვეტებში, თუ დანარჩენი ქართულადაა
    const georgianRe = /[\u10A0-\u10FF]/;
    const latinRe = /[A-Za-z]/;

    for (const col of LATIN_CHECK_COLUMNS) {
      if (!data.productHeaders.includes(col)) continue;
      const values = data.products.map((r) => r.fields[col]).filter(Boolean);
      const hasGeorgian = values.some((v) => georgianRe.test(v));
      if (!hasGeorgian) continue;

      const latinSet = new Set();
      data.products.forEach((row, idx) => {
        const val = row.fields[col];
        if (val && latinRe.test(val)) {
          const pName = row.productName || `ხაზი ${row.rowIndex}`;
          latinSet.add(`${col}: „${val}“ — ${pName} (${getVariantLabel(row, idx)})`);
        }
      });

      if (latinSet.size > 0) {
        latinIssues.push(...latinSet);
      }
    }

    // 4: „მარაგი“ სვეტში მოულოდნელი მნიშვნელობები
    if (data.productHeaders.includes('მარაგი')) {
      data.products.forEach((row, idx) => {
        const stockVal = row.fields['მარაგი'];
        if (stockVal && stockVal !== STOCK_IN && stockVal !== STOCK_OUT) {
          const pName = row.productName || `ხაზი ${row.rowIndex}`;
          unexpectedStock.push({
            label: `${pName} (${getVariantLabel(row, idx)})`,
            detail: `„${stockVal}“ (მოსალოდნელია „${STOCK_IN}“ ან „${STOCK_OUT}“)`
          });
        }
      });
    }

    // 5: შაბლონებში არარსებული ველები {X}
    const knownFields = new Set([
      ...data.productHeaders,
      ...data.generalKeys,
      ...SPECIAL_FIELDS
    ]);

    const placeholderRe = /\{([^{}]+)\}/g;
    for (const tpl of data.templates) {
      const eff = getEffectiveTemplate(tpl);
      const seenInTpl = new Set();
      for (const [toneLabel, text] of [['თქვენობით', eff.formal], ['შენობით', eff.informal]]) {
        let m;
        placeholderRe.lastIndex = 0;
        while ((m = placeholderRe.exec(text)) !== null) {
          const fieldName = normalizeKey(m[1]);
          if (!knownFields.has(fieldName)) {
            const key = `${tpl.question}::${toneLabel}::${fieldName}`;
            if (!seenInTpl.has(key)) {
              seenInTpl.add(key);
              unknownPlaceholders.push({
                label: `${tpl.question} (${toneLabel})`,
                detail: `{${m[1]}} არცერთ ფურცელზე არ არსებობს`
              });
            }
          }
        }
      }
    }

    const totalCount =
      missingValues.length +
      convertedPrices.length +
      invalidPrices.length +
      latinIssues.length +
      unexpectedStock.length +
      unknownPlaceholders.length;

    return {
      totalCount,
      missingValues,
      convertedPrices,
      invalidPrices,
      latinIssues,
      unexpectedStock,
      unknownPlaceholders
    };
  }

  /* ---------------------------------------------------------
     შაბლონის დამუშავება და პასუხის აწყობა
     --------------------------------------------------------- */

  // სპეციალური ველის ხაზის ფორმატირება (ვარიანტების ჩამონათვალი)
  function formatVariantListLine(row, idx) {
    const label = getVariantLabel(row, idx);
    const price = row.fields['ფასი'] || '';
    const salePrice = row.fields['აქციის ფასი'] || '';
    const stock = row.fields['მარაგი'] || '';
    let hasMissing = false;

    let pricePart = '';
    if (salePrice && price) {
      pricePart = `${salePrice} ლარი (ნაცვლად ${price} ლარისა)`;
    } else if (salePrice) {
      pricePart = `${salePrice} ლარი`;
    } else if (price) {
      pricePart = `${price} ლარი`;
    } else {
      pricePart = '⚠️ ფასი არ არის მითითებული';
      hasMissing = true;
    }

    const stockSuffix = stock === STOCK_OUT ? ' (ამოიწურა)' : '';
    return {
      line: `• ${label} — ${pricePart}${stockSuffix}`,
      hasMissing
    };
  }

  function buildSpecialField(fieldName, productName) {
    const variants = state.data.products.filter((r) => r.productName === productName);

    if (fieldName === 'ყველა ვარიანტი') {
      let hasMissing = false;
      const lines = variants.map((row, idx) => {
        const res = formatVariantListLine(row, idx);
        if (res.hasMissing) hasMissing = true;
        return res.line;
      });
      return { text: lines.join('\n'), hasMissing };
    }

    if (fieldName === 'ხელმისაწვდომი ვარიანტები') {
      const available = variants.filter((r) => r.fields['მარაგი'] === STOCK_IN);
      if (available.length === 0) {
        return {
          text: 'ამ მოდელის სხვა ვარიანტი ამჟამად მარაგში არ გვაქვს',
          hasMissing: false
        };
      }
      let hasMissing = false;
      const lines = available.map((row, idx) => {
        const res = formatVariantListLine(row, idx);
        if (res.hasMissing) hasMissing = true;
        return res.line;
      });
      return { text: lines.join('\n'), hasMissing };
    }

    return { text: '', hasMissing: false };
  }

  // შაბლონის სეგმენტებად გარდაქმნა (უსაფრთხო DOM რენდერისთვის)
  function compileAnswer(tpl, variantRow) {
    const eff = getEffectiveTemplate(tpl);
    const rawTemplate = state.tone === 'შენობით' ? eff.informal : eff.formal;
    const text = normalizeNewlines(rawTemplate);

    const segments = [];
    let hasMissing = false;
    let hasUnknown = false;

    const regex = /\{([^{}]+)\}/g;
    let lastIndex = 0;
    let match;

    while ((match = regex.exec(text)) !== null) {
      if (match.index > lastIndex) {
        segments.push({ type: 'text', text: text.slice(lastIndex, match.index) });
      }

      const rawField = match[1];
      const fieldName = normalizeKey(rawField);

      if (SPECIAL_FIELDS.includes(fieldName)) {
        const special = buildSpecialField(fieldName, variantRow.productName);
        if (special.hasMissing) hasMissing = true;
        segments.push({ type: 'text', text: special.text });
      } else if (state.data.productHeaders.includes(fieldName)) {
        const val = variantRow.fields[fieldName];
        if (!val) {
          hasMissing = true;
          segments.push({
            type: 'missing',
            text: `⚠️ ${fieldName} არ არის მითითებული`
          });
        } else {
          segments.push({ type: 'text', text: val });
        }
      } else if (Object.prototype.hasOwnProperty.call(state.data.generalInfo, fieldName)) {
        const val = state.data.generalInfo[fieldName];
        if (!val) {
          hasMissing = true;
          segments.push({
            type: 'missing',
            text: `⚠️ ${fieldName} არ არის მითითებული`
          });
        } else {
          segments.push({ type: 'text', text: val });
        }
      } else {
        hasUnknown = true;
        segments.push({
          type: 'unknown',
          text: `{${rawField}}`
        });
      }

      lastIndex = regex.lastIndex;
    }

    if (lastIndex < text.length) {
      segments.push({ type: 'text', text: text.slice(lastIndex) });
    }

    const plainText = segments.map((s) => s.text).join('');
    return { segments, plainText, hasMissing, hasUnknown, isEdited: eff.isEdited };
  }

  // სეგმენტების უსაფრთხო ჩასმა DOM ელემენტში
  function renderSegmentsInto(container, segments) {
    container.textContent = '';
    for (const seg of segments) {
      if (seg.type === 'unknown') {
        const span = document.createElement('span');
        span.className = 'unknown-field';
        span.textContent = seg.text;
        container.appendChild(span);
      } else if (seg.type === 'missing') {
        const span = document.createElement('span');
        span.className = 'missing-field';
        span.textContent = seg.text;
        container.appendChild(span);
      } else {
        container.appendChild(document.createTextNode(seg.text));
      }
    }
  }

  /* ---------------------------------------------------------
     localStorage-ში შენახვა და წაკითხვა
     --------------------------------------------------------- */

  function saveDataToStorage() {
    if (!state.data) return;
    try {
      localStorage.setItem(STORAGE_KEYS.DATA, JSON.stringify(state.data));
    } catch {
      // თუ localStorage სავსეა ან გამორთულია, აპლიკაცია მაინც მუშაობს
    }
  }

  function saveOverridesToStorage() {
    try {
      localStorage.setItem(STORAGE_KEYS.OVERRIDES, JSON.stringify(state.templateOverrides));
    } catch {
      // იგნორირება
    }
  }

  function saveToneToStorage() {
    try {
      localStorage.setItem(STORAGE_KEYS.TONE, state.tone);
    } catch {
      // იგნორირება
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
        const parsed = JSON.parse(savedOverrides);
        if (parsed && typeof parsed === 'object') {
          state.templateOverrides = parsed;
        }
      }

      const savedData = localStorage.getItem(STORAGE_KEYS.DATA);
      if (savedData) {
        const parsedData = JSON.parse(savedData);
        if (parsedData && Array.isArray(parsedData.products) && Array.isArray(parsedData.templates)) {
          state.data = parsedData;
        }
      }
    } catch {
      // დაზიანებული localStorage მონაცემების შემთხვევაში სუფთად დაწყება
      state.data = null;
      state.templateOverrides = {};
    }
  }

  function clearAllStorage() {
    try {
      localStorage.removeItem(STORAGE_KEYS.DATA);
      localStorage.removeItem(STORAGE_KEYS.OVERRIDES);
    } catch {
      // იგნორირება
    }
    state.data = null;
    state.templateOverrides = {};
    state.searchQuery = '';
    state.selectedProduct = null;
    state.selectedVariantIdx = null;
    state.selectedTemplateId = null;
    state.previewAllMode = false;
    dom.productSearch.value = '';
    dom.fileInput.value = '';
    hideUploadError();
    renderApp();
  }

  /* ---------------------------------------------------------
     ინტერფეისის განახლება (რენდერი)
     --------------------------------------------------------- */

  function showUploadError(message) {
    dom.uploadError.textContent = `⚠️ ${message}`;
    dom.uploadError.hidden = false;
  }

  function hideUploadError() {
    dom.uploadError.textContent = '';
    dom.uploadError.hidden = true;
  }

  function getUniqueProducts() {
    if (!state.data) return [];
    const map = new Map();
    for (const row of state.data.products) {
      const name = row.productName;
      if (!name) continue;
      if (!map.has(name)) {
        map.set(name, {
          name,
          category: row.fields['კატეგორია'] || '',
          count: 0
        });
      }
      map.get(name).count += 1;
    }
    return Array.from(map.values());
  }

  function renderToneSwitch() {
    const isFormal = state.tone === 'თქვენობით';
    dom.toneFormal.setAttribute('aria-pressed', String(isFormal));
    dom.toneInformal.setAttribute('aria-pressed', String(!isFormal));
  }

  function renderHeader() {
    if (!state.data) {
      dom.uploadBtnLabel.textContent = 'ფაილის ატვირთვა (.xlsx)';
      dom.topActions.hidden = true;
      dom.metaBar.hidden = true;
      dom.staleWarning.hidden = true;
      dom.validationPanel.hidden = true;
      return;
    }

    dom.uploadBtnLabel.textContent = 'ახალი ფაილის ატვირთვა';
    dom.topActions.hidden = false;
    dom.metaBar.hidden = false;

    const uniqueProducts = getUniqueProducts();
    dom.metaFileName.textContent = state.data.fileName || 'Excel ფაილი';
    dom.metaUploadDate.textContent = `მონაცემები ატვირთულია: ${formatDateKa(state.data.uploadedAt)}`;
    dom.statProducts.textContent = `${uniqueProducts.length} პროდუქტი`;
    dom.statVariants.textContent = `${state.data.products.length} ვარიანტი`;
    dom.statTemplates.textContent = `${state.data.templates.length} შაბლონი`;

    // 7 დღეზე მეტი გავიდა თუ არა
    const uploadedTime = new Date(state.data.uploadedAt).getTime();
    const diffDays = (Date.now() - uploadedTime) / (1000 * 60 * 60 * 24);
    dom.staleWarning.hidden = !(Number.isFinite(diffDays) && diffDays > STALE_DAYS);

    renderValidation();
  }

  function renderValidation() {
    if (!state.data) return;
    const report = validateData(state.data);
    dom.validationPanel.hidden = false;
    dom.validationBody.textContent = '';

    dom.validationPanel.classList.remove('has-warnings', 'is-ok');
    dom.validationBadge.classList.remove('ok', 'warn');

    if (report.totalCount === 0) {
      dom.validationPanel.classList.add('is-ok');
      dom.validationBadge.classList.add('ok');
      dom.validationBadge.textContent = '✓ მონაცემები წესრიგშია';

      const okMsg = document.createElement('p');
      okMsg.className = 'validation-ok-msg';
      okMsg.textContent = '✓ მონაცემები წესრიგშია';
      dom.validationBody.appendChild(okMsg);
      return;
    }

    dom.validationPanel.classList.add('has-warnings');
    dom.validationBadge.classList.add('warn');
    dom.validationBadge.textContent = `⚠️ ${report.totalCount} შენიშვნა`;

    const appendGroup = (title, items, noteText) => {
      if (items.length === 0) return;
      const group = document.createElement('div');
      group.className = 'validation-group';

      const heading = document.createElement('h4');
      heading.className = 'validation-group-title';
      heading.textContent = `${title} (${items.length})`;
      group.appendChild(heading);

      if (noteText) {
        const note = document.createElement('p');
        note.className = 'validation-group-note';
        note.textContent = noteText;
        group.appendChild(note);
      }

      const ul = document.createElement('ul');
      ul.className = 'validation-list';
      for (const item of items) {
        const li = document.createElement('li');
        if (typeof item === 'string') {
          li.textContent = item;
        } else {
          const strong = document.createElement('strong');
          strong.textContent = item.label;
          li.appendChild(strong);
          li.appendChild(document.createTextNode(` — ${item.detail}`));
        }
        ul.appendChild(li);
      }
      group.appendChild(ul);
      dom.validationBody.appendChild(group);
    };

    appendGroup('გამოტოვებული მნიშვნელობები', report.missingValues);
    appendGroup('ტექსტად ჩაწერილი ფასები (ავტომატურად გარდაიქმნა)', report.convertedPrices);
    appendGroup('არასწორი ფორმატის ფასები', report.invalidPrices);
    appendGroup(
      'ლათინური ასოებით ჩაწერილი მნიშვნელობები',
      report.latinIssues,
      'შესაძლოა ერთი და იგივე მასალა სხვადასხვა სახელით იყოს ჩაწერილი. გადაამოწმე Excel-ში.'
    );
    appendGroup('მარაგის უჩვეულო მნიშვნელობები', report.unexpectedStock);
    appendGroup('შაბლონებში არარსებული ველები', report.unknownPlaceholders);
  }

  function renderProductList() {
    dom.productList.textContent = '';
    if (!state.data) return;

    const query = state.searchQuery.trim().toLowerCase();
    const allProducts = getUniqueProducts();
    const filtered = query
      ? allProducts.filter(
          (p) =>
            p.name.toLowerCase().includes(query) ||
            p.category.toLowerCase().includes(query)
        )
      : allProducts;

    dom.productListEmpty.hidden = filtered.length > 0;

    for (const prod of filtered) {
      const li = document.createElement('li');
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'product-item-btn';
      btn.setAttribute('role', 'option');
      const isSelected = state.selectedProduct === prod.name;
      btn.setAttribute('aria-selected', String(isSelected));
      if (isSelected) btn.classList.add('is-selected');

      const nameSpan = document.createElement('span');
      nameSpan.className = 'product-name';
      nameSpan.textContent = prod.name;
      btn.appendChild(nameSpan);

      const metaDiv = document.createElement('span');
      metaDiv.className = 'product-meta';
      if (prod.category) {
        const cat = document.createElement('span');
        cat.className = 'category-tag';
        cat.textContent = prod.category;
        metaDiv.appendChild(cat);
      }
      btn.appendChild(metaDiv);

      btn.addEventListener('click', () => selectProduct(prod.name));
      li.appendChild(btn);
      dom.productList.appendChild(li);
    }
  }

  function renderVariantList() {
    dom.variantList.textContent = '';
    if (!state.data || !state.selectedProduct) {
      dom.variantPlaceholder.hidden = false;
      return;
    }

    dom.variantPlaceholder.hidden = true;

    const matchingIndices = [];
    state.data.products.forEach((row, idx) => {
      if (row.productName === state.selectedProduct) {
        matchingIndices.push(idx);
      }
    });

    matchingIndices.forEach((globalIdx, localIdx) => {
      const row = state.data.products[globalIdx];
      const material = row.fields['მასალა'] || '';
      const size = row.fields['ზომა'] || '';
      const price = row.fields['ფასი'] || '';
      const salePrice = row.fields['აქციის ფასი'] || '';
      const stock = row.fields['მარაგი'] || '';
      const isOutOfStock = stock === STOCK_OUT;
      const isSelected = state.selectedVariantIdx === globalIdx;

      const card = document.createElement('button');
      card.type = 'button';
      card.className = 'variant-card';
      card.setAttribute('role', 'option');
      card.setAttribute('aria-selected', String(isSelected));
      if (isSelected) card.classList.add('is-selected');
      if (isOutOfStock) card.classList.add('is-out-of-stock');

      const top = document.createElement('div');
      top.className = 'variant-top';

      const matEl = document.createElement('span');
      matEl.className = 'variant-material';
      matEl.textContent = material || `ვარიანტი ${localIdx + 1}`;
      top.appendChild(matEl);

      if (!price && !salePrice) {
        const warnIcon = document.createElement('span');
        warnIcon.textContent = '⚠️';
        warnIcon.setAttribute('aria-label', 'ფასი არ არის მითითებული');
        top.appendChild(warnIcon);
      }
      card.appendChild(top);

      if (size) {
        const sizeEl = document.createElement('span');
        sizeEl.className = 'variant-size';
        sizeEl.textContent = size;
        card.appendChild(sizeEl);
      }

      const priceRow = document.createElement('div');
      priceRow.className = 'variant-price-row';

      if (salePrice && price) {
        const saleEl = document.createElement('span');
        saleEl.className = 'variant-price variant-price-sale';
        saleEl.textContent = `${salePrice} ₾`;
        priceRow.appendChild(saleEl);

        const oldEl = document.createElement('s');
        oldEl.className = 'variant-price-old';
        oldEl.textContent = `${price} ₾`;
        priceRow.appendChild(oldEl);
      } else if (salePrice) {
        const saleEl = document.createElement('span');
        saleEl.className = 'variant-price variant-price-sale';
        saleEl.textContent = `${salePrice} ₾`;
        priceRow.appendChild(saleEl);
      } else if (price) {
        const priceEl = document.createElement('span');
        priceEl.className = 'variant-price';
        priceEl.textContent = `${price} ₾`;
        priceRow.appendChild(priceEl);
      } else {
        const missEl = document.createElement('span');
        missEl.className = 'variant-price-missing';
        missEl.textContent = '⚠️ ფასი აკლია';
        priceRow.appendChild(missEl);
      }
      card.appendChild(priceRow);

      if (isOutOfStock) {
        const badge = document.createElement('span');
        badge.className = 'badge-out';
        badge.textContent = 'ამოიწურა';
        card.appendChild(badge);
      }

      card.addEventListener('click', () => selectVariant(globalIdx));
      dom.variantList.appendChild(card);
    });
  }

  function renderQuestionList() {
    dom.questionList.textContent = '';
    if (!state.data) return;

    for (const tpl of state.data.templates) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'question-btn';
      btn.setAttribute('role', 'option');
      const isSelected = state.selectedTemplateId === tpl.id;
      btn.setAttribute('aria-selected', String(isSelected));
      if (isSelected) btn.classList.add('is-selected');

      const labelSpan = document.createElement('span');
      labelSpan.textContent = tpl.question;
      btn.appendChild(labelSpan);

      if (state.templateOverrides[tpl.id]) {
        const dot = document.createElement('span');
        dot.className = 'question-edited-dot';
        dot.setAttribute('aria-label', 'შეცვლილია');
        btn.appendChild(dot);
      }

      btn.addEventListener('click', () => selectQuestion(tpl.id));
      dom.questionList.appendChild(btn);
    }
  }

  function renderAnswerPanel() {
    renderToneSwitch();

    const variantRow =
      state.data && state.selectedVariantIdx != null
        ? state.data.products[state.selectedVariantIdx]
        : null;
    const tpl =
      state.data && state.selectedTemplateId
        ? state.data.templates.find((t) => t.id === state.selectedTemplateId)
        : null;

    // არჩეულის მოკლე შეჯამება
    const summaryParts = [];
    if (state.selectedProduct) summaryParts.push(state.selectedProduct);
    if (variantRow) summaryParts.push(getVariantLabel(variantRow));
    if (tpl && !state.previewAllMode) summaryParts.push(tpl.question);

    if (summaryParts.length > 0) {
      dom.selectionSummary.textContent = '';
      summaryParts.forEach((part, idx) => {
        if (idx > 0) {
          dom.selectionSummary.appendChild(document.createTextNode(' · '));
        }
        if (idx === 0) {
          const strong = document.createElement('strong');
          strong.textContent = part;
          dom.selectionSummary.appendChild(strong);
        } else {
          dom.selectionSummary.appendChild(document.createTextNode(part));
        }
      });
      dom.selectionSummary.hidden = false;
    } else {
      dom.selectionSummary.hidden = true;
    }

    // ყველა პასუხის გადახედვის რეჟიმი (საკმარისია პროდუქტი + ვარიანტი)
    if (state.previewAllMode && variantRow) {
      dom.answerEmpty.hidden = true;
      dom.singleAnswerView.hidden = true;
      dom.allAnswersView.hidden = false;
      renderAllAnswersPreview(variantRow);
      return;
    }

    // ერთი პასუხის რეჟიმი (საჭიროა პროდუქტი + ვარიანტი + კითხვა)
    dom.allAnswersView.hidden = true;

    if (!variantRow || !tpl) {
      dom.answerEmpty.hidden = false;
      dom.singleAnswerView.hidden = true;
      return;
    }

    dom.answerEmpty.hidden = true;
    dom.singleAnswerView.hidden = false;

    const compiled = compileAnswer(tpl, variantRow);

    // გაფრთხილებები პასუხის ზემოთ
    dom.answerAlerts.textContent = '';
    if (compiled.hasMissing) {
      const warn = document.createElement('div');
      warn.className = 'banner banner-warning';
      warn.textContent = '⚠️ პასუხი შეიცავს გამოტოვებულ მონაცემს. გაგზავნამდე შეავსე.';
      dom.answerAlerts.appendChild(warn);
    }
    if (compiled.hasUnknown) {
      const err = document.createElement('div');
      err.className = 'banner banner-error';
      err.textContent = '⚠️ შაბლონში არის წითლად მონიშნული ველი, რომელიც Excel-ში ვერ მოიძებნა.';
      dom.answerAlerts.appendChild(err);
    }

    // შეცვლილი შაბლონის ნიშანი
    dom.templateStatusRow.hidden = !compiled.isEdited;

    // პასუხის ტექსტი რედაქტირებად ველში
    dom.answerEditor.classList.toggle('has-missing', compiled.hasMissing);
    dom.answerEditor.classList.toggle('has-unknown', compiled.hasUnknown);
    renderSegmentsInto(dom.answerEditor, compiled.segments);

    // კოპირების ღილაკის საწყისი ტექსტი
    dom.copyBtn.textContent = 'დააკოპირე';
    dom.copyBtn.classList.remove('is-copied');
  }

  function renderAllAnswersPreview(variantRow) {
    dom.allAnswersList.textContent = '';

    for (const tpl of state.data.templates) {
      const compiled = compileAnswer(tpl, variantRow);

      const item = document.createElement('article');
      item.className = 'preview-item';
      if (compiled.hasMissing) item.classList.add('has-missing');
      if (compiled.hasUnknown) item.classList.add('has-unknown');

      const header = document.createElement('div');
      header.className = 'preview-item-header';

      const title = document.createElement('h3');
      title.className = 'preview-item-title';
      title.textContent = tpl.question;

      if (compiled.hasMissing || compiled.hasUnknown) {
        const warnBadge = document.createElement('span');
        warnBadge.textContent = '⚠️';
        warnBadge.setAttribute('aria-label', 'შეიცავს გაფრთხილებას');
        title.appendChild(warnBadge);
      }

      if (compiled.isEdited) {
        const editedBadge = document.createElement('span');
        editedBadge.className = 'badge-edited';
        editedBadge.textContent = 'შეცვლილია';
        title.appendChild(editedBadge);
      }

      const copyOneBtn = document.createElement('button');
      copyOneBtn.type = 'button';
      copyOneBtn.className = 'btn btn-primary btn-sm';
      copyOneBtn.textContent = 'დააკოპირე';
      copyOneBtn.addEventListener('click', () => {
        copyTextToClipboard(compiled.plainText, copyOneBtn);
      });

      header.appendChild(title);
      header.appendChild(copyOneBtn);
      item.appendChild(header);

      const body = document.createElement('div');
      body.className = 'preview-item-text';
      renderSegmentsInto(body, compiled.segments);
      item.appendChild(body);

      dom.allAnswersList.appendChild(item);
    }
  }

  function renderApp() {
    renderHeader();
    renderToneSwitch();

    if (!state.data) {
      dom.emptyUploadState.hidden = false;
      dom.columns.hidden = true;
      return;
    }

    dom.emptyUploadState.hidden = true;
    dom.columns.hidden = false;

    renderProductList();
    renderVariantList();
    renderQuestionList();
    renderAnswerPanel();
  }

  /* ---------------------------------------------------------
     მომხმარებლის არჩევანის მოქმედებები
     --------------------------------------------------------- */

  function selectProduct(productName) {
    state.selectedProduct = productName;

    // თუ ამ პროდუქტს მხოლოდ ერთი ვარიანტი აქვს, ავტომატურად მოვნიშნოთ
    const indices = [];
    state.data.products.forEach((r, idx) => {
      if (r.productName === productName) indices.push(idx);
    });
    state.selectedVariantIdx = indices.length === 1 ? indices[0] : null;
    if (state.selectedVariantIdx === null) {
      state.previewAllMode = false;
    }

    renderProductList();
    renderVariantList();
    renderAnswerPanel();
  }

  function selectVariant(globalIdx) {
    state.selectedVariantIdx = globalIdx;
    renderVariantList();
    renderAnswerPanel();
  }

  function selectQuestion(templateId) {
    state.selectedTemplateId = templateId;
    state.previewAllMode = false;
    renderQuestionList();
    renderAnswerPanel();
  }

  function setTone(newTone) {
    if (state.tone === newTone) return;
    state.tone = newTone;
    saveToneToStorage();
    renderAnswerPanel();
  }

  /* ---------------------------------------------------------
     კოპირება ბუფერში (Clipboard)
     --------------------------------------------------------- */

  function getEditorPlainText(el) {
    return (el.innerText || '').replace(/\r\n/g, '\n');
  }

  async function copyTextToClipboard(text, buttonEl) {
    let copied = false;
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
        copied = true;
      }
    } catch {
      copied = false;
    }

    if (!copied) {
      const temp = document.createElement('textarea');
      temp.value = text;
      temp.setAttribute('readonly', '');
      temp.style.position = 'fixed';
      temp.style.opacity = '0';
      document.body.appendChild(temp);
      temp.select();
      try {
        copied = document.execCommand('copy');
      } catch {
        copied = false;
      }
      document.body.removeChild(temp);
    }

    if (copied && buttonEl) {
      const originalText = 'დააკოპირე';
      buttonEl.textContent = 'დაკოპირდა ✓';
      buttonEl.classList.add('is-copied');
      clearTimeout(buttonEl._copyTimer);
      buttonEl._copyTimer = setTimeout(() => {
        buttonEl.textContent = originalText;
        buttonEl.classList.remove('is-copied');
      }, 2000);
    }
  }

  /* ---------------------------------------------------------
     შაბლონის რედაქტირების მოდალი და ექსპორტი
     --------------------------------------------------------- */

  function openTemplateEditor() {
    if (!state.data || !state.selectedTemplateId) return;
    const tpl = state.data.templates.find((t) => t.id === state.selectedTemplateId);
    if (!tpl) return;

    const eff = getEffectiveTemplate(tpl);
    dom.templateDialogQuestion.textContent = tpl.question;
    dom.editFormal.value = normalizeNewlines(eff.formal);
    dom.editInformal.value = normalizeNewlines(eff.informal);
    dom.resetTemplateBtn.hidden = !eff.isEdited;
    state.lastFocusedTextarea = state.tone === 'შენობით' ? dom.editInformal : dom.editFormal;

    // ხელმისაწვდომი ველების ჩიპები
    dom.fieldChips.textContent = '';
    const allFields = [
      ...state.data.productHeaders,
      ...state.data.generalKeys,
      ...SPECIAL_FIELDS
    ];
    for (const field of allFields) {
      const chip = document.createElement('button');
      chip.type = 'button';
      chip.className = 'field-chip';
      chip.textContent = `{${field}}`;
      chip.addEventListener('click', () => insertFieldIntoTextarea(`{${field}}`));
      dom.fieldChips.appendChild(chip);
    }

    dom.templateDialog.showModal();
    state.lastFocusedTextarea.focus();
  }

  function insertFieldIntoTextarea(placeholder) {
    const textarea = state.lastFocusedTextarea || dom.editFormal;
    const start = textarea.selectionStart ?? textarea.value.length;
    const end = textarea.selectionEnd ?? textarea.value.length;
    const before = textarea.value.slice(0, start);
    const after = textarea.value.slice(end);
    textarea.value = before + placeholder + after;
    const newPos = start + placeholder.length;
    textarea.setSelectionRange(newPos, newPos);
    textarea.focus();
  }

  function saveTemplateEdit() {
    if (!state.data || !state.selectedTemplateId) return;
    const tpl = state.data.templates.find((t) => t.id === state.selectedTemplateId);
    if (!tpl) return;

    const newFormal = dom.editFormal.value;
    const newInformal = dom.editInformal.value;

    // თუ ორივე ემთხვევა Excel-ის ორიგინალს, წავშალოთ override
    if (
      normalizeNewlines(tpl.formal) === newFormal &&
      normalizeNewlines(tpl.informal) === newInformal
    ) {
      delete state.templateOverrides[tpl.id];
    } else {
      state.templateOverrides[tpl.id] = {
        formal: newFormal,
        informal: newInformal
      };
    }

    saveOverridesToStorage();
    dom.templateDialog.close();
    renderValidation();
    renderQuestionList();
    renderAnswerPanel();
  }

  function resetCurrentTemplate() {
    if (!state.selectedTemplateId) return;
    delete state.templateOverrides[state.selectedTemplateId];
    saveOverridesToStorage();
    if (dom.templateDialog.open) {
      dom.templateDialog.close();
    }
    renderValidation();
    renderQuestionList();
    renderAnswerPanel();
  }

  // შაბლონების ექსპორტი .xlsx ფაილად იმავე სტრუქტურით
  function exportTemplatesToXlsx() {
    if (!state.data || typeof XLSX === 'undefined') return;

    const headers = state.data.templateHeaders.length > 0
      ? state.data.templateHeaders
      : ['#', 'კითხვა', 'თქვენობით', 'შენობით', 'საჭირო ველები'];

    const aoa = [headers];
    for (const tpl of state.data.templates) {
      const eff = getEffectiveTemplate(tpl);
      const row = headers.map((col) => {
        if (col === 'თქვენობით') return eff.formal;
        if (col === 'შენობით') return eff.informal;
        return tpl.rawRow[col] ?? '';
      });
      aoa.push(row);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, SHEET_NAMES.TEMPLATES);
    XLSX.writeFile(wb, 'shablonebi.xlsx');
  }

  /* ---------------------------------------------------------
     ფაილის ატვირთვის დამუშავება (ღილაკი და drag & drop)
     --------------------------------------------------------- */

  function handleFile(file) {
    if (!file) return;
    hideUploadError();

    if (typeof XLSX === 'undefined') {
      showUploadError('SheetJS ბიბლიოთეკა ვერ ჩაიტვირთა. გადაამოწმე ფაილი xlsx.full.min.js.');
      return;
    }

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const parsed = parseWorkbook(workbook, file.name);

        state.data = parsed;
        state.searchQuery = '';
        state.selectedProduct = null;
        state.selectedVariantIdx = null;
        state.selectedTemplateId = null;
        state.previewAllMode = false;
        dom.productSearch.value = '';
        dom.validationPanel.open = false;

        saveDataToStorage();
        renderApp();
      } catch (err) {
        showUploadError(err && err.message ? err.message : 'ფაილის წაკითხვა ვერ მოხერხდა.');
      }
    };
    reader.onerror = () => {
      showUploadError('ფაილის წაკითხვისას მოხდა შეცდომა.');
    };
    reader.readAsArrayBuffer(file);
  }

  function setupDropZone(element) {
    const onDragOver = (e) => {
      e.preventDefault();
      element.classList.add('is-dragover');
    };
    const onDragLeave = () => {
      element.classList.remove('is-dragover');
    };
    const onDrop = (e) => {
      e.preventDefault();
      element.classList.remove('is-dragover');
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) handleFile(file);
    };

    element.addEventListener('dragover', onDragOver);
    element.addEventListener('dragleave', onDragLeave);
    element.addEventListener('drop', onDrop);
  }

  /* ---------------------------------------------------------
     მოვლენების მიბმა და ინიციალიზაცია
     --------------------------------------------------------- */

  function bindEvents() {
    // ფაილის არჩევა
    dom.fileInput.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) handleFile(file);
      dom.fileInput.value = '';
    });

    dom.emptyUploadBtn.addEventListener('click', () => dom.fileInput.click());

    setupDropZone(dom.uploadZone);
    setupDropZone(dom.emptyDropZone);

    // ძებნა
    dom.productSearch.addEventListener('input', (e) => {
      state.searchQuery = e.target.value;
      renderProductList();
    });

    // მიმართვის ფორმა
    dom.toneFormal.addEventListener('click', () => setTone('თქვენობით'));
    dom.toneInformal.addEventListener('click', () => setTone('შენობით'));

    // პასუხის ველში ჩასმისას მხოლოდ სუფთა ტექსტის მიღება
    dom.answerEditor.addEventListener('paste', (e) => {
      e.preventDefault();
      const plain = (e.clipboardData || window.clipboardData).getData('text/plain');
      const selection = window.getSelection();
      if (!selection || !selection.rangeCount) return;
      selection.deleteFromDocument();
      const textNode = document.createTextNode(plain);
      const range = selection.getRangeAt(0);
      range.insertNode(textNode);
      range.setStartAfter(textNode);
      range.collapse(true);
      selection.removeAllRanges();
      selection.addRange(range);
    });

    // კოპირება
    dom.copyBtn.addEventListener('click', () => {
      const text = getEditorPlainText(dom.answerEditor);
      copyTextToClipboard(text, dom.copyBtn);
    });

    // ყველა პასუხის გადახედვა
    dom.previewAllBtn.addEventListener('click', () => {
      state.previewAllMode = true;
      renderAnswerPanel();
    });

    dom.backToSingleBtn.addEventListener('click', () => {
      state.previewAllMode = false;
      renderAnswerPanel();
    });

    // შაბლონის რედაქტირება
    dom.editTemplateBtn.addEventListener('click', openTemplateEditor);
    dom.quickResetTemplateBtn.addEventListener('click', resetCurrentTemplate);
    dom.editFormal.addEventListener('focus', () => { state.lastFocusedTextarea = dom.editFormal; });
    dom.editInformal.addEventListener('focus', () => { state.lastFocusedTextarea = dom.editInformal; });
    dom.saveTemplateBtn.addEventListener('click', saveTemplateEdit);
    dom.resetTemplateBtn.addEventListener('click', resetCurrentTemplate);
    dom.cancelTemplateBtn.addEventListener('click', () => dom.templateDialog.close());
    dom.templateDialogClose.addEventListener('click', () => dom.templateDialog.close());

    // შაბლონების ექსპორტი
    dom.exportTemplatesBtn.addEventListener('click', exportTemplatesToXlsx);

    // მონაცემების წაშლა ბრაუზერიდან
    dom.clearDataBtn.addEventListener('click', () => {
      dom.confirmClearDialog.showModal();
    });
    dom.confirmClearClose.addEventListener('click', () => {
      dom.confirmClearDialog.close('cancel');
    });
    dom.confirmClearDialog.addEventListener('close', () => {
      const result = dom.confirmClearDialog.returnValue;
      dom.confirmClearDialog.returnValue = '';
      if (result === 'confirm') {
        clearAllStorage();
      }
    });

    // light-dismiss ფოლბექი ბრაუზერებისთვის, სადაც closedby ჯერ არ მუშაობს
    if (!('closedBy' in HTMLDialogElement.prototype)) {
      const isOutside = (e, dialog) => {
        const r = dialog.getBoundingClientRect();
        return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
      };
      for (const dialog of document.querySelectorAll('dialog[closedby="any"]')) {
        let pressedOutside = false;
        dialog.addEventListener('pointerdown', (e) => { pressedOutside = isOutside(e, dialog); });
        dialog.addEventListener('pointerup', (e) => {
          if (pressedOutside && isOutside(e, dialog)) dialog.close();
        });
      }
    }
  }

  // გაშვება
  loadFromStorage();
  bindEvents();
  renderApp();
})();
