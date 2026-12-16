const get = id => document.getElementById('editor-' + id);
const pageSize = 50;
const selected = new Set();
const searchColumns = new Set();
let catalog, preview, page = 0, previewPage = 0, uploadVersion = 0;

function element(tag, content) {
  const node = document.createElement(tag);
  if (content !== undefined) node.textContent = content;
  return node;
}

function options(select, entries) {
  select.replaceChildren(...entries.map(([key, label]) => new Option(label, key)));
}

function table(node, headings, rows) {
  const grid = element('table');
  const head = grid.createTHead().insertRow();
  for (const name of headings) head.append(element('th', name));
  const body = grid.createTBody();
  for (const values of rows) {
    const row = body.insertRow();
    for (const value of values) {
      const cell = row.insertCell();
      if (value instanceof Node) cell.append(value);
      else cell.textContent = value ?? '';
    }
  }
  node.replaceChildren(grid);
}

function message(error) {
  get('error').textContent = error ? error.message : '';
  get('error').hidden = !error;
}

function invalidate() {
  preview = null;
  get('preview').hidden = true;
  get('confirm').value = '';
  message();
}

function readRows(buffer, name, productSheet = true) {
  const book = XLSX.read(buffer, { type: 'array', raw: true });
  const sheet = productSheet ? book.SheetNames.find(n => n.trim().toLowerCase() === 'products') : book.SheetNames[0];
  const target = sheet || (/\.csv$/i.test(name) ? book.SheetNames[0] : '');
  if (!target) throw new Error('The workbook must contain a Products worksheet.');
  const [headers = [], ...rows] = XLSX.utils.sheet_to_json(book.Sheets[target], {
    header: 1, raw: false, defval: '', blankrows: false
  });
  const columns = headers.map(value => value.trim());
  if (new Set(columns.filter(Boolean)).size !== columns.filter(Boolean).length) {
    throw new Error('The file contains duplicate column names.');
  }
  return { columns, rows: rows.map(values => Object.fromEntries(columns.map((col, i) => [col, values[i] ?? '']))) };
}

function readCatalog(buffer, name) {
  const { columns, rows } = readRows(buffer, name);
  if (!columns.includes('ID')) throw new Error('Export Products from the destination store with the ID column selected.');
  const products = new Map();
  const handles = new Map();
  let product;
  for (const row of rows) {
    const id = row.ID.trim();
    const handle = row.Handle?.trim() || '';
    if (id && !/^\d+$/.test(id)) throw new Error('Some product IDs are invalid. Use an unmodified Matrixify export.');
    if (id || handle) {
      const key = id || handles.get(handle.toLowerCase());
      if (!key) throw new Error('Every product needs its Shopify ID in the source export.');
      product = products.get(key);
      if (!product) {
        product = { id: key, handle, fields: row, variants: new Map(), rows: [] };
        products.set(key, product);
      }
      if (handle) {
        const normalized = handle.toLowerCase();
        if ((product.handle && product.handle !== handle) || (handles.has(normalized) && handles.get(normalized) !== key)) {
          throw new Error('The export contains conflicting product IDs or handles.');
        }
        product.handle = handle;
        handles.set(normalized, key);
      }
    }
    if (!product) throw new Error('A row appears before its product ID.');
    product.rows.push(row);
    const variant = row['Variant ID']?.trim();
    if (variant) {
      if (!/^\d+$/.test(variant)) throw new Error('The source contains an invalid Variant ID.');
      if (!product.variants.has(variant)) product.variants.set(variant, row);
    }
  }
  if (!products.size) throw new Error('The export contains no products.');
  return { columns, products, handles };
}

const columnFilters = [];
const filterMethods = [
  ['equals','Equals'], ['contains','Contains'], ['starts','Starts with'], ['ends','Ends with'],
  ['excludes','Does not contain'], ['different','Does not equal'], ['blank','Is blank'],
  ['filled','Is not blank'], ['greater','Greater than'], ['less','Less than']
];

function matchesColumn(product, rule) {
  const values = product.rows.map(row => String(row[rule.column] ?? '').trim().toLowerCase()).filter(Boolean);
  const target = rule.value.toLowerCase();
  switch (rule.method) {
    case 'blank': return !values.length;
    case 'filled': return !!values.length;
    case 'equals': return values.includes(target);
    case 'different': return !values.includes(target);
    case 'contains': return values.some(v => v.includes(target));
    case 'excludes': return !values.some(v => v.includes(target));
    case 'starts': return values.some(v => v.startsWith(target));
    case 'ends': return values.some(v => v.endsWith(target));
    case 'greater': return values.some(v => Number.isFinite(Number(v)) && Number(v) > Number(target));
    case 'less': return values.some(v => Number.isFinite(Number(v)) && Number(v) < Number(target));
  }
}

function filterChanged() {
  page = 0;
  const matching = new Set(visibleProducts().map(p => p.id));
  for (const id of selected) if (!matching.has(id)) selected.delete(id);
  invalidate();
  renderProducts();
}

function renderFilterRules() {
  const list = get('filter-rules');
  list.replaceChildren();
  columnFilters.forEach((rule, index) => {
    const label = rule.column + ' · ' + filterMethods.find(([id]) => id === rule.method)[1] + ' ' + rule.value;
    const remove = element('button', label.trim() + ' ×');
    remove.type = 'button';
    remove.setAttribute('aria-label', 'Remove filter ' + label);
    remove.onclick = () => {
      columnFilters.splice(index, 1);
      renderFilterRules();
      filterChanged();
    };
    list.append(remove);
  });
}

function setupFilters() {
  options(get('filter-column'), catalog.columns.filter(Boolean).map(c => [c,c]));
  options(get('filter-method'), filterMethods);
  const value = get('filter-value');
  value.disabled = false;
  get('filter-method').onchange = () => {
    value.disabled = ['blank','filled'].includes(get('filter-method').value);
    value.setCustomValidity('');
  };
  value.oninput = () => value.setCustomValidity('');
  get('apply-filter').onclick = () => {
    const method = get('filter-method').value;
    const text = value.disabled ? '' : value.value.trim();
    if (!value.disabled && (!text || (['greater','less'].includes(method) && !Number.isFinite(Number(text))))) {
      value.setCustomValidity('Enter a valid filter value.');
      value.reportValidity();
      value.setCustomValidity('');
      return;
    }
    columnFilters.push({ column: get('filter-column').value, method, value: text });
    value.value = '';
    renderFilterRules();
    filterChanged();
  };
}

function visibleProducts() {
  const search = get('search').value.trim().toLowerCase();
  const status = get('status').value;
  return [...catalog.products.values()].filter(product =>
    columnFilters.every(rule => matchesColumn(product, rule)) &&
    (!status || product.fields.Status === status) &&
    (!search || [...searchColumns].some(column => product.rows.some(row => row[column]?.toLowerCase().includes(search)))));
}

function renderProducts() {
  const products = visibleProducts();
  const pages = Math.max(1, Math.ceil(products.length / pageSize));
  page = Math.min(page, pages - 1);
  const rows = products.slice(page * pageSize, (page + 1) * pageSize).map(product => {
    const checkbox = element('input');
    checkbox.type = 'checkbox';
    checkbox.checked = selected.has(product.id);
    checkbox.setAttribute('aria-label', 'Select ' + (product.handle || product.id));
    checkbox.addEventListener('change', () => {
      if (checkbox.checked) selected.add(product.id);
      else selected.delete(product.id);
      updateSelection();
      invalidate();
    });
    const values = [...searchColumns].map(column => [...new Set(product.rows.map(row => row[column]).filter(Boolean))].join(', '));
    return [checkbox, ...values];
  });
  table(get('products'), ['Select', ...searchColumns], rows);
  get('page').textContent = products.length ? 'Page ' + (page + 1) + ' of ' + pages : 'No matching products';
  get('prev').disabled = page === 0;
  get('next').disabled = page + 1 >= pages;
  updateSelection();
}

function updateSelection() {
  get('selection').textContent = selected.size.toLocaleString() + ' selected';
  get('operation').querySelectorAll('.editor-rule').forEach(box => box.refreshCounts?.());
}

function field(parent, label, control) {
  const wrapper = element('label', label);
  wrapper.append(control);
  parent.append(wrapper);
  return control;
}

function input(parent, label, multiline = false) {
  return field(parent, label, element(multiline ? 'textarea' : 'input'));
}

function selectField(parent, label, entries) {
  const select = field(parent, label, element('select'));
  options(select, entries);
  return select;
}

function columnPicker(node, columns, checked, changed, disabledReason = () => '') {
  node.replaceChildren(...columns.map(column => {
    const label = element('label');
    const checkbox = element('input');
    const reason = disabledReason(column);
    checkbox.type = 'checkbox';
    checkbox.checked = checked.has(column);
    checkbox.disabled = Boolean(reason);
    label.title = reason;
    checkbox.onchange = () => {
      if (checkbox.checked) checked.add(column);
      else checked.delete(column);
      changed(column, checkbox.checked);
    };
    label.append(checkbox, element('span', reason ? column + ' · ' + reason : column));
    return label;
  }));
}

function renderSearchColumns() {
  const query = get('search-columns-filter').value.trim().toLowerCase();
  columnPicker(get('search-columns'), catalog.columns.filter(name => name && name.toLowerCase().includes(query)), searchColumns, () => {
    filterChanged();
    get('search-count').textContent = '(' + searchColumns.size + ' checked)';
    refreshEditColumns?.();
  });
  get('search-count').textContent = '(' + searchColumns.size + ' checked)';
}

const productFields = new Set([
  'Handle', 'Title', 'Body HTML', 'Vendor', 'Type', 'Tags', 'Status', 'Template Suffix',
  'Published', 'SEO Title', 'SEO Description'
]);
const variantFields = new Set([
  'Variant SKU', 'Variant Barcode', 'Variant Price', 'Variant Compare At Price', 'Variant Cost',
  'Variant Weight', 'Variant Taxable', 'Variant Requires Shipping', 'Variant Inventory Policy',
  'Variant Inventory Tracker'
]);
const metafieldPattern = /^(?:Variant )?Metafield: .+\..+ \[.+\]$/;
const isMetafield = column => metafieldPattern.test(column);
const isOption = column => /^Option[1-3] (Name|Value)$/.test(column);
const isVariant = column => column.startsWith('Variant ') || isOption(column);
function supportedField(column, mode) {
  if (mode === 'size') return variantCopy.includes(column);
  if (mode === 'clear') return isMetafield(column) || column === 'Tags';
  if (mode === 'fill' && column === 'Handle') return false;
  return productFields.has(column) || variantFields.has(column) || isMetafield(column) || isOption(column) ||
    /^Published: .+/.test(column);
}

function editRule(parent, column, mode, draft) {
  const box = element('div');
  box.className = 'editor-rule';
  box.append(element('h3', column));
  if (mode === 'clear' && column !== 'Tags') {
    box.append(element('p', 'Clear this metafield for the selected records.'));
    box.readRule = () => ({ column, action: 'clear' });
    parent.append(box);
    return box;
  }
  if (isMetafield(column)) {
    const counts = element('details');
    counts.append(element('summary', 'Current values in selected products'));
    const list = element('div');
    list.className = 'editor-scroll';
    counts.append(list);
    box.refreshCounts = () => {
      if (!counts.open) return;
      const frequency = new Map();
      for (const id of selected) {
        const product = catalog.products.get(id);
        const records = isVariant(column) ? product.variants.values() : [product.fields];
        for (const row of records) {
          const value = row[column] || '(blank)';
          frequency.set(value, (frequency.get(value) || 0) + 1);
        }
      }
      table(list, ['Value', 'Records'], [...frequency].sort((a, b) => b[1] - a[1]));
    };
    counts.ontoggle = box.refreshCounts;
    box.append(counts);
  }
  const methods = [['set', 'Set value'], ['paste', 'Paste or upload values by ID'], ['replace', 'Replace matching values'], ['copy', 'Copy from another column']];
  if (column === 'Title') methods.push(['find', 'Find and replace text'], ['affix', 'Add prefix or suffix'], ['capitalize', 'Title case']);
  if (column === 'Handle') {
    methods.splice(0, methods.length, ['paste', 'Paste IDs or handles and new handles'], ['generate', 'Generate from title and parent SKU']);
    box.append(element('p', 'Keep Generate Redirects if changing Handles enabled in Matrixify.'));
  }
  if (mode === 'clear') methods.splice(0, methods.length, ['set', 'Remove these tags']);
  const action = selectField(box, 'Method', methods);
  const settings = element('div');
  box.append(settings);
  let value, second, file;
  function configure() {
    settings.replaceChildren();
    value = second = file = null;
    switch (action.value) {
      case 'copy':
        value = selectField(settings, 'Source column', catalog.columns.filter(name => name && name !== column).map(name => [name, name]));
        break;
      case 'paste':
        value = input(settings, isVariant(column) ? 'Paste Variant ID and new value from Excel' : 'Paste product ID or handle and new value from Excel', true);
        file = input(settings, 'Or upload a lookup file with the matching ID and exact column header');
        file.type = 'file';
        file.accept = '.xlsx,.xls,.csv';
        break;
      case 'replace': value = input(settings, 'Paste current value and new value from Excel', true); break;
      case 'find': value = input(settings, 'Find exact text'); second = input(settings, 'Replace with'); break;
      case 'affix': value = input(settings, 'Prefix'); second = input(settings, 'Suffix'); break;
      case 'set': value = input(settings, column === 'Tags' ? 'Tags, separated by commas' : 'New value', true); break;
    }
  }
  action.onchange = configure;
  configure();
  if (draft) {
    action.value = draft.method;
    configure();
    if (value) value.value = draft.value;
    if (second) second.value = draft.second;
    if (file && draft.file) {
      const transfer = new DataTransfer();
      transfer.items.add(draft.file);
      file.files = transfer.files;
    }
  }
  box.snapshot = () => ({ method: action.value, value: value?.value, second: second?.value, file: file?.files[0] });
  parent.append(box);
  box.readRule = async () => {
    const rule = { column, action: action.value, value: value?.value ?? '', second: second?.value ?? '' };
    const source = file?.files[0];
    if (source) {
      const { columns, rows } = readRows(await source.arrayBuffer(), source.name, false);
      const key = isVariant(column) ? 'Variant ID' : columns.includes('ID') ? 'ID' : 'Handle';
      if (!columns.includes(key) || !columns.includes(column)) throw new Error('The lookup file needs ' + key + ' and ' + column + '.');
      rule.fromFile = true;
      rule.mapping = new Map();
      for (const row of rows) {
        const id = row[key].trim().toLowerCase();
        if (!id || rule.mapping.has(id)) throw new Error('Lookup keys must be populated and unique.');
        if (row[column].trim()) rule.mapping.set(id, row[column]);
      }
    } else if (rule.action === 'paste' || rule.action === 'replace') {
      rule.mapping = tabMap(rule.value);
    }
    return rule;
  };
  return box;
}

let readOperation, refreshEditColumns, snapshotOperation;
function renderOperation(draft) {
  const node = get('operation');
  node.replaceChildren();
  const operation = get('mode').value;
  let action;
  if (operation === 'delete') {
    action = selectField(node, 'Delete from', [['clear', 'Selected columns'], ['products', 'Entire products']]);
  } else if (operation === 'add') {
    action = selectField(node, 'Add to', [['fill', 'Selected columns'], ['size', 'New sizes for selected products']]);
  }
  const controls = element('div');
  node.append(controls);
  function configure() {
    controls.replaceChildren();
    refreshEditColumns = null;
    const mode = action?.value || 'update';
    snapshotOperation = () => ({ mode });
    if (mode === 'products') {
      controls.append(element('p', 'This generates a permanent deletion import for the selected products. Type DELETE after reviewing the preview.'));
      readOperation = () => ({ mode });
      return;
    }
    controls.append(element('h2', mode === 'size' ? 'Columns to copy from the template variant' : 'Columns to edit'));
    const hint = {
      update: 'Check the export columns you want to update. Variant fields apply to variants of the selected products. Use Variant ID mappings to target individual variants.',
      fill: 'Check columns to fill empty values. Existing values stay in place. Tags are appended.',
      clear: 'Check metafields to clear or Tags to remove specific tags.',
      size: 'Select optional fields to copy. Matrixify Editor supplies the product ID, option values, SKU and barcode for the new variant.'
    };
    controls.append(element('p', hint[mode]));
    const allColumns = field(controls, 'Show all export columns', element('input'));
    allColumns.type = 'checkbox';
    allColumns.parentElement.classList.add('editor-show-columns-label');
    controls.append(element('p', 'This list starts with the columns checked in Find products. Check a column here to edit it.'));
    const query = input(controls, 'Find an export column');
    query.type = 'search';
    const picker = element('div');
    picker.className = 'editor-column-list';
    controls.append(picker);
    const checked = new Set(draft?.checked || []);
    allColumns.checked = draft?.all || false;
    query.value = draft?.query || "";
    const rules = new Map();
    const ruleList = element('div');
    controls.append(ruleList);
    const reason = column => supportedField(column, mode)
      ? isVariant(column) && !catalog.columns.includes('Variant ID') ? 'Requires Variant ID' : ''
      : /^(ID|Variant ID|Command|.* Command)$/.test(column) ? 'Managed automatically' : 'Unavailable for this action';
    function showColumns() {
      const needle = query.value.trim().toLowerCase();
      const available = catalog.columns.filter(name => name && name.toLowerCase().includes(needle) &&
        (allColumns.checked || searchColumns.has(name) || checked.has(name)));
      columnPicker(picker, available, checked, (name, enabled) => {
        if (mode !== 'size') {
          if (enabled) rules.set(name, editRule(ruleList, name, mode));
          else {
            rules.get(name).remove();
            rules.delete(name);
          }
        }
        invalidate();
      }, reason);
      if (!available.length) picker.append(element('p', 'No matching columns. Check a column in Find products or show all export columns.'));
    }
    if (mode !== 'size') for (const name of checked) rules.set(name, editRule(ruleList, name, mode, draft?.rules?.get(name)));
    const commonSnapshot = () => ({ mode, all: allColumns.checked, query: query.value, checked: [...checked],
      rules: new Map([...rules].map(([name, box]) => [name, box.snapshot?.()])) });
    snapshotOperation = commonSnapshot;
    refreshEditColumns = showColumns;
    allColumns.onchange = showColumns;
    query.oninput = showColumns;
    showColumns();
    if (mode === 'size') {
      const stock = selectField(controls, 'Inventory column', [
        ['', 'Leave starting inventory unset'],
        ...catalog.columns.filter(name => name === 'Variant Inventory Qty' || /^Inventory Available: .+/.test(name)).map(name => [name, name])
      ]);
      const data = input(controls, 'Paste four Excel columns: template Variant ID, new size, new SKU, new barcode', true);
      const quantity = input(controls, 'Starting quantity for the selected inventory column');
      quantity.type = 'number';
      quantity.min = '0';
      quantity.value = draft?.quantity ?? '0';
      stock.value = draft?.stock || '';
      data.value = draft?.data || '';
      snapshotOperation = () => ({ ...commonSnapshot(), quantity: quantity.value, stock: stock.value, data: data.value });
      readOperation = () => ({ mode, data: data.value, stock: stock.value, quantity: quantity.value, copy: [...checked] });
    } else {
      readOperation = async () => ({ mode, rules: await Promise.all([...rules.values()].map(box => box.readRule())) });
    }
  }
  if (action) {
    if (draft?.mode) action.value = draft.mode;
    action.onchange = () => { draft = null; configure(); };
  }
  configure();
}

function lines(text, width) {
  const parsed = XLSX.read(text, { type: 'string', raw: true, FS: '\t' });
  const sheet = parsed.Sheets[parsed.SheetNames[0]];
  const rows = sheet ? XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '', blankrows: false }) : [];
  if (!rows.length || rows.some(row => row.length !== width)) throw new Error('Paste exactly ' + width + ' columns from Excel, without a header row.');
  return rows.map(row => row.map(value => String(value)));
}

function tabMap(text) {
  const mapping = new Map();
  for (const [key, value] of lines(text, 2)) {
    if (!key || !value.trim() || mapping.has(key)) throw new Error('Each mapping needs a unique source value and a nonblank replacement.');
    mapping.set(key, value);
  }
  return mapping;
}

function validateMetafield(column, value) {
  if (!value.trim() || value.trim() === '[IGNORE]') throw new Error('Provide a value for ' + column + ', or choose Clear value.');
  const type = column.match(/\[([^\]]+)\]$/)[1];
  if (type.startsWith('list.')) {
    let items;
    try { items = JSON.parse(value); } catch { throw new Error(column + ' requires a JSON array, for example ["Yes"].'); }
    if (!Array.isArray(items) || !items.length) throw new Error(column + ' requires a nonempty JSON array.');
    for (const item of items) validateMetafield(column.replace('[list.', '['), typeof item === 'object' ? JSON.stringify(item) : String(item));
    return;
  }
  const validators = {
    single_line_text_field: /^[^\r\n]+$/, multi_line_text_field: /[\s\S]/,
    number_integer: /^-?\d+$/, number_decimal: /^-?(?:\d+(?:\.\d+)?|\.\d+)$/,
    boolean: /^(true|false)$/i, color: /^#[\da-f]{6}$/i,
    date: /^\d{4}-\d{2}-\d{2}$/, url: /^https?:\/\/[^\s]+$/i
  };
  if (Object.hasOwn(validators, type)) {
    if (!validators[type].test(value)) throw new Error('Invalid ' + type + ' value for ' + column + '.');
    if (type === 'date') {
      const date = new Date(value);
      if (!Number.isFinite(+date) || date.toISOString().slice(0, 10) !== value) throw new Error('Invalid date for ' + column + '.');
    }
    return;
  }
  if (['json', 'dimension', 'weight', 'volume', 'money', 'rating'].includes(type)) {
    let data;
    try { data = JSON.parse(value); } catch { throw new Error(column + ' requires JSON. Use the format in the source export.'); }
    if (type === 'json') return;
    const keys = type === 'money' ? ['amount', 'currency_code'] : type === 'rating' ? ['value', 'scale_min', 'scale_max'] : ['value', 'unit'];
    if (!data || typeof data !== 'object' || keys.some(key => data[key] == null)) throw new Error('Invalid ' + type + ' structure for ' + column + '.');
    return;
  }
  throw new Error('Setting ' + type + ' values is not supported in this editor. You can still explicitly clear the field.');
}

const optionColumns = [1, 2, 3].map(n => ['Option' + n + ' Name', 'Option' + n + ' Value']);
const variantCopy = [
  'Variant Price', 'Variant Compare At Price', 'Variant Cost', 'Variant Weight', 'Variant Weight Unit',
  'Variant Inventory Tracker', 'Variant Inventory Policy', 'Variant Fulfillment Service',
  'Variant Requires Shipping', 'Variant Taxable', 'Variant Tax Code'
];
function buildSizes(config, push) {
  const required = ['Variant ID', 'Variant SKU', 'Variant Barcode', 'Option1 Name', 'Option1 Value'];
  if (required.some(name => !catalog.columns.includes(name))) throw new Error('Include Variant ID, SKU, Barcode and the option columns in the source export.');
  const variants = new Map();
  for (const product of catalog.products.values()) {
    for (const [id, row] of product.variants) {
      if (variants.has(id)) throw new Error('A Variant ID belongs to multiple products in the export.');
      variants.set(id, { product, row });
    }
  }
  const usedSkus = new Set();
  const usedBarcodes = new Set();
  const usedOptions = new Map();
  const variantList = [...variants.values()];
  const combination = row => JSON.stringify(optionColumns.map(([, value]) => (row[value] || '').trim().toLowerCase()));
  for (const { product, row } of variantList) {
    if (!usedOptions.has(product.id)) usedOptions.set(product.id, new Set());
    usedOptions.get(product.id).add(combination(row));
    usedSkus.add(row['Variant SKU'].trim().toLowerCase());
    usedBarcodes.add(row['Variant Barcode'].trim().toLowerCase());
  }
  if (config.stock && !/^\d+$/.test(config.quantity)) throw new Error('Enter a nonnegative whole starting quantity.');
  for (const [template, value, itemSku, itemBarcode] of lines(config.data, 4)) {
    const match = variants.get(template.trim());
    if (!match || !selected.has(match.product.id)) throw new Error('Select the product for template Variant ID ' + template + ' and verify the ID.');
    const { product, row } = match;
    const size = value.trim(), sku = itemSku.trim(), barcode = itemBarcode.trim();
    const skuKey = sku.toLowerCase(), barcodeKey = barcode.toLowerCase();
    if (!size || !sku || !barcode || /[;\r\n]/.test(size)) throw new Error('Every new row needs one size, a SKU and a barcode.');
    if (usedSkus.has(skuKey) || usedBarcodes.has(barcodeKey)) throw new Error('SKU or barcode already exists in this export or batch for ' + sku + '.');
    const sizeOptions = optionColumns.filter(([name]) => /^(?:shoe )?size$/i.test(row[name]?.trim() || ''));
    if (sizeOptions.length !== 1) throw new Error('Template variant ' + template + ' must have one option named Size or Shoe Size.');
    for (const [name, option] of optionColumns) {
      if (Boolean(row[name]?.trim()) !== Boolean(row[option]?.trim())) throw new Error('Template variant ' + template + ' is missing an option name or value.');
    }
    const variant = {
      'Variant Command': 'MERGE', 'Variant ID': '', 'Variant Inventory Item ID': '',
      'Variant SKU': sku, 'Variant Barcode': barcode
    };
    for (const key of [...optionColumns.flat(), ...config.copy]) {
      if (row[key]?.trim()) variant[key] = row[key];
    }
    variant[sizeOptions[0][1]] = size;
    const combo = combination(variant);
    if (usedOptions.get(product.id).has(combo)) throw new Error('That option combination already exists for ' + product.handle + '.');
    usedOptions.get(product.id).add(combo);
    usedSkus.add(skuKey);
    usedBarcodes.add(barcodeKey);
    if (config.stock) variant[config.stock] = config.quantity;
    push(product, variant, [[product.handle || product.id, 'New size', row[sizeOptions[0][1]], size + ' · ' + sku]]);
  }
}

function generatedHandle(product) {
  const parent = catalog.columns.find(name => /^(Parent SKU|Metafield: custom\.masterstyle \[.+\])$/i.test(name) && product.fields[name]?.trim());
  if (!parent || !product.fields.Title?.trim()) throw new Error('Handle generation needs a Title and Parent SKU or custom.masterstyle for ' + product.id + '.');
  return (product.fields.Title + '-' + product.fields[parent]).normalize('NFKD').toLowerCase()
    .replace(/\p{M}/gu, '').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
}

function proposedValue(rule, record, before) {
  switch (rule.action) {
    case 'set': return rule.value;
    case 'paste': return rule.targets.get(record.id);
    case 'replace': return rule.mapping.get(before);
    case 'copy': return record.fields[rule.value]?.trim() ? record.fields[rule.value] : undefined;
    case 'clear': return '';
    case 'find': return before.replaceAll(rule.value, () => rule.second).trim();
    case 'affix': return (rule.value + before + rule.second).trim();
    case 'capitalize': return before.toLowerCase().replace(/(^|\s)\p{L}/gu, text => text.toUpperCase());
    case 'generate': return generatedHandle(record.product);
  }
}

function validateField(column, value, occupied) {
  if (!value.trim() || value.trim() === '[IGNORE]') throw new Error('Enter a nonblank value for ' + column + '.');
  if (isMetafield(column)) return validateMetafield(column, value);
  if (isOption(column) && /[;\r\n]/.test(value)) throw new Error(column + ' requires a single option name or value.');
  if (column === 'Handle' && !/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(value)) {
    throw new Error('Handles need lowercase letters, numbers and single hyphens: ' + value + '.');
  }
  if (occupied) {
    const key = value.trim().toLowerCase();
    if (occupied.has(key)) throw new Error(column + ' already exists in the export or batch: ' + value + '.');
    occupied.add(key);
  }
  if (column === 'Status' && !/^(Active|Draft|Archived|Unlisted)$/i.test(value)) {
    throw new Error('Status must be Active, Draft, Archived or Unlisted.');
  }
  if ((/^Published(?::|$)/.test(column) || ['Variant Taxable', 'Variant Requires Shipping'].includes(column)) && !/^(true|false)$/i.test(value)) {
    throw new Error(column + ' requires TRUE or FALSE.');
  }
  if (/^Variant (Price|Compare At Price|Cost|Weight)$/.test(column) && !/^\d+(?:\.\d+)?$/.test(value)) {
    throw new Error(column + ' requires a nonnegative number.');
  }
  if (column === 'Variant Inventory Policy' && !/^(deny|continue)$/i.test(value)) {
    throw new Error('Variant Inventory Policy requires deny or continue.');
  }
}

function variantOptionNames(product) {
  return Object.fromEntries(optionColumns.map(([name]) => [
    name, [...product.variants.values()].find(row => row[name]?.trim())?.[name] || ''
  ]));
}

function prepareOptionRows(records, results, optionNames) {
  const updates = new Map(results.map(result => [result.record.id, result]));
  const affected = new Set(results.filter(result => result.changes.some(([, column]) => isOption(column)))
    .map(result => result.record.product.id));
  const perProduct = new Map();
  for (const record of records) {
    const { product, fields } = record;
    const result = updates.get(record.id);
    if (!affected.has(product.id) && !result) continue;
    const defaults = optionNames.get(product.id);
    const options = Object.fromEntries(optionColumns.flat().map(column => [
      column, (result?.fields[column] ?? (fields[column] || defaults[column] || '')).trim()
    ]));
    if (result) Object.assign(result.fields, options);
    if (!affected.has(product.id)) continue;
    if (!perProduct.has(product.id)) perProduct.set(product.id, { names: null, combinations: new Set() });
    const state = perProduct.get(product.id);
    const names = optionColumns.map(([name]) => options[name]);
    const values = optionColumns.map(([, value]) => options[value].toLowerCase());
    if (names.some((name, index) => Boolean(name) !== Boolean(values[index]))) {
      throw new Error('Each option needs both a name and a value for ' + (product.handle || product.id) + '.');
    }
    const signature = JSON.stringify(names);
    if (state.names !== null && state.names !== signature) {
      throw new Error('Option names must match across every variant of ' + (product.handle || product.id) + '. Apply the rename to all its variants.');
    }
    state.names = signature;
    const combination = JSON.stringify(values);
    if (state.combinations.has(combination)) {
      throw new Error('These option edits would create duplicate variants for ' + (product.handle || product.id) + '.');
    }
    state.combinations.add(combination);
  }
}

function buildEdits(products, config, push) {
  const { rules, mode } = config;
  if (!rules.length) throw new Error('Check at least one column to edit.');
  const variants = rules.some(rule => isVariant(rule.column));
  if (variants && rules.some(rule => !isVariant(rule.column))) throw new Error('Run product fields and variant fields in separate batches.');
  const records = products.flatMap(product => variants
    ? [...product.variants].map(([id, fields]) => ({ id, fields, product }))
    : [{ id: product.id, fields: product.fields, product }]);
  if (!records.length) throw new Error('The selected products have no exported Variant IDs.');
  const recordKeys = new Map(records.map(record => [record.id, record.id]));
  if (!variants) for (const { id, product } of records) {
    if (product.handle) recordKeys.set(product.handle.toLowerCase(), id);
  }
  const editingOptions = rules.some(rule => isOption(rule.column));
  const optionNames = editingOptions ? new Map(products.map(product => [product.id, variantOptionNames(product)])) : null;
  const occupied = new Map();
  for (const rule of rules) {
    if (rule.action === 'find' && !rule.value) throw new Error('Enter the text to find in ' + rule.column + '.');
    if (rule.action === 'paste') {
      rule.targets = new Map();
      for (const [key, value] of rule.mapping) {
        const id = recordKeys.get(key.trim().toLowerCase());
        if (!id && rule.fromFile) continue;
        if (!id || rule.targets.has(id)) throw new Error('Each mapping must identify a different selected record. Check ' + key + '.');
        rule.targets.set(id, value);
      }
    }
    if (rule.column === 'Handle') occupied.set(rule.column, new Set(catalog.handles.keys()));
    if (['Variant SKU', 'Variant Barcode'].includes(rule.column)) {
      occupied.set(rule.column, new Set([...catalog.products.values()].flatMap(product => [...product.variants.values()]
        .map(row => row[rule.column]?.trim().toLowerCase()).filter(Boolean))));
    }
  }
  const required = new Set();
  const results = [];
  let destructive = false;
  for (const record of records) {
    const fields = {};
    const changes = [];
    const description = record.product.handle || record.product.id;
    const label = variants ? description + ' · ' + record.id : description;
    for (const rule of rules) {
      const { column } = rule;
      const before = record.fields[column] || optionNames?.get(record.product.id)?.[column] ||
        (column === 'Handle' ? record.product.handle : '');
      if (mode === 'fill' && before.trim() && column !== 'Tags') continue;
      let after = proposedValue(rule, record, before);
      if (after === undefined) continue;
      if (column === 'Handle') after = after.trim();
      if (column === 'Tags') {
        const tags = value => value.split(',').map(tag => tag.trim()).filter(Boolean);
        const old = tags(before), input = tags(after);
        if (!input.length) throw new Error('Enter at least one tag.');
        const oldKeys = new Set(old.map(tag => tag.toLowerCase()));
        const inputKeys = new Set(input.map(tag => tag.toLowerCase()));
        const effective = mode === 'clear' ? input.filter(tag => oldKeys.has(tag.toLowerCase()))
          : mode === 'fill' ? input.filter(tag => !oldKeys.has(tag.toLowerCase())) : input;
        if (!effective.length) continue;
        after = effective.join(', ');
        fields['Tags Command'] = mode === 'clear' ? 'DELETE' : mode === 'fill' ? 'MERGE' : 'REPLACE';
        const displayed = mode === 'clear' ? old.filter(tag => !inputKeys.has(tag.toLowerCase())).join(', ')
          : mode === 'fill' ? [...old, ...effective].join(', ') : after;
        if (displayed === before) continue;
        fields[column] = after;
        changes.push([label, column, before, displayed || '(empty)']);
        required.add(column);
        if (mode === 'clear') destructive = true;
        continue;
      }
      if (rule.action !== 'clear') {
        validateField(column, after, after === before ? undefined : occupied.get(column));
      }
      if (after === before) {
        if (!isMetafield(column)) fields[column] = after;
        continue;
      }
      fields[column] = after;
      required.add(column);
      changes.push([label, column, before, after || '(clear)']);
      if (rule.action === 'clear') destructive = true;
    }
    if (changes.length) results.push({ record, fields, changes });
  }
  if ([...required].some(isOption)) {
    prepareOptionRows(records, results, optionNames);
    for (const column of optionColumns.flat()) required.add(column);
  }
  for (const { record, fields, changes } of results) {
    for (const column of required) {
      if (!isMetafield(column) && !Object.hasOwn(fields, column)) {
        throw new Error(column + ' would be blank in some import rows. Use one batch per affected column or supply a value for every affected record.');
      }
    }
    const output = Object.fromEntries(Object.entries(fields).filter(([key]) =>
      required.has(key) || (key === 'Tags Command' && Object.hasOwn(fields, 'Tags'))));
    if (variants) Object.assign(output, { 'Variant ID': record.id, 'Variant Command': 'UPDATE' });
    push(record.product, output, changes);
  }
  return destructive ? 'CLEAR' : '';
}

function build(operation, config) {
  const products = [...catalog.products.values()].filter(product => selected.has(product.id));
  if (!products.length) throw new Error('Select at least one product.');
  const groups = new Map();
  const changes = [];
  const deleting = config.mode === 'products';
  function push(product, fields, details) {
    const row = { ID: product.id, Command: deleting ? 'DELETE' : 'UPDATE' };
    if (deleting || config.mode === 'size') row.Handle = product.handle;
    Object.assign(row, fields);
    if (!groups.has(product.id)) groups.set(product.id, []);
    groups.get(product.id).push(row);
    changes.push(...details);
  }
  let confirmation = '';
  if (deleting) {
    for (const product of products) push(product, {}, [[product.handle || product.id, 'Product', product.fields.Title || product.id, 'Delete permanently']]);
    confirmation = 'DELETE';
  } else if (config.mode === 'size') buildSizes(config, push);
  else confirmation = buildEdits(products, config, push);
  if (!groups.size) throw new Error('No changes match your selection.');
  const rows = [...groups.values()].flat();
  const headers = [...new Set(rows.flatMap(row => Object.keys(row)))];
  const toCells = items => items.map(row => headers.map(header => Object.hasOwn(row, header)
    ? row[header] : isMetafield(header) ? '[IGNORE]' : ''));
  return { mode: operation, headers, rows: toCells(rows), test: toCells([...groups.values()].slice(0, 3).flat()),
    count: groups.size, changes, confirmation };
}

function renderPreviewPage() {
  const length = Math.max(preview.changes.length, preview.rows.length);
  const pages = Math.ceil(length / pageSize);
  const start = previewPage * pageSize;
  table(get('changes'), ['Product', 'Field', 'Before', 'After'], preview.changes.slice(start, start + pageSize));
  table(get('output'), preview.headers, preview.rows.slice(start, start + pageSize));
  get('preview-prev').disabled = previewPage === 0;
  get('preview-next').disabled = previewPage + 1 >= pages;
  get('preview-page').textContent = 'Page ' + (previewPage + 1) + ' of ' + pages;
}

function showPreview(result) {
  preview = result;
  get('summary').textContent = result.count + ' products · ' + result.rows.length + ' import rows';
  get('omitted').textContent = catalog.columns.filter(name => name && !result.headers.includes(name)).join(', ') || 'None';
  previewPage = 0;
  renderPreviewPage();
  get('confirm-word').textContent = result.confirmation;
  get('confirm-label').hidden = !result.confirmation;
  get('export').disabled = get('test').disabled = Boolean(result.confirmation);
  get('preview').hidden = false;
  get('preview').scrollIntoView({ block: 'start' });
}

function download(test) {
  if (!preview || (preview.confirmation && get('confirm').value !== preview.confirmation)) return;
  const cells = test ? preview.test : preview.rows;
  const sheet = XLSX.utils.aoa_to_sheet([preview.headers, ...cells]);
  preview.headers.forEach((header, i) => {
    const cell = sheet[XLSX.utils.encode_cell({ r: 0, c: i })];
    cell.s = { font: { bold: true, color: { rgb: '142340' } }, fill: { patternType: 'solid', fgColor: { rgb: 'DEE9FA' } } };
  });
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Products');
  const parts = new Intl.DateTimeFormat('en-GB', { timeZone: 'Asia/Kuala_Lumpur', day: '2-digit', month: '2-digit', year: '2-digit' }).formatToParts();
  const date = parts.filter(part => part.type !== 'literal').map(part => part.value).join('');
  HubExports.workbook(XLSX, book, date + '-Matrixify-' + preview.mode + (test ? '-test' : '') + '.xlsx', test ? 'Exported test workbook' : 'Exported Matrixify import', { items: cells.length });
}

function resetBatch() {
  columnFilters.length = 0;
  renderFilterRules();
  uploadVersion++;
  catalog = null;
  refreshEditColumns = null;
  searchColumns.clear();
  get('search-columns').replaceChildren();
  get('search-count').textContent = '';
  selected.clear();
  page = 0;
  get('file').disabled = false;
  get('file').value = '';
  get('form').reset();
  get('settings').disabled = true;
  get('operation').replaceChildren();
  get('products').replaceChildren();
  get('page').textContent = '';
  updateSelection();
  invalidate();
  get('file-status').textContent = 'Choose a workbook or Products CSV. Files are processed in your browser.';
}

get('file').addEventListener('change', async () => {
  const file = get('file').files[0];
  if (!file) return;
  resetBatch();
  const version = uploadVersion;
  get('file-status').textContent = 'Reading ' + file.name + '…';
  try {
    if (!globalThis.XLSX) throw new Error('The spreadsheet library did not load. Refresh the page and try again.');
    const buffer = await file.arrayBuffer();
    if (version !== uploadVersion) return;
    catalog = readCatalog(buffer, file.name);
    batchId = crypto.randomUUID();
    batchName = file.name;
    get('file').disabled = true;
    initialiseCatalog();
    if (db) {
      const store = batchStore('readwrite');
      store.put({ catalog, batchName, batchId }, 'catalog');
      
    }
  } catch (error) {
    if (version !== uploadVersion) return;
    get('file-status').textContent = 'Could not read ' + file.name;
    message(error);
  }
});

get('reset').onclick = () => {
  resetBatch();
  if (db) batchStore('readwrite').clear();
};
get('mode').onchange = () => renderOperation();
get('search-columns-filter').oninput = renderSearchColumns;
get('search').oninput = get('status').onchange = filterChanged;
get('prev').onclick = () => { page--; renderProducts(); };
get('next').onclick = () => { page++; renderProducts(); };
get('select').onclick = () => { visibleProducts().forEach(product => selected.add(product.id)); renderProducts(); invalidate(); };
get('unselect').onclick = () => { selected.clear(); renderProducts(); invalidate(); };
get('form').addEventListener('input', invalidate);
get('form').addEventListener('change', invalidate);
get('form').onsubmit = async event => {
  event.preventDefault();
  invalidate();
  const form = get('settings');
  const version = uploadVersion;
  form.disabled = true;
  try {
    const mode = get('mode').value;
    const config = await readOperation();
    if (version === uploadVersion) showPreview(build(mode, config));
  } catch (error) {
    if (version === uploadVersion) message(error);
  } finally {
    if (version === uploadVersion) form.disabled = false;
  }
};
get('confirm').oninput = () => {
  get('test').disabled = get('export').disabled = get('confirm').value !== preview?.confirmation;
};
get('preview-prev').onclick = () => { previewPage--; renderPreviewPage(); };
get('preview-next').onclick = () => { previewPage++; renderPreviewPage(); };
get('test').onclick = () => download(true);
get('export').onclick = () => download(false);

let db, batchName, batchId, saveTimer;
function initialiseCatalog() {
    for (const name of ['ID', 'Handle', 'Title', 'Status']) if (catalog.columns.includes(name)) searchColumns.add(name);
    setupFilters();
    renderSearchColumns();
    const statuses = [...new Set([...catalog.products.values()].map(p => p.fields.Status).filter(Boolean))].sort();
    options(get('status'), [['', 'All statuses'], ...statuses.map(value => [value, value])]);
    get('settings').disabled = false;
    get('file-status').textContent = batchName + ' · ' + catalog.products.size.toLocaleString() + ' products';
    renderProducts();
    renderOperation();
}
function batchStore(mode) {
  const tx = db.transaction('batch', mode);
  tx.onabort = () => { get('file-status').textContent = 'Browser storage could not save this batch. Keep the editor open.'; };
  return tx.objectStore('batch');
}
function saveDraft() {
  if (!db || !catalog) return;
  const controls = {};
  for (const id of ['mode','search','status','search-columns-filter','filter-column','filter-method','filter-value']) controls[id] = get(id).value;
  batchStore('readwrite').put({ controls, selected: [...selected], columns: [...searchColumns], filters: columnFilters,
    page, preview, previewPage, operation: snapshotOperation?.() }, 'draft-' + batchId);
}
function restoreDraft(state) {
  if (!state) return;
  for (const [id, value] of Object.entries(state.controls)) get(id).value = value;
  get('filter-method').onchange();
  searchColumns.clear();
  for (const name of state.columns) searchColumns.add(name);
  for (const id of state.selected) selected.add(id);
  columnFilters.push(...state.filters);
  page = state.page;
  renderFilterRules();
  renderSearchColumns();
  renderProducts();
  renderOperation(state.operation);
  if (state.preview) {
    showPreview(state.preview);
    previewPage = state.previewPage;
    renderPreviewPage();
  }
}
function queueSave() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(saveDraft, 350);
}
for (const event of ['input', 'change', 'click']) get('form').addEventListener(event, queueSave);
document.addEventListener('visibilitychange', () => { if (document.hidden) saveDraft(); });
window.addEventListener('pagehide', saveDraft);
async function openBatch() {
  get('file').disabled = get('reset').disabled = true;
  try {
    db = await new Promise((resolve, reject) => {
      const req = indexedDB.open('matrixify-editor-batch', 1);
      req.onupgradeneeded = () => req.result.createObjectStore('batch');
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    const store = batchStore('readonly');
    const read = key => new Promise((resolve, reject) => {
      const req = store.get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    const saved = await read('catalog');
    if (saved) {
      batchId = saved.batchId;
      const req = batchStore('readonly').get('draft-' + batchId);
      const draft = await new Promise((resolve, reject) => { req.onsuccess = () => resolve(req.result); req.onerror = () => reject(req.error); });
      catalog = saved.catalog;
      batchName = saved.batchName;
      initialiseCatalog();
      restoreDraft(draft);
    }
  } catch {
    get('file-status').textContent = 'Could not restore the saved batch. Choose a Products export to continue.';
  } finally {
    get('file').disabled = Boolean(catalog);
    get('reset').disabled = false;
  }
}
openBatch();
