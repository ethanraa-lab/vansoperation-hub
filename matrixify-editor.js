const get = id => document.getElementById('editor-' + id);
const pageSize = 50;
const selected = new Set();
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
        product = { id: key, handle, fields: row, variants: new Map() };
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
    const variant = row['Variant ID']?.trim();
    if (variant) {
      if (!/^\d+$/.test(variant)) throw new Error('The source contains an invalid Variant ID.');
      if (!product.variants.has(variant)) product.variants.set(variant, row);
    }
  }
  if (!products.size) throw new Error('The export contains no products.');
  return { columns, products, handles, metafields: columns.filter(col => /^Metafield: .+\..+ \[.+\]$/.test(col)) };
}

function visibleProducts() {
  const search = get('search').value.trim().toLowerCase();
  const status = get('status').value;
  return [...catalog.products.values()].filter(product =>
    (!status || product.fields.Status === status) &&
    [product.id, product.handle, product.fields.Title].some(value => value?.toLowerCase().includes(search)));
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
    return [checkbox, product.id, product.fields.Title, product.handle, product.fields.Status];
  });
  table(get('products'), ['Select', 'ID', 'Title', 'Handle', 'Status'], rows);
  get('page').textContent = products.length ? 'Page ' + (page + 1) + ' of ' + pages : 'No matching products';
  get('prev').disabled = page === 0;
  get('next').disabled = page + 1 >= pages;
  updateSelection();
}

function updateSelection() {
  get('selection').textContent = selected.size.toLocaleString() + ' selected';
  get('operation').querySelectorAll('.editor-rule').forEach(box => box.refreshCounts());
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

function metafieldRule(parent) {
  const box = element('div');
  box.className = 'editor-rule';
  const column = selectField(box, 'Metafield', catalog.metafields.map(name => [name, name]));
  const action = selectField(box, 'Action', [
    ['set', 'Set value'], ['replace', 'Replace values'], ['fill', 'Fill blanks only'],
    ['copy', 'Copy from another export column'], ['lookup', 'Copy from lookup file'], ['clear', 'Clear value']
  ]);
  const counts = element('details');
  counts.append(element('summary', 'Current values in selected products'));
  counts.addEventListener('toggle', () => { if (counts.open) renderCounts(); });
  function renderCounts() {
    const frequency = new Map();
    for (const id of selected) {
      const value = catalog.products.get(id).fields[column.value] || '(blank)';
      frequency.set(value, (frequency.get(value) || 0) + 1);
    }
    const list = element('div');
    list.className = 'editor-scroll';
    table(list, ['Value', 'Products'], [...frequency].sort((a, b) => b[1] - a[1]));
    counts.replaceChildren(counts.firstChild, list);
  }
  box.refreshCounts = () => { if (counts.open) renderCounts(); };
  column.onchange = box.refreshCounts;
  box.append(counts);
  const settings = element('div');
  box.append(settings);
  let value, file;
  function configure() {
    settings.replaceChildren();
    value = file = null;
    if (action.value === 'copy') {
      value = selectField(settings, 'Source column', catalog.columns.filter(Boolean).map(name => [name, name]));
    } else if (action.value === 'lookup') {
      file = input(settings, 'Lookup file with ID or Handle and the exact metafield header');
      file.type = 'file';
      file.accept = '.xlsx,.xls,.csv';
    } else if (action.value !== 'clear') {
      value = input(settings, action.value === 'replace' ? 'Paste two columns from Excel, current value and new value' : 'New value', true);
    }
  }
  action.addEventListener('change', configure);
  const remove = element('button', 'Remove rule');
  remove.type = 'button';
  remove.onclick = () => { box.remove(); invalidate(); };
  box.append(remove);
  configure();
  parent.append(box);
  box.readRule = async () => {
    const rule = { column: column.value, action: action.value, value: value?.value ?? '' };
    if (rule.action === 'replace') rule.mapping = tabMap(rule.value);
    if (rule.action === 'lookup') {
      const source = file.files[0];
      if (!source) throw new Error('Choose a lookup file for ' + rule.column + '.');
      const { columns, rows } = readRows(await source.arrayBuffer(), source.name, false);
      const key = columns.includes('ID') ? 'ID' : 'Handle';
      if (!columns.includes(key) || !columns.includes(rule.column)) throw new Error('Lookup requires ID or Handle and the exact metafield header.');
      rule.lookupKey = key;
      rule.mapping = new Map();
      for (const row of rows) {
        const id = row[key].trim().toLowerCase();
        if (!id || rule.mapping.has(id)) throw new Error('Lookup keys must be populated and unique.');
        rule.mapping.set(id, row[rule.column]);
      }
    }
    return rule;
  };
}

let readOperation;
function renderOperation() {
  const node = get('operation');
  node.replaceChildren();
  const mode = get('mode').value;
  if (mode === 'delete') {
    const choice = selectField(node, 'Action', [['archive', 'Archive products'], ['delete', 'Permanently delete products']]);
    readOperation = () => ({ action: choice.value });
  } else if (mode === 'metafields') {
    if (!catalog.metafields.length) {
      node.append(element('p', 'Export the Metafields column group in Matrixify to edit product metafields.'));
      readOperation = () => ({ rules: [] });
      return;
    }
    const rules = element('div');
    const add = element('button', 'Add metafield rule');
    add.type = 'button';
    add.onclick = () => { metafieldRule(rules); invalidate(); };
    node.append(rules, add);
    metafieldRule(rules);
    readOperation = async () => ({ rules: await Promise.all([...rules.children].map(box => box.readRule())) });
  } else if (mode === 'size') {
    node.append(element('p', 'Export all variants, option values, SKUs and barcodes. Use the Variant ID from the same colour as the template. Existing sizes stay in their current order and new sizes are appended.'));
    const stock = selectField(node, 'Inventory column', [
      ['', 'Leave inventory unset (new variant starts without stock)'],
      ...catalog.columns.filter(name => name === 'Variant Inventory Qty' || /^Inventory Available: .+/.test(name)).map(name => [name, name])
    ]);
    const data = input(node, 'Paste four columns from Excel in this order: template Variant ID, new size, new SKU, new barcode', true);
    const quantity = input(node, 'Starting quantity for the selected inventory column');
    quantity.type = 'number';
    quantity.min = '0';
    quantity.value = '0';
    readOperation = () => ({ data: data.value, stock: stock.value, quantity: quantity.value });
  } else {
    const actions = mode === 'title' ? [
      ['set', 'Set title'], ['find', 'Find and replace'], ['affix', 'Add prefix or suffix'],
      ['capitalize', 'Title case'], ['paste', 'Paste IDs or handles and new titles']
    ] : [['paste', 'Paste IDs or handles and new handles'], ['generate', 'Generate from title and parent SKU']];
    const action = selectField(node, 'Method', actions);
    const settings = element('div');
    node.append(settings);
    let first, second;
    function configure() {
      settings.replaceChildren();
      first = second = null;
      if (action.value === 'paste') first = input(settings, 'Paste two columns from Excel, product ID or current handle and new value', true);
      if (action.value === 'set') first = input(settings, 'New title');
      if (action.value === 'find') {
        first = input(settings, 'Find exact text');
        second = input(settings, 'Replace with');
      }
      if (action.value === 'affix') {
        first = input(settings, 'Prefix');
        second = input(settings, 'Suffix');
      }
      if (mode === 'handle') settings.append(element('p', 'Keep Generate Redirects if changing Handles enabled in Matrixify.'));
    }
    action.onchange = configure;
    configure();
    readOperation = () => ({ action: action.value, first: first?.value ?? '', second: second?.value ?? '' });
  }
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

function buildMetafields(products, rules, push) {
  if (!rules.length) throw new Error('Add at least one metafield rule.');
  if (new Set(rules.map(rule => rule.column)).size !== rules.length) throw new Error('Use one rule per metafield.');
  let cleared = false;
  for (const product of products) {
    const output = {};
    const changes = [];
    for (const rule of rules) {
      const before = product.fields[rule.column] ?? '';
      let after;
      switch (rule.action) {
        case 'set': after = rule.value; break;
        case 'replace': after = rule.mapping.get(before); break;
        case 'fill': if (!before.trim()) after = rule.value; break;
        case 'copy': after = product.fields[rule.value]; break;
        case 'lookup': after = rule.mapping.get((rule.lookupKey === 'ID' ? product.id : product.handle).toLowerCase()); break;
        case 'clear': after = ''; break;
      }
      if (after === undefined || after === before) continue;
      if (rule.action !== 'clear') validateMetafield(rule.column, after);
      else cleared = true;
      output[rule.column] = after;
      changes.push([product.handle || product.id, rule.column, before, after || '(clear)']);
    }
    if (changes.length) push(product, output, changes);
  }
  return cleared ? 'CLEAR' : '';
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
    const sizeOptions = optionColumns.filter(([name]) => /^size$/i.test(row[name]?.trim() || ''));
    if (sizeOptions.length !== 1) throw new Error('Template variant ' + template + ' must have one option named Size.');
    for (const [name, option] of optionColumns) {
      if (Boolean(row[name]?.trim()) !== Boolean(row[option]?.trim())) throw new Error('Template variant ' + template + ' is missing an option name or value.');
    }
    const variant = {
      'Variant Command': 'MERGE', 'Variant ID': '', 'Variant Inventory Item ID': '',
      'Variant SKU': sku, 'Variant Barcode': barcode
    };
    for (const key of [...optionColumns.flat(), ...variantCopy]) {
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

function buildText(products, mode, config, push) {
  const names = mode === 'title' ? 'Title' : 'Handle';
  if (!catalog.columns.includes(names)) throw new Error('Include ' + names + ' in the source export.');
  if (config.action === 'find' && !config.first) throw new Error('Enter the text to find.');
  const mapped = new Map();
  if (config.action === 'paste') {
    for (const [key, value] of tabMap(config.first)) {
      const id = catalog.products.has(key.trim()) ? key.trim() : catalog.handles.get(key.trim().toLowerCase());
      if (!id || !selected.has(id) || mapped.has(id)) throw new Error('Each pasted row must identify a different selected product. Check ' + key + '.');
      mapped.set(id, value.trim());
    }
  }
  const occupied = new Set(catalog.handles.keys());
  for (const product of products) {
    const before = mode === 'title' ? product.fields.Title : product.handle;
    let after;
    switch (config.action) {
      case 'paste': after = mapped.get(product.id); break;
      case 'set': after = config.first.trim(); break;
      case 'find': after = before.replaceAll(config.first, () => config.second).trim(); break;
      case 'affix': after = (config.first + before + config.second).trim(); break;
      case 'capitalize': after = before.toLowerCase().replace(/(^|\s)\p{L}/gu, text => text.toUpperCase()); break;
      case 'generate': {
        const parent = catalog.columns.find(name => /^(Parent SKU|Metafield: custom\.masterstyle \[.+\])$/i.test(name) && product.fields[name]?.trim());
        if (!parent || !product.fields.Title?.trim()) throw new Error('Handle generation requires a Title and Parent SKU or custom.masterstyle for ' + product.id + '.');
        after = (product.fields.Title + '-' + product.fields[parent]).normalize('NFKD').toLowerCase()
          .replace(/\p{M}/gu, '').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
        break;
      }
    }
    if (after === undefined || before === after) continue;
    if (!after.trim()) throw new Error('The new ' + names.toLowerCase() + ' cannot be blank for ' + product.id + '.');
    if (mode === 'handle') {
      if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(after)) throw new Error('Use lowercase letters, numbers and single hyphens for the handle ' + after + '.');
      if (occupied.has(after)) throw new Error('The handle ' + after + ' already exists in this export or batch.');
      occupied.add(after);
    }
    push(product, { [names]: after }, [[product.handle || product.id, names, before, after]]);
  }
}

function build(mode, config) {
  const products = [...catalog.products.values()].filter(product => selected.has(product.id));
  if (!products.length) throw new Error('Select at least one product.');
  const groups = new Map();
  const changes = [];
  const deleting = mode === 'delete' && config.action === 'delete';
  function push(product, fields, details) {
    const row = { ID: product.id, Command: deleting ? 'DELETE' : 'UPDATE' };
    if (mode === 'delete' || mode === 'size') row.Handle = product.handle;
    Object.assign(row, fields);
    if (!groups.has(product.id)) groups.set(product.id, []);
    groups.get(product.id).push(row);
    changes.push(...details);
  }
  let confirmation = '';
  if (mode === 'delete') {
    for (const product of products) {
      if (!deleting && product.fields.Status === 'Archived') continue;
      push(product, deleting ? {} : { Status: 'Archived' },
        [[product.handle || product.id, 'Product', product.fields.Title || product.id, deleting ? 'Delete permanently' : 'Archive']]);
    }
    if (deleting) confirmation = 'DELETE';
  } else if (mode === 'metafields') confirmation = buildMetafields(products, config.rules, push);
  else if (mode === 'size') buildSizes(config, push);
  else buildText(products, mode, config, push);
  if (!groups.size) throw new Error('No changes match your selection.');
  const rows = [...groups.values()].flat();
  const headers = [...new Set(rows.flatMap(row => Object.keys(row)))];
  const toCells = items => items.map(row => headers.map(header => Object.hasOwn(row, header)
    ? row[header] : mode === 'metafields' && header.startsWith('Metafield: ') ? '[IGNORE]' : ''));
  return { mode, headers, rows: toCells(rows), test: toCells([...groups.values()].slice(0, 3).flat()),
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
  XLSX.writeFile(book, date + '-Matrixify-' + preview.mode + (test ? '-test' : '') + '.xlsx');
  globalThis.Runs?.add(test ? 'Exported test workbook' : 'Exported Matrixify import', { items: cells.length });
}

function resetBatch() {
  uploadVersion++;
  catalog = null;
  selected.clear();
  page = 0;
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
  resetBatch();
  if (!file) return;
  const version = uploadVersion;
  get('file-status').textContent = 'Reading ' + file.name + '…';
  try {
    if (!globalThis.XLSX) throw new Error('The spreadsheet library did not load. Refresh the page and try again.');
    const buffer = await file.arrayBuffer();
    if (version !== uploadVersion) return;
    catalog = readCatalog(buffer, file.name);
    const statuses = [...new Set([...catalog.products.values()].map(p => p.fields.Status).filter(Boolean))].sort();
    options(get('status'), [['', 'All statuses'], ...statuses.map(value => [value, value])]);
    get('settings').disabled = false;
    get('file-status').textContent = file.name + ' · ' + catalog.products.size.toLocaleString() + ' products';
    renderProducts();
    renderOperation();
  } catch (error) {
    if (version !== uploadVersion) return;
    get('file-status').textContent = 'Could not read ' + file.name;
    message(error);
  }
});

get('reset').onclick = resetBatch;
get('mode').onchange = renderOperation;
get('search').oninput = get('status').onchange = () => { page = 0; renderProducts(); };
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
