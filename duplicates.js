"use strict";

const clean = value => String(value ?? "").trim();
const normalized = value => clean(value).toLowerCase();
const collectionSheet = name => /^(?:(?:smart|custom) )?collections?$/i.test(name);
const handleKey = "handle";

function inspectRows(matrix, sheetName, extraColumn = "") {
  const headers = (matrix[0] || []).map(normalized);
  const column = name => {
    const index = headers.indexOf(name);
    return index < 0 && name === "variant barcode" ? headers.indexOf("variant barcodes") : index;
  };
  const has = name => column(name) >= 0;
  const productSheet = /^products?$/i.test(sheetName) ||
    ["variant id", "variant sku", "variant barcode"].some(has);
  const records = matrix.slice(1).map((values, index) => ({ values, row: index + 2 }))
    .filter(({ values }) => values.some(value => clean(value) !== ""));
  const groups = new Map();

  function add(check, value, record, identity, foldCase = false) {
    const key = foldCase ? normalized(value) : clean(value);
    if (!key) return;
    const groupKey = JSON.stringify([check, key]);
    if (!groups.has(groupKey)) groups.set(groupKey, { check, value: clean(value), ids: new Set(), rows: [] });
    const group = groups.get(groupKey);
    group.ids.add(identity);
    group.rows.push(record.row);
  }

  const idsByHandle = new Map();
  for (const { values } of records) {
    const handle = normalized(values[column(handleKey)]);
    const id = clean(values[column("id")]);
    if (handle && id) {
      if (!idsByHandle.has(handle)) idsByHandle.set(handle, new Set());
      idsByHandle.get(handle).add(id);
    }
  }

  const variantIdsByOptions = new Map();
  function productIdentity(id, handle) {
    const matchingIds = idsByHandle.get(normalized(handle));
    return id || (matchingIds?.size === 1 ? [...matchingIds][0] : "") ||
      (handle ? "handle:" + normalized(handle) : "");
  }
  function optionsKey(values) {
    const options = [1, 2, 3].map(n => clean(values[column("option" + n + " value")]));
    return options.some(Boolean) ? JSON.stringify(options) : "";
  }
  if (productSheet) {
    for (const { values } of records) {
      const id = clean(values[column("variant id")]);
      const options = optionsKey(values);
      if (!id || !options) continue;
      const product = productIdentity(clean(values[column("id")]), clean(values[column(handleKey)]));
      if (!product) continue;
      const key = JSON.stringify([product, options]);
      if (!variantIdsByOptions.has(key)) variantIdsByOptions.set(key, new Set());
      variantIdsByOptions.get(key).add(id);
    }
  }

  for (const record of records) {
    const get = name => clean(record.values[column(name)]);
    const id = get("id");
    const handle = get(handleKey);
    const product = productIdentity(id, handle);
    const entity = productSheet ? "Product" : "Collection";
    if (productSheet || collectionSheet(sheetName)) {
      if (product && handle) add(entity + " handle on different records", handle, record, product, true);
      if (id && handle) add(entity + " ID with different handles", id, record, normalized(handle));
    }
    if (productSheet) {
      const variantId = get("variant id");
      const options = optionsKey(record.values);
      const matchingVariants = options && variantIdsByOptions.get(JSON.stringify([product, options]));
      const resolvedId = variantId || (matchingVariants?.size === 1 ? [...matchingVariants][0] : "");
      const variant = resolvedId ? "id:" + resolvedId : options ? "options:" + options : "";
      if (variantId && product) add("Variant ID on different products", variantId, record, product);
      for (const [field, label] of [["variant sku", "Variant SKU"], ["variant barcode", "Variant barcode"]]) {
        const value = get(field);
        if (variantId || product) {
          // Missing variant IDs/options can still reveal reuse across different products.
          const identity = JSON.stringify([product, variant || "unidentified variant"]);
          add(label, value, record, identity);
        }
      }
    }
    const signature = JSON.stringify(headers.map((name, index) =>
      name && name !== "row #" && name !== "top row" ? clean(record.values[index]) : ""));
    add("Repeated row", signature, record, record.row);
    if (extraColumn) add("Repeated values in " + extraColumn, get(normalized(extraColumn)), record, record.row);
  }

  const issues = [...groups.values()].filter(group => group.ids.size > 1).map(group => ({
    check: group.check, value: group.check === "Repeated row" ? "Matching row contents" : group.value,
    count: group.ids.size, rows: group.rows
  })).sort((a, b) => a.check.localeCompare(b.check) || a.rows[0] - b.rows[0]);
  return { issues, scanned: records.length };
}

function planDuplicateDeletes(matrix, sheetName, issues) {
  const headers = (matrix[0] || []).map(normalized);
  const column = key => headers.indexOf(key);
  const products = /^products?$/i.test(sheetName);
  const collectionName = /^(smart|custom) collections?$/i.exec(sheetName)?.[1];
  const targetSheet = products ? "Products" : collectionName ?
    collectionName[0].toUpperCase() + collectionName.slice(1).toLowerCase() + " Collections" : "";
  const targets = new Map(), variantsByProduct = new Map();
  const knownVariantOwners = new Map();
  const numericId = value => /^\d+$/.test(value) && !/^0+$/.test(value);
  const rows = matrix.slice(1).map(row => ({
    id: clean(row[column("id")]), variant: clean(row[column("variant id")]),
    handle: clean(row[column("handle")]), title: clean(row[column("title")])
  }));
  for (const {id, variant} of rows) {
    if (!numericId(id) || !numericId(variant)) continue;
    if (!variantsByProduct.has(id)) variantsByProduct.set(id, new Set());
    variantsByProduct.get(id).add(variant);
    if (!knownVariantOwners.has(variant)) knownVariantOwners.set(variant, new Set());
    knownVariantOwners.get(variant).add(id);
  }
  const groups = new Map();
  for (const issue of issues) {
    const type = /^(Product|Collection) handle on different records$/.test(issue.check) ? "record" :
      products && /^Variant (SKU|barcode)$/.test(issue.check) ? "variant" : "";
    if (!targetSheet || !type) continue;
    const members = new Map();
    let verified = true;
    for (const rowNumber of issue.rows) {
      const record = rows[rowNumber - 2];
      if (!record || !numericId(record.id) || (type === "variant" &&
        (!numericId(record.variant) || knownVariantOwners.get(record.variant)?.size !== 1))) {
        verified = false;
        break;
      }
      const key = type === "variant" ? "variant:" + record.variant : "record:" + record.id;
      if (!members.has(key)) members.set(key, { ...record, key, type, rowNumber });
    }
    if (!verified || members.size < 2) continue;
    groups.set(issue, [...members.keys()]);
    for (const [key, record] of members) {
      if (!targets.has(key) || record.rowNumber < targets.get(key).rowNumber) targets.set(key, record);
    }
  }
  return {targetSheet, targets, groups, variantsByProduct};
}

function automaticDuplicateDeletes(plan, visible) {
  const groups = visible.flatMap(issue => plan.groups.has(issue) ? [plan.groups.get(issue)] : []);
  const candidates = [...new Set(groups.flat())].map(key => plan.targets.get(key));
  const selected = new Set();
  if (new Set(candidates.map(record => record.type)).size > 1) {
    return {selected, remaining:groups.length, mixed:true};
  }
  const groupCounts = new Map();
  const memberships = new Map();
  for (const members of plan.groups.values()) {
    groupCounts.set(members, members.length);
    for (const key of members) {
      if (!memberships.has(key)) memberships.set(key, []);
      memberships.get(key).push(members);
    }
  }
  const variantsLeft = new Map([...plan.variantsByProduct].map(([id, variants]) => [id, variants.size]));
  // Prefer keeping the earliest eligible record in the workbook.
  candidates.sort((a, b) => b.rowNumber - a.rowNumber);
  for (const {key, id, type} of candidates) {
    const groupsForRecord = memberships.get(key);
    if (groupsForRecord.some(group => groupCounts.get(group) <= 1)) continue;
    if (type === "variant" && variantsLeft.get(id) <= 1) continue;
    selected.add(key);
    for (const group of groupsForRecord) groupCounts.set(group, groupCounts.get(group) - 1);
    if (type === "variant") variantsLeft.set(id, variantsLeft.get(id) - 1);
  }
  return {selected, remaining:groups.filter(group => groupCounts.get(group) > 1).length, mixed:false};
}

function duplicateDeleteRows(plan, selected) {
  const records = [...selected].map(key => plan.targets.get(key));
  if (!records.length) throw Error("No eligible duplicate records to export.");
  if (records.some(record => !record || record.type !== records[0].type)) {
    throw Error("Export product or collection deletions and variant deletions separately.");
  }
  for (const members of plan.groups.values()) {
    if (members.every(key => selected.has(key))) throw Error("Leave at least one record unselected in every duplicate group.");
  }
  if (records[0].type === "record") return [["ID", "Command"], ...records.map(record => [record.id, "DELETE"])];
  const selectedVariants = new Set(records.map(record => record.variant));
  for (const {id} of records) {
    if ([...plan.variantsByProduct.get(id)].every(variant => selectedVariants.has(variant))) {
      throw Error("Keep at least one variant in each affected product in this export.");
    }
  }
  records.sort((a, b) => a.id.localeCompare(b.id));
  return [["ID", "Command", "Variant ID", "Variant Command"],
    ...records.map(record => [record.id, "UPDATE", record.variant, "DELETE"])];
}

function initialize() {
  const get = id => document.getElementById(id);
  const fileInput = get("workbook");
  const sheetSelect = get("worksheet");
  const extra = get("extra");
  const filter = get("filter");
  const scan = get("scan");
  const status = get("status");
  let workbook;
  let filename;
  let issues = [], deletePlan;
  let selected = new Set();
  const openGroups = new Set();
  const exportDelete = get("export-delete"), deleteStatus = get("delete-status");
  let revision = 0;

  function message(text, error = false) {
    status.hidden = false;
    status.className = error ? "error" : "muted";
    status.textContent = text;
  }

  function readSheet() {
    const sheet = workbook.Sheets[sheetSelect.value];
    if (!sheet?.["!ref"]) return [];
    return XLSX.utils.sheet_to_json(sheet, { header: 1, range: 0, raw: false, defval: "", blankrows: true });
  }

  function prepareSheet() {
    get("results").hidden = true;
    const headers = (readSheet()[0] || []).map(clean).filter(Boolean);
    extra.replaceChildren(new Option("None", ""), ...[...new Set(headers)].map(name => new Option(name, name)));
    extra.disabled = !headers.length;
    scan.disabled = !headers.length;
    message(headers.length ? "Ready to check " + sheetSelect.value + "." : "This sheet has no column headers.");
  }

  fileInput.onchange = async () => {
    const version = ++revision;
    workbook = null;
    get("results").hidden = true;
    scan.disabled = extra.disabled = sheetSelect.disabled = true;
    sheetSelect.replaceChildren();
    extra.replaceChildren();
    const file = fileInput.files[0];
    if (!file) { status.hidden = true; return; }
    message("Opening " + file.name + "…");
    try {
      const csv = /\.csv$/i.test(file.name);
      const input = csv ? (await file.text()).replace(/^\uFEFF/, "") : await file.arrayBuffer();
      if (version !== revision) return;
      workbook = XLSX.read(input, { type: csv ? "string" : "array", raw: csv });
      filename = file.name;
      sheetSelect.replaceChildren(...workbook.SheetNames.map(name => new Option(name, name)));
      if (workbook.Sheets.Products) sheetSelect.value = "Products";
      sheetSelect.disabled = false;
      prepareSheet();
    } catch {
      if (version === revision) message("Could not open this workbook. Choose a Matrixify XLSX or CSV export.", true);
    }
  };

  function render() {
    const body = get("issues");
    body.replaceChildren();
    const visible = issues.filter(issue => !filter.value || issue.check === filter.value);
    const automatic = automaticDuplicateDeletes(deletePlan, visible);
    selected = automatic.selected;
    for (const issue of visible) {
      const row = body.insertRow();
      const shownRows = issue.rows.slice(0, 20).join(", ");
      for (const value of [issue.check, issue.value, issue.count,
        issue.rows.length > 20 ? shownRows + " …" : shownRows]) {
        row.insertCell().textContent = value;
      }
      const actions = row.insertCell();
      const members = deletePlan?.groups.get(issue);
      if (!members) {
        actions.textContent = "Report only";
        continue;
      }
      const review = document.createElement("details");
      review.open = openGroups.has(issue);
      review.ontoggle = () => review.open ? openGroups.add(issue) : openGroups.delete(issue);
      const summary = document.createElement("summary");
      const count = members.filter(key => selected.has(key)).length;
      summary.textContent = count ? count + " to delete · View records" : "View records";
      review.append(summary);
      for (const key of members) {
        const record = deletePlan.targets.get(key);
        const line = document.createElement("div");
        const removing = selected.has(key);
        line.className = removing ? "delete-choice is-removing" : "delete-choice";
        const identity = record.type === "variant" ? "Variant " + record.variant + " · Product " + record.id : "ID " + record.id;
        line.textContent = (removing ? "Delete " : "Keep ") + identity +
          (record.title || record.handle ? " · " + (record.title || record.handle) : "");
        review.append(line);
      }
      actions.append(review);
    }
    if (!visible.length) {
      const cell = body.insertRow().insertCell();
      cell.colSpan = 5;
      cell.textContent = "No duplicate groups found for these checks.";
    }
    refreshDelete(automatic);
  }

  function refreshDelete(automatic) {
    if (!exportDelete || !deleteStatus) return;
    const preview = get("delete-preview");
    preview.replaceChildren();
    for (const key of selected) {
      const record = deletePlan.targets.get(key);
      const item = document.createElement("li");
      item.textContent = record.type === "variant" ?
        "Variant " + record.variant + " · Product " + record.id : "ID " + record.id;
      preview.append(item);
    }
    exportDelete.disabled = true;
    if (automatic.mixed) {
      deleteStatus.textContent = "Choose a product, collection or variant check from Show to export one record type at a time.";
      return;
    }
    deleteStatus.textContent = selected.size ? selected.size + " duplicate " + (selected.size === 1 ? "record" : "records") +
      " ready to export." : "No eligible duplicate records to export.";
    if (automatic.remaining) {
      deleteStatus.textContent += " " + automatic.remaining +
        (automatic.remaining === 1 ? " group still contains duplicates" : " groups still contain duplicates") +
        " after applying the keep rules.";
    }
    if (!selected.size) return;
    try {
      duplicateDeleteRows(deletePlan, selected);
      exportDelete.disabled = false;
    } catch (error) {
      deleteStatus.textContent += " " + error.message;
    }
  }

  if (exportDelete) exportDelete.onclick = () => {
    try {
      const rows = duplicateDeleteRows(deletePlan, selected);
      const book = XLSX.utils.book_new();
      const sheet = XLSX.utils.aoa_to_sheet(rows);
      rows[0].forEach((header, column) => {
        const cell = sheet[XLSX.utils.encode_cell({r: 0, c: column})];
        cell.s = {
          font: {bold: true},
          fill: {patternType: "solid", fgColor: {rgb: header.endsWith("Command") ? "FFC7CE" : "C4D79B"}}
        };
      });
      XLSX.utils.book_append_sheet(book, sheet, deletePlan.targetSheet);
      const date = new Intl.DateTimeFormat("en-GB", {timeZone:"Asia/Kuala_Lumpur", day:"2-digit", month:"2-digit", year:"2-digit"}).format(new Date()).replaceAll("/", "");
      const file = "(" + date + ") Matrixify_Duplicate_Delete.xlsx";
      XLSX.writeFile(book, file);
      window.Runs?.add("Exported Matrixify duplicate deletions", {file, items: rows.length - 1});
    } catch (error) {
      deleteStatus.textContent = error.message;
    }
  };

  sheetSelect.onchange = prepareSheet;
  extra.onchange = () => { get("results").hidden = true; };
  filter.onchange = render;
  scan.onclick = () => {
    const started = Date.now();
    const matrix = readSheet();
    const result = inspectRows(matrix, sheetSelect.value, extra.value);
    issues = result.issues;
    selected.clear();
    openGroups.clear();
    deletePlan = planDuplicateDeletes(matrix, sheetSelect.value, issues);
    const checks = [...new Set(issues.map(issue => issue.check))];
    filter.replaceChildren(new Option("All checks", ""), ...checks.map(check => new Option(check, check)));
    message(sheetSelect.value + " · " + result.scanned + " rows checked · " + issues.length + " duplicate groups");
    get("results").hidden = false;
    render();
    window.Runs?.add("Checked Matrixify duplicates", { file: filename, items: result.scanned, started });
  };
}

if (typeof document !== "undefined" && document.getElementById("workbook")) initialize();
