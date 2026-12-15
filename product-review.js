"use strict";

const activeStatuses = [["Active & Published", "#14734a"], ["Active & Unpublished", "#3868c5"]];
const otherStatuses = [["Draft", "#8450aa"], ["Unlisted", "#98620f"], ["Archived", "#64748b"]];
const unresolvedStatus = ["Needs Review", "#ad3339"];
const reviewFields = [
  ["Description", "product", "body html"], ["Images", "product", "image src"],
  ["Season", "product", "season"], ["SKU", "variant", "variant sku"],
  ["Barcode", "variant", "variant barcode"]
];

function analyzeProducts(matrix) {
  const sourceHeaders = matrix[0] || [];
  const headers = sourceHeaders.map(value => normalized(value).replace(/^\uFEFF/, ""));
  const column = key => {
    if (key === "season") return headers.findIndex(name => /^(?:metafield:\s*)?custom\.seasons(?:\s*\[.*\])?$/.test(name));
    if (key === "variant barcode" && !headers.includes(key)) return headers.indexOf("variant barcodes");
    return headers.indexOf(key);
  };
  if (column("id") === -1 && column("handle") === -1) throw Error("Include Product ID or Handle in your export.");
  const records = matrix.slice(1).map((row, index) => ({
    number: index + 2, get: key => clean(row[column(key)]), row
  })).filter(record => record.row.some(value => clean(value)));
  const idsByHandle = new Map();
  for (const {get} of records) {
    const handle = normalized(get("handle"));
    if (!handle || !get("id")) continue;
    if (!idsByHandle.has(handle)) idsByHandle.set(handle, new Set());
    idsByHandle.get(handle).add(get("id"));
  }
  const products = new Map();
  const unresolved = [];
  for (const record of records) {
    const {get} = record;
    const handle = normalized(get("handle"));
    const ids = idsByHandle.get(handle);
    const id = get("id") || (ids?.size === 1 ? [...ids][0] : "");
    const key = id ? "id:" + id : handle && !ids ? "handle:" + handle : "";
    if (!key) { unresolved.push(record.number); continue; }
    if (!products.has(key)) products.set(key, {id, rows: []});
    products.get(key).rows.push(record);
  }
  const variants = [];
  const pubColumn = ["published: online store", "published"].find(key => column(key) >= 0);
  const hasOnlineStorePublication = Boolean(pubColumn);
  function values(rows, key) {
    return [...new Set(rows.map(row => row.get(key)).filter(Boolean))];
  }
  function options(row) {
    const result = [1, 2, 3].map(n => row.get("option" + n + " value"));
    return result.some(Boolean) ? JSON.stringify(result) : "";
  }
  for (const product of products.values()) {
    const {rows} = product;
    product.title = values(rows, "title")[0] || "";
    product.handle = values(rows, "handle")[0] || "";
    const statuses = [...new Set(values(rows, "status").map(normalized))];
    const publication = hasOnlineStorePublication ? [...new Set(values(rows, pubColumn).map(normalized))] : [];
    const [status] = statuses;
    product.status = "Needs Review";
    if (statuses.length === 1) {
      if (status === "active" && !hasOnlineStorePublication) {
        product.status = "Active";
      } else if (status === "active" && publication.length === 1) {
        if (publication[0] === "true") product.status = "Active & Published";
        if (publication[0] === "false") product.status = "Active & Unpublished";
      } else if (["draft", "unlisted", "archived"].includes(status)) {
        product.status = status[0].toUpperCase() + status.slice(1);
      }
    }
    const seasons = [...new Set(values(rows, "season").map(normalized))];
    product.season = seasons.length > 1 ? "Conflicting season values" :
      seasons[0]?.replace(/\b\w/g, letter => letter.toUpperCase()) || (column("season") < 0 ? "Season column unavailable" : "Season missing");

    const identifiedOptions = new Map();
    for (const row of rows) {
      const id = row.get("variant id"), option = options(row);
      if (id && option) {
        if (!identifiedOptions.has(option)) identifiedOptions.set(option, new Set());
        identifiedOptions.get(option).add(id);
      }
    }
    const byVariant = new Map();
    for (const row of rows) {
      const option = options(row);
      const ids = identifiedOptions.get(option);
      const id = row.get("variant id") || (ids?.size === 1 ? [...ids][0] : "");
      const sku = row.get("variant sku"), barcode = row.get("variant barcode");
      const key = id ? "id:" + id : option && !ids ? "option:" + option :
        !option && (sku || barcode) ? "code:" + JSON.stringify([sku, barcode]) : "";
      if (!key) continue;
      if (!byVariant.has(key)) byVariant.set(key, {id, product, rows: []});
      byVariant.get(key).rows.push(row);
    }
    variants.push(...byVariant.values());
  }
  const productList = [...products.values()];
  const missing = reviewFields.map(([label, level, key]) => ({
    label, level, key, available: column(key) >= 0,
    items: column(key) < 0 ? [] : (level === "product" ? productList : variants)
      .filter(item => !item.rows.some(row => row.get(key)))
  }));
  // The original checker expects the singular Barcode header.
  const duplicateHeaders = matrix[0].map((header, index) => index === column("variant barcode") ? "Variant Barcode" : header);
  const {issues} = inspectRows([duplicateHeaders, ...matrix.slice(1)], "Products");
  const reviewStatuses = [...(hasOnlineStorePublication ? activeStatuses : [["Active", "#14734a"]]), ...otherStatuses];
  if (hasOnlineStorePublication || productList.some(product => product.status === unresolvedStatus[0])) reviewStatuses.push(unresolvedStatus);
  return {sourceHeaders, column, pubColumn, hasOnlineStorePublication, reviewStatuses, products: productList, variants, missing, unresolved, rows: records.length,
    duplicates: issues.filter(issue => issue.check !== "Repeated row"),
    rowIndex: new Map(records.map(row => [row.number, row]))};
}

function reviewExportData(source, records, actionKeys) {
  const {sourceHeaders, column} = source;
  const actionColumns = new Set((actionKeys || []).map(column).filter(index => index >= 0));
  const contextColumns = ["id", "handle", "title", "variant id", "variant sku", "variant barcode"].map(column);
  const columns = actionKeys ? [...new Set([...contextColumns.filter(index => index >= 0), ...actionColumns])] :
    sourceHeaders.map((_, index) => index);
  const uniqueRows = [...new Map(records.filter(Boolean).map(record => [record.number, record])).values()]
    .sort((a, b) => a.number - b.number);
  return {
    headers: columns.map(index => sourceHeaders[index]),
    rows: uniqueRows.map(record => columns.map(index => record.row[index] ?? "")),
    highlights: columns.map(index => actionColumns.has(index))
  };
}

function reviewCompletenessExportData(source, field) {
  const productLevel = field.level === "product";
  const productKeys = ["id", "handle", "title"];
  const variantKeys = ["variant id", "variant sku", "variant barcode"];
  const records = field.items.map(item => {
    const first = item.rows[0];
    const row = first.row.slice();
    function fillContext(keys, rows) {
      for (const key of keys) {
        const index = source.column(key);
        if (index < 0 || key === field.key || clean(row[index])) continue;
        const match = rows.find(record => record.get(key));
        if (match) row[index] = match.row[index];
      }
    }
    fillContext(productKeys, productLevel ? item.rows : item.product.rows);
    if (productLevel) {
      for (const key of variantKeys) {
        const index = source.column(key);
        if (index >= 0) row[index] = "";
      }
    } else {
      fillContext(variantKeys, item.rows);
    }
    return {...first, row};
  });
  const report = reviewExportData(source, records, [field.key]);
  if (!productLevel) return report;
  const omitted = new Set(variantKeys.map(source.column).filter(index => index >= 0).map(index => source.sourceHeaders[index]));
  const columns = report.headers.flatMap((header, index) => omitted.has(header) ? [] : [index]);
  return {
    headers: columns.map(index => report.headers[index]),
    rows: report.rows.map(row => columns.map(index => row[index])),
    highlights: columns.map(index => report.highlights[index])
  };
}

function initProductReview() {
  const get = name => document.getElementById("review-" + name);
  const file = get("file"), sheet = get("sheet"), run = get("run"), message = get("message");
  const element = (tag, text, className) => {
    const node = document.createElement(tag);
    if (text !== undefined) node.textContent = text;
    if (className) node.className = className;
    return node;
  };
  const number = value => value.toLocaleString();
  function button(label, handler, className) {
    const node = element("button", label, className);
    node.type = "button";
    node.onclick = handler;
    return node;
  }
  function table(target, headers, rows) {
    const node = element("table"), header = node.createTHead().insertRow(), body = node.createTBody();
    for (const title of headers) {
      const cell = element("th", title);
      cell.scope = "col";
      header.append(cell);
    }
    for (const values of rows) {
      const row = body.insertRow();
      for (const value of values) {
        const cell = row.insertCell();
        if (value instanceof Node) cell.append(value);
        else cell.textContent = value || "—";
      }
    }
    target.replaceChildren(node);
  }
  function exportReport(title, headers, rows, highlights = []) {
    const columns = headers.flatMap((header, index) =>
      /^excel rows?$/i.test(header.trim()) ? [] : [index]
    );
    const worksheet = XLSX.utils.aoa_to_sheet([
      columns.map(index => headers[index]),
      ...rows.map(row => columns.map(index => row[index]))
    ]);
    columns.forEach((_, column) => {
      worksheet[XLSX.utils.encode_cell({r: 0, c: column})].s = {
        font: {bold: true},
        fill: {patternType: "solid", fgColor: {rgb: highlights[columns[column]] ? "FFF2A8" : "C4D79B"}}
      };
    });
    worksheet["!autofilter"] = {ref: worksheet["!ref"]};
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Report");
    const name = title.replace(/[^a-z0-9]+/gi, "_").replace(/^_+|_+$/g, "").slice(0, 100);
    const date = new Intl.DateTimeFormat("en-GB", {
      timeZone: "Asia/Kuala_Lumpur", day: "2-digit", month: "2-digit", year: "2-digit"
    }).format(new Date()).replaceAll("/", "");
    const file = "(" + date + ") Matrixify_" + (name || "Product_Review") + ".xlsx";
    XLSX.writeFile(workbook, file);
    window.Runs?.add("Exported Matrixify review report", {file, items: rows.length});
  }
  let reviewSource;
  function detail(title, headers, rows, records, actionKeys) {
    const source = reviewSource;
    const exportButton = get("detail-export");
    const exportStatus = get("detail-export-status");
    if (exportButton && exportStatus) {
      exportStatus.textContent = "";
      exportButton.disabled = !rows.length;
      exportButton.onclick = () => {
        exportStatus.textContent = "";
        try {
          const report = reviewExportData(source, records, actionKeys);
          exportReport(title, report.headers, report.rows, report.highlights);
        } catch (error) {
          exportStatus.textContent = "Could not export the report. " + error.message;
        }
      };
    }
    get("detail-title").textContent = title + " · " + number(rows.length);
    table(get("detail-table"), headers, rows);
    get("detail").hidden = false;
    get("detail").focus();
  }
  function showProducts(label, products, actionKeys) {
    const parts = label.split(" · ");
    const checks = actionKeys || [
      ...(parts.includes("Needs Review") ? ["status", reviewSource.pubColumn] : []),
      ...(parts.includes("Season missing") || parts.includes("Conflicting season values") ? ["season"] : [])
    ];
    detail(label, ["Title", "Handle", "Product ID", "Status", "Season", "Excel rows"],
      products.map(p => [p.title, p.handle, p.id, p.status, p.season, p.rows.map(row => row.number).join(", ")]),
      products.flatMap(product => product.rows), checks.length ? checks : undefined);
  }
  function bar(label, count, width, color, handler, suffix = "") {
    const node = button(undefined, handler, "review-bar");
    node.append(element("span", label), element("strong", number(count) + suffix));
    const track = element("span", undefined, "review-track");
    track.setAttribute("aria-hidden", "true");
    const fill = element("span", undefined, "review-fill");
    fill.style.width = width + "%";
    fill.style.setProperty("--bar", color);
    track.append(fill);
    node.append(track);
    node.disabled = count === 0;
    return node;
  }
  function render(result) {
    reviewSource = result;
    const {products, variants, rows, duplicates, missing, rowIndex, reviewStatuses, hasOnlineStorePublication} = result;
    get("status-title").textContent = hasOnlineStorePublication ? "Product status · Online Store" : "Product status";
    get("status-note").hidden = hasOnlineStorePublication;
    get("stats").replaceChildren(...[["Spreadsheet rows", rows], ["Unique products", products.length], ["Identified variants", variants.length]]
      .map(([label, count]) => {
        const node = element("div", undefined, "review-panel");
        node.append(element("strong", number(count)), element("span", label));
        return node;
      }));
    get("legend").replaceChildren(...reviewStatuses.map(([label, color]) => {
      const item = element("span", label), dot = element("i", undefined, "review-dot");
      dot.style.setProperty("--bar", color);
      item.prepend(dot);
      return item;
    }));
    const statusLayout = element("div", undefined, "status-layout");
    const graphic = element("div", undefined, "review-status-graphic");
    graphic.setAttribute("aria-hidden", "true");
    const key = element("div", undefined, "status-key");
    const groups = reviewStatuses.map(([label, color]) => ({
      label, color, items: products.filter(product => product.status === label)
    }));
    for (const {label, color, items} of groups) {
      const pct = products.length ? items.length * 100 / products.length : 0;
      const item = button(undefined, () => showProducts(label, items));
      const caption = element("span", label), dot = element("i", undefined, "review-dot");
      dot.style.setProperty("--bar", color);
      caption.prepend(dot);
      item.append(caption, element("strong", number(items.length) + " · " + pct.toFixed(1) + "%"));
      item.disabled = !items.length;
      key.append(item);
    }
    const statusView = get("status-view");
    const tooltip = element("div", undefined, "review-status-tooltip");
    tooltip.hidden = true;
    const tooltipLabel = element("strong");
    const tooltipValue = element("span");
    tooltip.append(tooltipLabel, tooltipValue);

    function bindStatusTooltip(mark, label, items) {
      const count = items.length;
      const percentage = products.length ? count * 100 / products.length : 0;
      const summary = number(count) + (count === 1 ? " product" : " products") + " · " + percentage.toFixed(1) + "%";
      function position(event) {
        const bounds = graphic.getBoundingClientRect();
        const x = Math.max(0, Math.min(event.clientX - bounds.left + 12, bounds.width - tooltip.offsetWidth));
        const y = event.clientY - bounds.top;
        tooltip.style.left = x + "px";
        tooltip.style.top = (y >= tooltip.offsetHeight + 8 ? y - tooltip.offsetHeight - 8 : y + 12) + "px";
      }
      mark.addEventListener("pointerenter", event => {
        tooltipLabel.textContent = label;
        tooltipValue.textContent = summary;
        tooltip.hidden = false;
        position(event);
      });
      mark.addEventListener("pointermove", position);
      mark.addEventListener("pointerleave", () => { tooltip.hidden = true; });
    }

    function drawStatus() {
      tooltip.hidden = true;
      graphic.replaceChildren(tooltip);
      if (statusView?.value === "columns") {
        const columns = element("div", undefined, "review-status-columns");
        const max = Math.max(1, ...groups.map(group => group.items.length));
        for (const {label, color, items} of groups) {
          const track = element("span", undefined, "review-status-column");
          const fill = element("span");
          fill.style.height = items.length * 100 / max + "%";
          fill.style.backgroundColor = color;
          bindStatusTooltip(track, label, items);
          track.append(fill);
          columns.append(track);
        }
        graphic.append(columns);
        return;
      }
      const ring = element("div", undefined, "review-pie");
      const ns = "http://www.w3.org/2000/svg";
      const svg = document.createElementNS(ns, "svg");
      svg.setAttribute("viewBox", "0 0 200 200");
      const slices = groups.filter(group => group.items.length);
      const segments = slices.length ? slices : [{items: [], color: "#e8edf5"}];
      let offset = 0;
      for (const {label, items, color} of segments) {
        const share = slices.length ? items.length * 100 / products.length : 100;
        const arc = document.createElementNS(ns, "circle");
        for (const [name, value] of Object.entries({
          cx: 100, cy: 100, r: 78, fill: "none", stroke: color, "stroke-width": 30, pathLength: 100
        })) arc.setAttribute(name, value);
        if (segments.length > 1) {
          const gap = Math.min(1.2, share * .35);
          const cap = share >= 12 ? 3.1 : 0;
          arc.setAttribute("stroke-linecap", cap ? "round" : "butt");
          arc.setAttribute("stroke-dasharray", (share - gap - 2 * cap) + " 100");
          arc.setAttribute("stroke-dashoffset", -(offset + gap / 2 + cap));
        }
        if (label) bindStatusTooltip(arc, label, items);
        svg.append(arc);
        offset += share;
      }
      const center = element("div", undefined, "review-pie-total");
      center.append(element("small", "Total Products"), element("strong", number(products.length)));
      ring.append(svg, center);
      graphic.append(ring);
    }
    if (statusView) statusView.onchange = drawStatus;
    statusLayout.append(graphic, key);
    get("status").replaceChildren(statusLayout);
    drawStatus();
    const seasons = Map.groupBy(products, p => p.season);
    const maxSeason = Math.max(1, ...Array.from(seasons.values(), items => items.length));
    const sortedSeasons = [...seasons].sort(([a], [b]) => a.localeCompare(b));
    const seasonView = get("season-view");
    function drawSeasons() {
      const columns = seasonView.value === "columns";
      get("legend").hidden = columns;
      get("seasons").classList.toggle("season-columns", columns);
      get("seasons").replaceChildren(...sortedSeasons.map(([label, items]) => {
        if (columns) {
          const column = button(undefined, () => showProducts(label, items), "season-column");
          const track = element("span", undefined, "season-column-track");
          const fill = element("span", undefined, "season-column-fill");
          fill.style.height = (items.length * 100 / maxSeason) + "%";
          track.append(fill);
          column.append(element("strong", number(items.length)), track, element("span", label, "season-column-label"));
          return column;
        }
        const node = element("div", undefined, "season-row");
        const track = element("div", undefined, "season-track");
        track.style.width = (items.length * 100 / maxSeason) + "%";
        for (const [status, color] of reviewStatuses) {
          const group = items.filter(product => product.status === status);
          if (!group.length) continue;
          const segment = button("", () => showProducts(label + " · " + status, group));
          segment.style.flex = String(group.length);
          segment.style.setProperty("--bar", color);
          segment.title = status + " · " + group.length;
          segment.setAttribute("aria-label", label + " · " + segment.title);
          track.append(segment);
        }
        node.append(button(label + " · " + items.length, () => showProducts(label, items), "season-total"), track);
        return node;
      }));
    }
    seasonView.onchange = drawSeasons;
    drawSeasons();

    const qualityExportStatus = get("quality-export-status");
    qualityExportStatus.textContent = "";
    const completeness = missing.filter(field => field.label !== "Images").map(field => {
      const total = field.level === "product" ? products.length : variants.length;
      const count = total - field.items.length;
      const percent = total ? count * 100 / total : 0;
      const display = total ? (field.items.length ? Math.min(99.9, Number(percent.toFixed(1))) : 100) + "%" : "—";
      const tile = element("div", undefined, "review-quality-tile");
      const ring = element("div", undefined, "review-quality-ring");
      const meta = element("div", undefined, "review-quality-meta");
      ring.style.setProperty("--complete", (field.available ? percent : 0) + "%");
      ring.append(element("strong", field.available ? display : "—"));
      meta.append(element("strong", field.label));
      if (field.available) {
        meta.append(element("span", number(count) + " / " + number(total) + " complete"),
          element("span", number(field.items.length) + " missing " + (field.level === "product" ? "products" : "variants")));
        const track = element("span", undefined, "review-quality-track");
        const fill = element("span");
        fill.style.width = percent + "%";
        track.append(fill);
        meta.append(track);
      } else {
        meta.append(element("span", "Column unavailable"));
      }
      const download = button("Download report", () => {
        qualityExportStatus.textContent = "";
        try {
          const report = reviewCompletenessExportData(result, field);
          exportReport("Missing " + field.label, report.headers, report.rows, report.highlights);
        } catch (error) {
          qualityExportStatus.textContent = "Could not export the " + field.label.toLowerCase() + " report. " + error.message;
        }
      }, "review-quality-export");
      download.setAttribute("aria-label", "Download missing " + field.label.toLowerCase() + " report");
      download.disabled = !field.available || !field.items.length;
      meta.append(download);
      tile.append(ring, meta);
      return tile;
    });
    get("quality")?.replaceChildren(...completeness);

    const fieldChoices = missing.filter(field => field.available).map(field => {
      const label = element("label"), checkbox = element("input");
      checkbox.type = "checkbox";
      checkbox.checked = true;
      label.append(checkbox, " " + field.label);
      checkbox.onchange = drawMissing;
      return {label, checkbox, field};
    });
    function drawMissing() {
      const shown = fieldChoices.filter(choice => choice.checkbox.checked).map(choice => choice.field)
        .sort((a, b) => b.items.length - a.items.length);
      const max = Math.max(1, ...shown.map(field => field.items.length));
      get("missing").replaceChildren(...shown.map(({label, level, key, items}) =>
        bar(label + (level === "product" ? " · Products" : " · Variants"), items.length, items.length * 100 / max, "#aa5830", () => {
          if (level === "product") return showProducts("Missing " + label, items, [key]);
          detail("Missing " + label, ["Title", "Handle", "Variant ID", "SKU", "Barcode", "Excel rows"],
            items.map(v => [v.product.title, v.product.handle, v.id, v.rows.find(r => r.get("variant sku"))?.get("variant sku"),
              v.rows.find(r => r.get("variant barcode"))?.get("variant barcode"), v.rows.map(r => r.number).join(", ")]), items.flatMap(variant => variant.rows), [key]);
        })));
    }
    get("fields").replaceChildren(...fieldChoices.map(choice => choice.label));
    const unavailable = missing.filter(field => !field.available).map(field => field.label);
    get("unavailable").textContent = unavailable.length ? "Columns unavailable in this export: " + unavailable.join(", ") : "";
    drawMissing();
    get("duplicate-count").textContent = number(duplicates.length) + " duplicate identifier groups";
    const duplicateGroups = [...Map.groupBy(duplicates, issue => issue.check)]
      .sort((a, b) => b[1].length - a[1].length);
    const maxDuplicates = Math.max(1, ...duplicateGroups.map(([, items]) => items.length));
    function drawDuplicateTable(items) {
      table(get("duplicates"), ["Check", "Identifier", "Records"], items.map(issue => [
        button(issue.check, () => detail(issue.check + " · " + issue.value,
          ["Excel row", "Title", "Handle", "Product ID", "Variant ID", "SKU", "Barcode"],
          issue.rows.map(row => {
            const record = rowIndex.get(row);
            return [String(row), ...["title", "handle", "id", "variant id", "variant sku", "variant barcode"].map(key => record?.get(key))];
          }), issue.rows.map(row => rowIndex.get(row)),
          ({
            "Product handle on different records": ["handle"],
            "Product ID with different handles": ["id", "handle"],
            "Variant ID on different products": ["variant id", "id"]
          })[issue.check] ?? [issue.check.toLowerCase()])),
        issue.value, number(issue.count)
      ]));
    }
    const duplicateChart = get("duplicate-chart");
    duplicateChart.replaceChildren(...duplicateGroups.map(([label, items]) =>
      bar(label, items.length, items.length * 100 / maxDuplicates, "#7748a4", event => {
        const current = event.currentTarget;
        const selected = current.getAttribute("aria-pressed") === "true";
        for (const control of duplicateChart.children) control.setAttribute("aria-pressed", "false");
        if (!selected) current.setAttribute("aria-pressed", "true");
        drawDuplicateTable(selected ? duplicates : items);
      })));
    for (const control of duplicateChart.children) control.setAttribute("aria-pressed", "false");
    drawDuplicateTable(duplicates);
    get("detail").hidden = true;
    get("results").hidden = false;
  }

  let workbook, filename, revision = 0;
  file.onchange = async () => {
    const current = ++revision, selected = file.files[0];
    workbook = undefined;
    run.disabled = sheet.disabled = true;
    sheet.replaceChildren();
    get("results").hidden = true;
    if (!selected) { message.textContent = "Choose an Excel or CSV file."; return; }
    message.textContent = "Reading " + selected.name + "…";
    try {
      const csv = /\.csv$/i.test(selected.name);
      const input = csv ? (await selected.text()).replace(/^\uFEFF/, "") : await selected.arrayBuffer();
      if (current !== revision) return;
      workbook = XLSX.read(input, {type: csv ? "string" : "array", raw: csv});
      const recognized = workbook.SheetNames.find(name => /^products?$/i.test(name));
      const candidates = workbook.SheetNames.filter(name => !/^(?:smart |custom )?collections?$/i.test(name));
      if (!candidates.length) throw Error("Choose a Matrixify Products export.");
      sheet.replaceChildren(...candidates.map(name => new Option(name, name)));
      if (recognized) sheet.value = recognized;
      filename = selected.name;
      run.disabled = sheet.disabled = false;
      message.textContent = filename + " · Choose the Products worksheet, then review.";
    } catch (error) {
      if (current === revision) message.textContent = "Could not read the Products export. " + error.message;
    }
  };
  sheet.onchange = () => { get("results").hidden = true; message.textContent = filename + " · " + sheet.value; };
  run.onclick = () => {
    try {
      const worksheet = workbook.Sheets[sheet.value];
      const matrix = XLSX.utils.sheet_to_json(worksheet, {header:1, defval:"", raw:false, range:0, blankrows:true});
      const headers = (matrix[0] || []).map(normalized);
      if (!/^products?$/i.test(sheet.value) && !headers.some(header => /^(?:variant (?:id|sku|barcodes?)|body html|published: online store|status)$/.test(header))) {
        throw Error("Select a Products worksheet with product or variant columns.");
      }
      const started = Date.now(), result = analyzeProducts(matrix);
      render(result);
      message.textContent = filename + " · " + sheet.value + (result.unresolved.length ?
        " · Rows with missing or ambiguous product identity: " + result.unresolved.join(", ") : "");
      window.Runs?.add("Reviewed Matrixify Products", {file: filename, items: result.products.length, started});
    } catch (error) {
      get("results").hidden = true;
      message.textContent = error.message;
    }
  };
}
if (typeof document !== "undefined") initProductReview();
