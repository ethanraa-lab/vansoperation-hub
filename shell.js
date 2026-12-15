/* Shared shell: sidebar, page list, run log.
   To add a tool page: set its href below, then copy soon.html and replace the content. */
(function () {
  const ICONS = `<svg width="0" height="0" style="position:absolute" aria-hidden="true">
  <symbol id="home" viewBox="0 0 24 24"><path d="M3 11l9-8 9 8v9a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z"/></symbol>
  <symbol id="workspace-meeting" viewBox="0 0 24 24"><circle cx="12" cy="2.55" r="1.65"/><circle cx="4.4" cy="7.6" r="1.65"/><circle cx="19.6" cy="7.6" r="1.65"/><path d="M8.2 8.45v-.9c0-1 1.7-1.7 3.8-1.7s3.8.7 3.8 1.7v.9M6.1 12.1l.9-2.4h10l.9 2.4M5.7 15.25h12.6M12 15.25v7.65M7.9 22.9l-.8-4.3c-.3-1.3-1.3-2.1-2.7-2.1h-.2v-2.4L3 13.2m2.95 9.7-1.2-4.4H2.7c-.9 0-1.4-.5-1.4-1.4v-4.6a2.1 2.1 0 0 1 4.1-.55h2.9a.84.84 0 0 1 0 1.68H4.2m11.9 9.27.8-4.3c.3-1.3 1.3-2.1 2.7-2.1h.2v-2.4l1.2-.9m-2.95 9.7 1.2-4.4h2.05c.9 0 1.4-.5 1.4-1.4v-4.6a2.1 2.1 0 0 0-4.1-.55h-2.9a.84.84 0 0 0 0 1.68h4.1M8.3 13.63h2.6L12 9.7l1.1 3.93h2.6"/></symbol>
  <symbol id="layers" viewBox="0 0 24 24"><path d="M12 3l9 5-9 5-9-5z"/><path d="M3 13l9 5 9-5"/></symbol>
  <symbol id="grid" viewBox="0 0 24 24"><rect x="4" y="4" width="7" height="7" rx="1.5"/><rect x="13" y="4" width="7" height="7" rx="1.5"/><rect x="4" y="13" width="7" height="7" rx="1.5"/><rect x="13" y="13" width="7" height="7" rx="1.5"/></symbol>
  <symbol id="image" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="2.5"/><circle cx="9" cy="10" r="1.6"/><path d="M3 17l5-5 4 4 3-3 6 6"/></symbol>
  <symbol id="link" viewBox="0 0 24 24"><path d="M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1"/><path d="M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1"/></symbol>
  <symbol id="history" viewBox="0 0 24 24"><path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/><path d="M12 7v5l3 2"/></symbol>
  <symbol id="sliders" viewBox="0 0 24 24"><path d="M4 6h8M18 6h2M4 12h2M12 12h8M4 18h10M20 18h0"/><circle cx="15" cy="6" r="2.2"/><circle cx="9" cy="12" r="2.2"/><circle cx="17" cy="18" r="2.2"/></symbol>
  <symbol id="sparkle" viewBox="0 0 24 24"><path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z"/><path d="M19 16v4M17 18h4"/></symbol>
  <symbol id="plus" viewBox="0 0 24 24"><path d="M12 5v14M5 12h14"/></symbol>
  <symbol id="arrow" viewBox="0 0 24 24"><path d="M5 12h14M13 6l6 6-6 6"/></symbol>
  <symbol id="check" viewBox="0 0 24 24"><path d="M5 12.5l4.5 4.5L19 7.5"/></symbol>
  <symbol id="clock" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></symbol>
  <symbol id="done" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M8 12.5l3 3 5-6"/></symbol>
  <symbol id="listing-network" viewBox="0 0 24 24" stroke-width="1.35"><circle cx="11" cy="12" r="3"/><circle cx="4" cy="4" r="2.8"/><circle cx="20" cy="7.5" r="2.3"/><circle cx="19" cy="19.5" r="2.8"/><circle cx="4" cy="21" r="2"/><circle cx="11" cy="5.5" r="1.15"/><path d="m6 6 3 3.7m5 1 3.9-2m-4.8 5.5 3.8 3.5m-8.1-2.9-3.4 4.7m5.6-13v2.4"/></symbol>
  <symbol id="collection-stack" viewBox="0 0 24 24" stroke-width="1.35"><rect x="4" y="10.5" width="16" height="10" rx="1.6" stroke-width="2"/><path d="M6 6.6h12M8 2.7h8" stroke-width="2"/></symbol>
  <symbol id="matrixify-inspect" viewBox="0 0 24 24" stroke-width="1.35"><path d="M13 20H5l-3-3V3a1 1 0 0 1 1-1h13a1 1 0 0 1 1 1v7M2 16h4v4M5 5.5h9M5 9h9m-9 3.5h5"/><circle cx="15.9" cy="14.5" r="4.5"/><path d="m18.9 18 3.1 3.1a1 1 0 0 1-1.4 1.4l-3.2-3.2"/></symbol>
  <symbol id="duplicate-transfer" viewBox="0 0 24 24" stroke-width="1.35"><rect x="1.5" y="2" width="16" height="11" rx="1.1"/><path d="M1.5 5h16M4 8h4v3H4zm7 0h4v3h-4zM5 15v3h5m-2-2 2 2-2 2"/><rect x="11" y="13" width="11.5" height="9" rx="1"/><path d="M11 16h11.5m-9 2h4v2h-4z"/></symbol>
  <symbol id="marketplace-packages" viewBox="0 0 24 24" stroke-width="1.35"><path d="M2 12h9v10H2zm9 0h10v4.5M11 22h5.8M2 12l3-3h3m8 0h2l3 3M7.5 5l3-3h6l3 3v4M7.5 5h12m-12 0v6.8m4-6.8 3-3m-3 3v3.5h3V5l3-3"/><circle cx="20" cy="19.5" r="3"/><path d="m18.7 19.5 1 1 1.7-1.8"/></symbol>
</svg>`;
  window.PAGES = {
    dashboard:   { label: "Dashboard",                icon: "workspace-meeting",    href: "workspace.html#workspace",                   desc: "" },
    batches:     { label: "Listing Batches",          icon: "layers",  href: "soon.html?p=batches",          desc: "Track every listing batch from SAP and DAM data to Shopify import." },
    hub:         { label: "Vans Listing Hub",         icon: "listing-network",    href: "listinghub.html",              desc: "Merge SAP and DAM for Matrixify" },
    "product-review": { label: "Matrixify Product Review", icon: "matrixify-inspect", href: "product-review.html", desc: "Review product status, seasons, missing fields, and duplicate identifiers" },
    "matrixify-editor": { label: "Matrixify Editor", icon: "sliders", href: "matrixify-editor.html", desc: "Prepare focused Matrixify product imports." },
    duplicates:  { label: "Matrixify Duplicate Checker", icon: "duplicate-transfer", href: "duplicates.html", desc: "Check Matrixify exports for duplicate records" },
    collections: { label: "Collection Standardizer",    icon: "collection-stack", href: "collections.html",      desc: "Compare MY and SG collection rules and export SG changes" },
    images:      { label: "Vans Image Workbench",     icon: "image",   href: "vans_image.html",           desc: "Find and arrange product images by item code." },
    "product-detail": { label: "Vans Product Detail", icon: "grid", href: "productfinder.html", desc: "Find Vans titles, descriptions and PDP details" },
    sku:         { label: "Vans Shopify Stock Sync", icon: "link",    href: "soon.html?p=sku",              desc: "Map and sync SKUs with eRetail." },
    "timberland-images": { label: "Timberland Image Workbench", icon: "image", href: "timberland_image.html", desc: "Find Timberland product images by item code." },
    "timberland-stock": { label: "Timberland Shopify Stock Sync", icon: "link", href: "soon.html?p=timberland-stock", desc: "Prepare Timberland stock-sync files after confirming the channel mapping." },
    "columbia-images": { label: "Columbia Image Workbench", icon: "image", href: "columbia_image.html", desc: "Find and arrange Columbia images by style and colour." },
    "columbia-stock": { label: "Columbia Shopify Stock Sync", icon: "link", href: "soon.html?p=columbia-stock", desc: "Prepare Columbia stock-sync files after confirming the channel mapping." },
    history:     { label: "Run History",              icon: "history", href: "run-history.html",          desc: "Review activity recorded by the hub." },
    settings:    { label: "Settings",                 icon: "sliders", href: "soon.html?p=settings",         desc: "Mapping presets, channel codes and naming rules in one place." }
  };
  window.PAGES["marketplace-stock"] = { label: "Marketplace Stock Sync", icon: "marketplace-packages", href: "stock-sync.html", desc: "Convert supported channel exports to eRetail SkuChannel files." };

  window.PAGES.home = { label: "Home", icon: "home", href: "workspace.html#home" };
  const GROUPS = [
    ["shopify", "Shopify", "layers", ["hub", "product-detail", "product-review", "duplicates", "matrixify-editor"]],
    ["image-workbench", "Image Workbench", "image", ["images", "timberland-images", "columbia-images"]],
    ["shared-tools", "Shared tools", "link", ["marketplace-stock"]]
  ];
  const planned = new Set();
  const stockPages = ["sku", "timberland-stock", "columbia-stock"];
  const cur = document.body.dataset.page, P = window.PAGES;
  const sectionPage = cur === "dashboard";
  const active = sectionPage ? (location.hash && location.hash !== "#home" ? "dashboard" : "home") :
    stockPages.includes(cur) ? "marketplace-stock" : cur;
  document.body.insertAdjacentHTML("afterbegin", sectionPage ? ICONS.replace('id="home"', 'id="nav-home"') : ICONS);
  const side = document.getElementById("side");
  const icon = name => `<svg class="i"${name === "workspace-meeting" ? ' style="stroke-width:1.15"' : ""} aria-hidden="true"><use href="#${sectionPage && name === "home" ? "nav-home" : name}"/></svg>`;
  const link = (id, label = P[id].label) =>
    `<a href="${P[id].href}" title="${label}" aria-label="${label}${planned.has(id) ? ", planned" : ""}"${id === active ? ' aria-current="page"' : ""}>${icon(P[id].icon)}<span class="sidebar-label">${label}</span>${planned.has(id) ? '<small class="sidebar-label nav-planned">Planned</small>' : ""}</a>`;
  if (side) {
    side.innerHTML = `
      <div class="nav-brand-row">
        <a class="brand" href="${P.dashboard.href}" aria-label="GMG Dotcom Tools Hub workspace" title="Workspace"><img class="mark" src="./assets/gmg-sidebar.svg" alt="" style="object-fit:contain;background:#03174e"><div class="sidebar-label"><b>Dotcom<br>Tools Hub</b></div></a>
        <button type="button" id="sidebar-pin" aria-controls="sidebar-nav" aria-pressed="false" aria-label="Keep sidebar expanded" title="Keep sidebar expanded">⇥</button>
      </div>
      <nav id="sidebar-nav" aria-label="Main">
        <div class="grp">Workspace</div>${link("home")}${link("dashboard", "Workspace")}
        <div class="grp">Tools</div>
        ${GROUPS.map(([id, label, glyph, links]) => `
          <details class="nav-group" data-group="${id}"${links.includes(active) ? " open" : ""}>
            <summary title="${label}" aria-label="${label}, ${links.length} tools">${icon(glyph)}<span class="sidebar-label">${label}</span><span class="sidebar-label nav-count" aria-hidden="true">${links.length}</span><span class="sidebar-label nav-chevron" aria-hidden="true"></span></summary>
            <div class="nav-children">${links.map(id => link(id)).join("")}</div>
          </details>`).join("")}
        <div class="grp">System</div>${link("history", "Run history")}
      </nav>
      <div class="me"><div class="av">EC</div><div class="sidebar-label"><b>E-commerce team</b><small>Internal workspace</small></div></div>`;
  }
  if (side) {
    const key = "ops-sidebar-pinned";
    const pin = document.getElementById("sidebar-pin");

    const desktop = matchMedia("(min-width: 901px)");
    const groups = [...side.querySelectorAll(".nav-group")];
    const rail = () => desktop.matches && !document.body.classList.contains("sidebar-pinned");
    function syncGroups() {
      for (const group of groups) group.open = !rail() && Boolean(group.querySelector('[aria-current="page"]'));
    }
    for (const group of groups) {
      const trigger = group.querySelector("summary");
      group.addEventListener("pointerenter", event => {
        if (!rail() || event.pointerType !== "mouse") return;
        if (groups.some(other => other !== group && other.querySelector(".nav-children").contains(document.activeElement))) return;
        for (const other of groups) other.open = other === group;
      });
      group.addEventListener("pointerleave", () => {
        if (rail() && !group.querySelector(".nav-children").contains(document.activeElement)) group.open = false;
      });
      group.addEventListener("focusout", event => {
        if (rail() && !group.contains(event.relatedTarget) && !group.matches(":hover")) group.open = false;
      });
      group.addEventListener("keydown", event => {
        if (event.key !== "Escape" || !group.open) return;
        event.preventDefault();
        group.open = false;
        trigger.focus();
      });
      trigger.addEventListener("click", () => {
        if (rail()) for (const other of groups) if (other !== group) other.open = false;
      });
    }
    document.addEventListener("pointerdown", event => {
      if (rail() && !event.target.closest(".nav-group")) for (const group of groups) group.open = false;
    });
    desktop.addEventListener("change", syncGroups);

    function setPinned(pinned) {
      document.body.classList.toggle("sidebar-pinned", pinned);
      pin.setAttribute("aria-pressed", String(pinned));
      pin.title = pinned ? "Unpin sidebar" : "Keep sidebar expanded";
      pin.textContent = pinned ? "⇤" : "⇥";
      pin.setAttribute("aria-label", pinned ? "Collapse sidebar" : "Expand sidebar");
      syncGroups();
    }

    function restorePin() {
      try { setPinned(localStorage.getItem(key) === "1"); } catch {}
    }

    document.body.classList.add("sidebar-rail");
    restorePin();
    pin.addEventListener("click", () => {
      const pinned = pin.getAttribute("aria-pressed") !== "true";
      setPinned(pinned);
      try { localStorage.setItem(key, pinned ? "1" : "0"); } catch {}
    });
    window.addEventListener("pageshow", restorePin);
  }

  if (side && sectionPage) {
    const nav = side.querySelector("#sidebar-nav");
    const home = nav.querySelector('a[href="workspace.html#home"]');
    const workspace = nav.querySelector('a[href="workspace.html#workspace"]');
    function syncSectionLink() {
      const inHome = !location.hash || location.hash === "#home";
      home.removeAttribute("aria-current");
      workspace.removeAttribute("aria-current");
      (inHome ? home : workspace).setAttribute("aria-current", "page");
    }
    syncSectionLink();
    window.addEventListener("hashchange", syncSectionLink);
  }

  document.querySelectorAll("[data-link]").forEach(a => { const p = P[a.dataset.link]; if (p) a.href = p.href; });

  const historyKey = "ops-activity-v1";
  const dateFormat = new Intl.DateTimeFormat("en-MY", {
    timeZone: "Asia/Kuala_Lumpur", dateStyle: "medium", timeStyle: "short"
  });
  let storageUnavailable = false;

  function duration(seconds) {
    if (seconds == null) return "—";
    if (seconds < 1) return "<1 sec";
    if (seconds < 60) return Math.round(seconds) + " sec";
    return Math.floor(seconds / 60) + " min " + Math.floor(seconds % 60) + " sec";
  }

  window.Runs = {
    get() {
      try {
        const records = JSON.parse(localStorage.getItem(historyKey) || "[]");
        return Array.isArray(records) ? records.filter(record => record && typeof record.activity === "string").map(record => ({
          ...record, t: Number.isFinite(record.time) ? dateFormat.format(record.time) : "—",
          batch: record.activity, items: record.items ?? "—", m: record.market || "", dur: duration(record.seconds)
        })) : [];
      } catch {
        storageUnavailable = true;
        return [];
      }
    },
    add(activity, { items, market = "", status = "Completed", started, file = "", exportId = "" } = {}) {
      const now = Date.now();
      const records = this.get();
      records.unshift({
        time: now, tool: P[cur]?.label || "Dotcom Tools Hub", activity, items, market, status, file, exportId,
        seconds: started ? Math.max(0, (now - started) / 1000) : null
      });
      try {
        localStorage.setItem(historyKey, JSON.stringify(records));
      } catch {
        storageUnavailable = true;
      }
    },
    render(tbody, { market = "all", limit = Infinity } = {}) {
      const records = this.get().filter(record => market === "all" ||
        String(record.market || "").split("/").includes(market)).slice(0, limit);
      tbody.replaceChildren();
      for (const record of records) {
        const row = tbody.insertRow();
        for (const value of [record.t, record.tool || "—", record.activity, record.file || "—",
          record.market || "—", record.items, record.status || "—", record.dur]) {
          row.insertCell().textContent = value;
        }
      }
      if (!records.length) {
        const cell = tbody.insertRow().insertCell();
        cell.colSpan = 8;
        cell.textContent = storageUnavailable ? "Activity storage is unavailable in this browser." :
          market === "all" ? "No activity yet. Open a tool to get started." : "No activity for this market yet.";
      }
    }
  };

  const retention = 3 * 24 * 60 * 60 * 1000;
  let archiveDatabase;

  function openArchive() {
    archiveDatabase ??= new Promise((resolve, reject) => {
      const request = indexedDB.open("dotcom-export-history", 1);
      request.onupgradeneeded = () => {
        const files = request.result.createObjectStore("files", { keyPath: "id" });
        files.createIndex("expiresAt", "expiresAt");
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    return archiveDatabase;
  }

  async function archiveRequest(mode, action) {
    const database = await openArchive();
    return new Promise((resolve, reject) => {
      const transaction = database.transaction("files", mode);
      const request = action(transaction.objectStore("files"));
      transaction.oncomplete = () => resolve(request?.result);
      transaction.onabort = () => reject(transaction.error);
    });
  }

  function purgeExpired() {
    return archiveRequest("readwrite", files => {
      const cursor = files.index("expiresAt").openKeyCursor(IDBKeyRange.upperBound(Date.now()));
      cursor.onsuccess = () => {
        const entry = cursor.result;
        if (!entry) return;
        files.delete(entry.primaryKey);
        entry.continue();
      };
    });
  }

  function downloadBlob(blob, file) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = file;
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  window.HubExports = {
    save(blob, file, activity, details = {}) {
      downloadBlob(blob, file);
      const id = crypto.randomUUID();
      const expiresAt = Date.now() + retention;
      // Keep the original download usable if the browser cannot save a copy.
      void purgeExpired()
        .then(() => archiveRequest("readwrite", files => files.put({ id, blob, file, expiresAt })))
        .catch(() => {})
        .finally(() => {
          Runs.add(activity, { ...details, file, exportId: id });
          window.dispatchEvent(new Event("hub-export-saved"));
        });
    },
    workbook(xlsx, workbook, file, activity, details) {
      const bytes = xlsx.write(workbook, { bookType: "xlsx", type: "array" });
      this.save(new Blob([bytes], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      }), file, activity, details);
    },
    async availableIds() {
      await purgeExpired();
      return new Set(await archiveRequest("readonly", files =>
        files.index("expiresAt").getAllKeys(IDBKeyRange.lowerBound(Date.now(), true))));
    },
    async download(id) {
      await purgeExpired();
      const entry = await archiveRequest("readonly", files => files.get(id));
      if (!entry || entry.expiresAt <= Date.now()) return false;
      downloadBlob(entry.blob, entry.file);
      return true;
    }
  };

  void purgeExpired().catch(() => {});

  if (["hub", "collections", "images", "product-detail", "sku"].includes(cur)) Runs.add("Opened tool");
})();
