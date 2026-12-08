// ========================================================
// TESLA MECHANICAL DESIGNS — SEO & WEB GROWTH SUITE
// ========================================================

const API_BASE = "";

// --- Tab Switching & Mobile Sidebar Drawer ---
const tabButtons = document.querySelectorAll(".tab-btn");
const toolPanels = document.querySelectorAll(".tool-panel");
const sidebarEl = document.getElementById("app-sidebar");
const sidebarBackdrop = document.getElementById("sidebar-backdrop");

function closeMobileSidebar() {
    sidebarEl?.classList.remove("open");
    sidebarBackdrop?.classList.remove("open");
}

document.getElementById("mobile-menu-btn")?.addEventListener("click", () => {
    sidebarEl?.classList.add("open");
    sidebarBackdrop?.classList.add("open");
});

document.getElementById("sidebar-close-btn")?.addEventListener("click", closeMobileSidebar);
sidebarBackdrop?.addEventListener("click", closeMobileSidebar);

tabButtons.forEach(btn => {
    btn.addEventListener("click", () => {
        const targetTab = btn.getAttribute("data-tab");
        
        tabButtons.forEach(b => b.classList.remove("active"));
        btn.classList.add("active");

        toolPanels.forEach(p => {
            if (p.id === `panel-${targetTab}`) {
                p.classList.remove("hidden");
            } else {
                p.classList.add("hidden");
            }
        });

        closeMobileSidebar();
    });
});

// Helper for SEO Status Pills
function getSeoPill(length, lo, hi) {
    if (length === 0) return `<span class="pill pill-bad">Missing</span>`;
    if (length < lo) return `<span class="pill pill-warn">${length} · Too Short</span>`;
    if (length > hi) return `<span class="pill pill-warn">${length} · Too Long</span>`;
    return `<span class="pill pill-ok">${length} · OK</span>`;
}

function showStatus(elemId, message, isSpinning = false) {
    const el = document.getElementById(elemId);
    if (!el) return;
    el.classList.remove("hidden");
    if (isSpinning) {
        el.innerHTML = `<span class="spinner"></span> <span>${message}</span>`;
    } else {
        el.innerHTML = `<span>${message}</span>`;
    }
}

function hideStatus(elemId) {
    const el = document.getElementById(elemId);
    if (el) el.classList.add("hidden");
}

function downloadBlob(blob, filename) {
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    window.URL.revokeObjectURL(url);
    a.remove();
}

function downloadText(text, filename, mimeType = "text/plain") {
    const blob = new Blob([text], { type: mimeType });
    downloadBlob(blob, filename);
}

function escapeHtml(text) {
    if (!text) return "";
    return String(text)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#039;");
}


// ========================================================
// 1. TOOL: META TAG SCRAPER
// ========================================================
let currentMetaResults = [];

const metaInput = document.getElementById("meta-url-input");
const metaCount = document.getElementById("meta-url-count");

if (metaInput) {
    metaInput.addEventListener("input", () => {
        const count = metaInput.value.split("\n").filter(u => u.trim()).length;
        metaCount.textContent = `${count} URL${count === 1 ? '' : 's'}`;
    });
}

document.getElementById("meta-scan-btn")?.addEventListener("click", async () => {
    const raw = metaInput.value;
    const urls = raw.split("\n").map(u => u.trim()).filter(Boolean);
    if (urls.length === 0) return alert("Please enter at least one URL.");

    const btn = document.getElementById("meta-scan-btn");
    btn.disabled = true;
    showStatus("meta-status", `Scanning ${urls.length} URL(s)... Please wait.`, true);
    document.getElementById("meta-results-container").classList.add("hidden");

    try {
        const resp = await fetch(`${API_BASE}/api/meta-scrape`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ action: "scrape", urls })
        });
        if (!resp.ok) throw new Error(await resp.text());
        const data = await resp.json();
        currentMetaResults = data.results || [];
        renderMetaResults();
        hideStatus("meta-status");
    } catch (err) {
        showStatus("meta-status", `Error: ${err.message}`);
    } finally {
        btn.disabled = false;
    }
});

document.getElementById("meta-clear-btn")?.addEventListener("click", () => {
    metaInput.value = "";
    metaCount.textContent = "0 URLs";
    document.getElementById("meta-results-container").classList.add("hidden");
    hideStatus("meta-status");
    currentMetaResults = [];
});

document.getElementById("meta-export-btn")?.addEventListener("click", async () => {
    if (currentMetaResults.length === 0) return;
    try {
        const resp = await fetch(`${API_BASE}/api/meta-scrape`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ action: "export", results: currentMetaResults })
        });
        if (!resp.ok) throw new Error("Export failed");
        const blob = await resp.blob();
        downloadBlob(blob, "meta_tags_report.xlsx");
    } catch (err) {
        alert("Failed to export Excel: " + err.message);
    }
});

function renderMetaResults() {
    const container = document.getElementById("meta-results-container");
    const list = document.getElementById("meta-results-list");
    const title = document.getElementById("meta-results-title");

    title.textContent = `Scanned ${currentMetaResults.length} page(s)`;
    list.innerHTML = "";

    currentMetaResults.forEach(item => {
        const card = document.createElement("div");
        card.className = "result-card";

        const titlePill = getSeoPill(item.title_length, 30, 60);
        const descPill = getSeoPill(item.description_length, 70, 160);

        card.innerHTML = `
            <a href="${item.url}" target="_blank" rel="noopener" class="result-url">🔗 ${item.url}</a>
            <div class="result-field">
                <div class="field-label">Title Tag ${titlePill}</div>
                <div class="field-content">${item.meta_title ? escapeHtml(item.meta_title) : '<span style="color:#C91D35">[Missing Title]</span>'}</div>
            </div>
            <div class="result-field" style="margin-top: 10px;">
                <div class="field-label">Meta Description ${descPill}</div>
                <div class="field-content">${item.meta_description ? escapeHtml(item.meta_description) : '<span style="color:#C91D35">[Missing Description]</span>'}</div>
            </div>
            ${item.canonical ? `
                <div class="result-field" style="margin-top: 8px;">
                    <div class="field-label">Canonical URL</div>
                    <div class="field-content" style="color:var(--brand-sky); font-size:12px;">${escapeHtml(item.canonical)}</div>
                </div>
            ` : ''}
            ${item.error ? `<div style="color:#C91D35; font-size:12px; margin-top:8px;">⚠️ Warning: ${escapeHtml(item.error)}</div>` : ''}
        `;
        list.appendChild(card);
    });

    container.classList.remove("hidden");
}


// ========================================================
// 2. TOOL: IMAGE SITEMAP GENERATOR (ENHANCED)
// ========================================================
let currentSitemapXml = "";
let currentDiscoveredImages = [];

document.getElementById("sitemap-crawl-btn")?.addEventListener("click", async () => {
    const url = document.getElementById("sitemap-url-input").value.trim();
    const crawlMode = document.getElementById("sitemap-crawl-mode")?.value || "crawler";
    const maxPages = document.getElementById("sitemap-max-pages").value;
    const webpOnly = document.getElementById("sitemap-webp-only").checked;
    const excludeCommon = document.getElementById("sitemap-exclude-common").checked;

    if (!url) return alert("Please enter a website URL.");

    const btn = document.getElementById("sitemap-crawl-btn");
    btn.disabled = true;
    showStatus("sitemap-status", "Crawling pages and discovering images... Please wait.", true);
    document.getElementById("sitemap-results-container").classList.add("hidden");

    try {
        const resp = await fetch(`${API_BASE}/api/sitemap-crawler`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
                action: "crawl",
                url,
                crawl_mode: crawlMode,
                max_pages: maxPages,
                webp_only: webpOnly,
                exclude_common: excludeCommon
            })
        });
        if (!resp.ok) throw new Error(await resp.text());
        const data = await resp.json();

        currentSitemapXml = data.xml_sitemap;
        currentDiscoveredImages = data.images || [];

        document.getElementById("sitemap-results-title").textContent = 
            `Discovered ${data.total_images} image(s) across ${data.pages_crawled} crawled page(s)`;
        document.getElementById("sitemap-xml-preview").textContent = currentSitemapXml;

        const tbody = document.getElementById("sitemap-table-body");
        tbody.innerHTML = "";
        currentDiscoveredImages.slice(0, 150).forEach(img => {
            const tr = document.createElement("tr");
            tr.innerHTML = `
                <td><a href="${img.page_url}" target="_blank" style="color:var(--brand-sky);">${escapeHtml(img.page_url)}</a></td>
                <td><a href="${img.image_url}" target="_blank" style="color:var(--brand-white); font-weight:500;">${escapeHtml(img.image_url)}</a></td>
                <td>${escapeHtml(img.alt_text)}</td>
                <td>${escapeHtml(img.title)}</td>
                <td><span class="pill ${img.is_webp ? 'pill-ok' : 'pill-warn'}">${img.is_webp ? 'WEBP' : 'IMG'}</span></td>
            `;
            tbody.appendChild(tr);
        });

        document.getElementById("sitemap-results-container").classList.remove("hidden");
        hideStatus("sitemap-status");
    } catch (err) {
        showStatus("sitemap-status", `Error: ${err.message}`);
    } finally {
        btn.disabled = false;
    }
});

document.getElementById("sitemap-copy-xml-btn")?.addEventListener("click", () => {
    if (!currentSitemapXml) return;
    navigator.clipboard.writeText(currentSitemapXml).then(() => {
        alert("Google Image Sitemap XML copied to clipboard!");
    }).catch(() => {
        alert("XML copied!");
    });
});

document.getElementById("sitemap-download-xml-btn")?.addEventListener("click", () => {
    if (!currentSitemapXml) return;
    downloadText(currentSitemapXml, "image_sitemap.xml", "application/xml");
});

document.getElementById("sitemap-download-csv-btn")?.addEventListener("click", () => {
    if (currentDiscoveredImages.length === 0) return;
    let csv = "Page URL,Image URL,Alt Text,Title\n";
    currentDiscoveredImages.forEach(img => {
        csv += `"${img.page_url.replace(/"/g, '""')}","${img.image_url.replace(/"/g, '""')}","${img.alt_text.replace(/"/g, '""')}","${img.title.replace(/"/g, '""')}"\n`;
    });
    downloadText(csv, "discovered_images.csv", "text/csv");
});

document.getElementById("sitemap-clear-btn")?.addEventListener("click", () => {
    document.getElementById("sitemap-url-input").value = "";
    document.getElementById("sitemap-results-container").classList.add("hidden");
    hideStatus("sitemap-status");
});


// ========================================================
// 3. TOOL: DEEP SEO & IMAGE AUDITOR (WITH EXCEL EXPORT)
// ========================================================
let currentAuditedUrl = "";

document.getElementById("audit-btn")?.addEventListener("click", async () => {
    const url = document.getElementById("audit-url-input").value.trim();
    const htmlContent = document.getElementById("audit-html-input")?.value.trim() || "";
    if (!url && !htmlContent) return alert("Please enter a page URL or paste HTML code to audit.");

    currentAuditedUrl = url;
    const btn = document.getElementById("audit-btn");
    btn.disabled = true;
    showStatus("audit-status", "Auditing page elements, images & anchor links...", true);
    document.getElementById("audit-results-container").classList.add("hidden");

    try {
        const resp = await fetch(`${API_BASE}/api/seo-audit`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ action: "audit", url, html_content: htmlContent })
        });
        if (!resp.ok) throw new Error(await resp.text());
        const data = await resp.json();

        // Populate Score
        const scoreEl = document.getElementById("audit-score");
        scoreEl.textContent = `${data.score}/100`;
        scoreEl.className = `stat-value ${data.score >= 80 ? 'ok' : data.score >= 50 ? 'warn' : 'bad'}`;

        document.getElementById("audit-total-imgs").textContent = data.image_stats.total;
        document.getElementById("audit-missing-alt").textContent = data.image_stats.missing_alt;
        document.getElementById("audit-missing-dims").textContent = data.image_stats.missing_dimensions;

        document.getElementById("audit-img-count").textContent = data.image_stats.total;
        document.getElementById("audit-link-count").textContent = data.link_stats.total;

        // Meta structure
        document.getElementById("audit-title").textContent = data.title || "[None]";
        document.getElementById("audit-title-pill").innerHTML = getSeoPill(data.title_length, 30, 60);

        document.getElementById("audit-desc").textContent = data.description || "[None]";
        document.getElementById("audit-desc-pill").innerHTML = getSeoPill(data.description_length, 70, 160);

        document.getElementById("audit-h1").textContent = data.h1_tags.join(" | ") || "[Missing H1]";
        document.getElementById("audit-canonical").textContent = data.canonical || "[Missing Canonical]";

        // Populate Images Table
        const imgTbody = document.getElementById("audit-images-table");
        imgTbody.innerHTML = "";
        data.images.forEach(img => {
            const tr = document.createElement("tr");
            tr.innerHTML = `
                <td>${img.index}</td>
                <td><a href="${img.src}" target="_blank" style="color:var(--brand-sky);">${escapeHtml(img.src)}</a></td>
                <td>${img.has_alt ? escapeHtml(img.alt) : '<span class="pill pill-bad">Missing Alt</span>'}</td>
                <td>${img.has_title ? escapeHtml(img.title) : '<span class="pill pill-warn">Missing Title</span>'}</td>
                <td>${img.has_dimensions ? img.dimensions : '<span class="pill pill-bad">Missing Dimensions</span>'}</td>
                <td><span class="pill ${img.is_modern_format ? 'pill-ok' : 'pill-warn'}">${img.format}</span></td>
                <td>${img.loading === 'lazy' ? '<span class="pill pill-ok">lazy</span>' : '<span class="pill pill-warn">eager</span>'}</td>
                <td>${img.status.includes('OK') ? '<span class="pill pill-ok">OK</span>' : '<span class="pill pill-bad">Fix Needed</span>'}</td>
            `;
            imgTbody.appendChild(tr);
        });

        // Populate Anchors Table (from New folder/SEO)
        const anchorTbody = document.getElementById("audit-anchors-table");
        anchorTbody.innerHTML = "";
        data.links.forEach(lnk => {
            const tr = document.createElement("tr");
            tr.innerHTML = `
                <td><a href="${lnk.href}" target="_blank" style="color:var(--brand-sky);">${escapeHtml(lnk.href)}</a></td>
                <td style="font-weight:600;">${escapeHtml(lnk.text)}</td>
                <td>${lnk.title !== 'MISSING' ? escapeHtml(lnk.title) : '<span class="pill pill-bad">Missing Title</span>'}</td>
                <td><span class="pill ${lnk.status.includes('OK') ? 'pill-ok' : 'pill-bad'}">${lnk.status}</span></td>
                <td style="color:var(--brand-sky); font-size:11px;">${escapeHtml(lnk.issue_note)}</td>
            `;
            anchorTbody.appendChild(tr);
        });

        document.getElementById("audit-results-container").classList.remove("hidden");
        hideStatus("audit-status");
    } catch (err) {
        showStatus("audit-status", `Error: ${err.message}`);
    } finally {
        btn.disabled = false;
    }
});

// View toggles: Images vs Anchors
document.getElementById("view-images-btn")?.addEventListener("click", () => {
    document.getElementById("audit-images-section").classList.remove("hidden");
    document.getElementById("audit-anchors-section").classList.add("hidden");
    document.getElementById("view-images-btn").style.background = "var(--brand-navy-core)";
    document.getElementById("view-images-btn").style.borderColor = "var(--brand-ice-blue)";
    document.getElementById("view-anchors-btn").style.background = "transparent";
    document.getElementById("view-anchors-btn").style.borderColor = "var(--brand-navy-border)";
});

document.getElementById("view-anchors-btn")?.addEventListener("click", () => {
    document.getElementById("audit-anchors-section").classList.remove("hidden");
    document.getElementById("audit-images-section").classList.add("hidden");
    document.getElementById("view-anchors-btn").style.background = "var(--brand-navy-core)";
    document.getElementById("view-anchors-btn").style.borderColor = "var(--brand-ice-blue)";
    document.getElementById("view-images-btn").style.background = "transparent";
    document.getElementById("view-images-btn").style.borderColor = "var(--brand-navy-border)";
});

// Excel Audit Download Handler (The requested missing feature from images checker)
document.getElementById("audit-export-btn")?.addEventListener("click", async () => {
    if (!currentAuditedUrl) return alert("Please run an audit first.");
    const btn = document.getElementById("audit-export-btn");
    btn.disabled = true;
    btn.textContent = "Generating Excel...";

    try {
        const resp = await fetch(`${API_BASE}/api/seo-audit`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ action: "export_excel", url: currentAuditedUrl })
        });
        if (!resp.ok) throw new Error("Failed to generate Excel report");
        const blob = await resp.blob();
        downloadBlob(blob, `seo_audit_${new Date().toISOString().slice(0, 10)}.xlsx`);
    } catch (err) {
        alert("Failed to export Excel audit: " + err.message);
    } finally {
        btn.disabled = false;
        btn.textContent = "↓ Export Detailed Audit (.xlsx)";
    }
});


// ========================================================
// 4. TOOL: BACKLINK OPPORTUNITY FINDER
// ========================================================
document.getElementById("backlink-btn")?.addEventListener("click", async () => {
    const keyword = document.getElementById("backlink-kw").value.trim();
    const category = document.getElementById("backlink-cat").value;
    const country = document.getElementById("backlink-country").value;

    if (!keyword) return alert("Please enter a keyword.");

    const btn = document.getElementById("backlink-btn");
    btn.disabled = true;
    showStatus("backlink-status", "Generating footprints & scraping live opportunities...", true);
    document.getElementById("backlink-results-container").classList.add("hidden");

    try {
        const resp = await fetch(`${API_BASE}/api/backlink-finder`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ keyword, category, country })
        });
        if (!resp.ok) throw new Error(await resp.text());
        const data = await resp.json();

        // Render footprints
        const fpList = document.getElementById("backlink-footprints-list");
        fpList.innerHTML = "";
        data.footprints.forEach(fp => {
            const card = document.createElement("div");
            card.className = "result-card";
            card.innerHTML = `
                <div style="font-family:var(--font-mono); font-size:13px; font-weight:600; margin-bottom:8px;">
                    🎯 ${escapeHtml(fp.footprint)}
                </div>
                <div class="button-group">
                    <a href="${fp.google_url}" target="_blank" class="btn secondary">Search Google ↗</a>
                    <a href="${fp.bing_url}" target="_blank" class="btn secondary">Search Bing ↗</a>
                    <a href="${fp.duck_url}" target="_blank" class="btn secondary">Search DuckDuckGo ↗</a>
                </div>
            `;
            fpList.appendChild(card);
        });

        // Render live scraped opportunities
        const liveList = document.getElementById("backlink-live-list");
        liveList.innerHTML = "";
        if (data.live_opportunities && data.live_opportunities.length > 0) {
            data.live_opportunities.forEach(item => {
                const card = document.createElement("div");
                card.className = "result-card";
                card.innerHTML = `
                    <a href="${item.url}" target="_blank" class="result-url">🔗 ${escapeHtml(item.url)}</a>
                    <div style="font-weight:600; font-size:13px; margin-bottom:4px;">${escapeHtml(item.title)}</div>
                    <div style="color:var(--brand-sky); font-size:12px;">${escapeHtml(item.snippet)}</div>
                `;
                liveList.appendChild(card);
            });
        } else {
            liveList.innerHTML = `<div style="color:var(--brand-sky); font-size:13px; font-family:var(--font-mono);">Click the direct search buttons above to explore live Google/Bing queries.</div>`;
        }

        document.getElementById("backlink-results-container").classList.remove("hidden");
        hideStatus("backlink-status");
    } catch (err) {
        showStatus("backlink-status", `Error: ${err.message}`);
    } finally {
        btn.disabled = false;
    }
});

document.getElementById("backlink-clear-btn")?.addEventListener("click", () => {
    document.getElementById("backlink-kw").value = "";
    document.getElementById("backlink-results-container").classList.add("hidden");
    hideStatus("backlink-status");
});


// ========================================================
// 5. TOOL: SCHEMA.ORG & JSON-LD GENERATOR
// ========================================================
let currentSchemaCode = "";

const SCHEMA_USAGE_HINTS = {
    Corporation: "Checklist usage: Home (Company Entity)",
    LocalBusiness: "Checklist usage: Home / Office Location",
    PostalAddress: "Checklist usage: Home / Address Block",
    WebSite: "Checklist usage: Home (Sitewide Root)",
    WebPage: "Checklist usage: Standard / Informational Pages",
    CollectionPage: "Checklist usage: Services / Case Study / Infographics / Resources Landing",
    BreadcrumbList: "Checklist usage: Required on All Internal Pages",
    Service: "Checklist usage: Service Pages",
    Article: "Checklist usage: Blog Posts",
    TechArticle: "Checklist usage: Case Study / Portfolio Pages",
    Blog: "Checklist usage: Blog Landing",
    CreativeWork: "Checklist usage: Infographics Pages",
    DigitalDocument: "Checklist usage: Case Study / Portfolio / Infographics PDF Pages",
    FAQPage: "Checklist usage: Any Page with FAQ Section (Conditional)",
    VideoObject: "Checklist usage: Any Page with Embedded Video (Conditional)",
    JobPosting: "Checklist usage: Careers Pages",
    Thing: "Checklist usage: Home / Service Concepts & Topics"
};

function addSchemaFaqRow(q = "", a = "") {
    const list = document.getElementById("schema-faq-list");
    if (!list) return;
    const row = document.createElement("div");
    row.className = "schema-faq-row";
    row.style.cssText = "background:var(--bg-subtle); border:1px solid var(--border-color); border-radius:8px; padding:10px 12px; display:flex; flex-direction:column; gap:8px;";
    row.innerHTML = `
        <div style="display:flex; gap:8px; align-items:center;">
            <input type="text" class="schema-faq-q" placeholder="Question (e.g. What LOD levels do you provide?)" value="${escapeHtml(q)}" style="flex:1;" />
            <button type="button" class="btn secondary schema-faq-del" style="padding:5px 10px; font-size:11px;">✕</button>
        </div>
        <textarea class="schema-faq-a" style="height:56px;" placeholder="Answer...">${escapeHtml(a)}</textarea>
    `;
    row.querySelector(".schema-faq-del")?.addEventListener("click", () => row.remove());
    list.appendChild(row);
}

function syncSchemaFormFields() {
    const sel = document.getElementById("schema-type");
    if (!sel) return;
    const stype = sel.value;

    const hintEl = document.getElementById("schema-checklist-hint");
    if (hintEl) hintEl.textContent = SCHEMA_USAGE_HINTS[stype] || "";

    document.querySelectorAll(".schema-dynamic-group").forEach(grp => {
        const types = (grp.getAttribute("data-schema-types") || "").split(/\s+/);
        grp.classList.toggle("hidden", !types.includes(stype));
        grp.querySelectorAll("[data-hide-for]").forEach(el => {
            const hideFor = (el.getAttribute("data-hide-for") || "").split(/\s+/);
            el.classList.toggle("hidden", hideFor.includes(stype));
        });
    });

    const headlineLabel = document.getElementById("schema-headline-label");
    const headlineWrap = document.getElementById("schema-headline-wrap");
    const descWrap = document.getElementById("schema-desc-wrap");
    const pageUrlWrap = document.getElementById("schema-page-url-wrap");
    const imgWrap = document.getElementById("schema-image-url-wrap");
    const imgLabel = document.getElementById("schema-image-label");

    const headlineMap = {
        Corporation: "Organization / Company Name",
        LocalBusiness: "Business Name",
        WebSite: "Website Name",
        Service: "Service Name",
        JobPosting: "Job Title",
        VideoObject: "Video Title",
        Blog: "Blog Name",
        Thing: "Topic / Subject Name",
    };
    if (headlineLabel) headlineLabel.textContent = headlineMap[stype] || "Headline / Title";

    if (headlineWrap) headlineWrap.classList.toggle("hidden", stype === "PostalAddress" || stype === "BreadcrumbList" || stype === "FAQPage");
    if (descWrap) descWrap.classList.toggle("hidden", stype === "PostalAddress" || stype === "BreadcrumbList" || stype === "FAQPage");
    if (pageUrlWrap) pageUrlWrap.classList.toggle("hidden", stype === "PostalAddress" || stype === "BreadcrumbList");
    if (imgWrap) {
        const hideImg = stype === "PostalAddress" || stype === "BreadcrumbList" || stype === "FAQPage" || stype === "JobPosting" || stype === "WebSite" || stype === "Thing";
        imgWrap.classList.toggle("hidden", hideImg);
        if (imgLabel) {
            imgLabel.textContent = stype === "VideoObject" ? "Video Thumbnail URL" : (stype === "Corporation" ? "Company Logo URL" : "Image / Logo URL");
        }
    }

    // Specific sub-row visibility
    const extraMetaRow = document.getElementById("schema-extra-meta-row");
    const extraMetaLabel = document.getElementById("schema-extra-meta-label");
    if (extraMetaRow) {
        extraMetaRow.classList.toggle("hidden", stype !== "TechArticle" && stype !== "DigitalDocument");
        if (extraMetaLabel) {
            extraMetaLabel.textContent = stype === "DigitalDocument" ? "Encoding Format (MIME Type, e.g. application/pdf)" : "Proficiency Level (e.g. Beginner, Expert)";
        }
    }

    const isPostalOnly = stype === "PostalAddress";
    document.getElementById("schema-org-fields-row")?.classList.toggle("hidden", isPostalOnly);
    document.getElementById("schema-sameas-wrap")?.classList.toggle("hidden", isPostalOnly);
    document.getElementById("schema-localbiz-row")?.classList.toggle("hidden", stype !== "LocalBusiness");
    document.getElementById("schema-search-url-wrap")?.classList.toggle("hidden", stype !== "WebSite");
    document.getElementById("schema-ispartof-wrap")?.classList.toggle("hidden", stype !== "WebPage" && stype !== "CollectionPage");

    if (stype === "FAQPage") {
        const faqList = document.getElementById("schema-faq-list");
        if (faqList && faqList.children.length === 0) {
            addSchemaFaqRow("What services do you provide?", "We provide end-to-end 3D CAD modeling, drafting, and engineering design services.");
            addSchemaFaqRow("What file formats are supported?", "We deliver STEP, IGES, DWG, DXF, SLDPRT, RVT, and native CAD formats.");
        }
    }
}

document.getElementById("schema-type")?.addEventListener("change", syncSchemaFormFields);
document.getElementById("schema-add-faq-btn")?.addEventListener("click", () => addSchemaFaqRow());
syncSchemaFormFields();

document.getElementById("schema-pdf-btn")?.addEventListener("click", async () => {
    const fileInput = document.getElementById("schema-pdf-upload");
    if (!fileInput || !fileInput.files || fileInput.files.length === 0) {
        return alert("Please select a .pdf file first.");
    }
    const btn = document.getElementById("schema-pdf-btn");
    btn.disabled = true;
    showStatus("schema-pdf-status", "Extracting metadata and text excerpt from PDF...", true);

    try {
        const formData = new FormData();
        formData.append("file", fileInput.files[0]);
        const resp = await fetch(`${API_BASE}/api/pdf-extract-schema`, {
            method: "POST",
            body: formData
        });
        if (!resp.ok) throw new Error(await resp.text());
        const data = await resp.json();

        document.getElementById("schema-headline").value = data.headline || "";
        document.getElementById("schema-desc").value = data.description || "";
        const authorEl = document.getElementById("schema-author");
        if (authorEl) authorEl.value = data.author || "";
        const dateEl = document.getElementById("schema-date-published");
        if (dateEl && data.date_published) dateEl.value = data.date_published;
        hideStatus("schema-pdf-status");
        document.getElementById("schema-gen-btn")?.click();
    } catch (err) {
        showStatus("schema-pdf-status", `Error: ${err.message}`);
    } finally {
        btn.disabled = false;
    }
});

document.getElementById("schema-gen-btn")?.addEventListener("click", async () => {
    const schema_type = document.getElementById("schema-type").value;
    const val = (id) => (document.getElementById(id)?.value || "").trim();

    const faqs = [];
    document.querySelectorAll("#schema-faq-list .schema-faq-row").forEach(row => {
        const q = (row.querySelector(".schema-faq-q")?.value || "").trim();
        const a = (row.querySelector(".schema-faq-a")?.value || "").trim();
        if (q && a) faqs.push({ question: q, answer: a });
    });

    const payload = {
        schema_type,
        headline: val("schema-headline"),
        entity_id: val("schema-entity-id"),
        description: val("schema-desc"),
        author: val("schema-author"),
        publisher: val("schema-publisher"),
        date_published: val("schema-date-published"),
        date_modified: val("schema-date-modified"),
        extra_meta: val("schema-extra-meta"),
        url: val("schema-page-url"),
        image: val("schema-image-url"),
        service_type: val("schema-service-type"),
        provider_name: val("schema-provider-name"),
        provider_url: val("schema-provider-url"),
        service_outputs: val("schema-service-outputs"),
        area_served: val("schema-area-served"),
        legal_name: val("schema-legal-name"),
        phone: val("schema-phone"),
        email: val("schema-email"),
        price_range: val("schema-price-range"),
        opening_hours: val("schema-opening-hours"),
        street: val("schema-street"),
        city: val("schema-city"),
        region: val("schema-region"),
        postal_code: val("schema-postal"),
        country: val("schema-country"),
        same_as: schema_type === "Thing" ? val("schema-thing-sameas") : val("schema-same-as"),
        in_language: val("schema-in-lang") || "en-US",
        search_url: val("schema-search-url"),
        is_part_of: val("schema-is-part-of"),
        breadcrumbs: val("schema-breadcrumbs"),
        faqs,
        upload_date: val("schema-video-upload-date"),
        duration: val("schema-video-duration"),
        content_url: val("schema-video-content-url"),
        embed_url: val("schema-video-embed-url"),
        job_org: val("schema-job-org"),
        employment_type: val("schema-job-type"),
        date_posted: val("schema-job-posted"),
        valid_through: val("schema-job-valid-through"),
        job_city: val("schema-job-city"),
        job_country: val("schema-job-country"),
        job_remote: !!document.getElementById("schema-job-remote")?.checked,
    };

    try {
        const resp = await fetch(`${API_BASE}/api/schema-gen`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(payload)
        });
        if (!resp.ok) throw new Error(await resp.text());
        const data = await resp.json();
        currentSchemaCode = data.json_ld_code;

        document.getElementById("schema-code-preview").textContent = currentSchemaCode;
        document.getElementById("schema-results-container").classList.remove("hidden");
    } catch (err) {
        alert("Error: " + err.message);
    }
});

document.getElementById("schema-copy-btn")?.addEventListener("click", () => {
    if (!currentSchemaCode) return;
    navigator.clipboard.writeText(currentSchemaCode);
    alert("JSON-LD code copied to clipboard!");
});

document.getElementById("schema-clear-btn")?.addEventListener("click", () => {
    [
        "schema-headline", "schema-entity-id", "schema-desc", "schema-author", "schema-publisher",
        "schema-date-published", "schema-date-modified", "schema-extra-meta", "schema-page-url",
        "schema-image-url", "schema-service-type", "schema-provider-name", "schema-provider-url",
        "schema-service-outputs", "schema-area-served", "schema-legal-name", "schema-phone",
        "schema-email", "schema-price-range", "schema-opening-hours", "schema-street", "schema-city",
        "schema-region", "schema-postal", "schema-country", "schema-same-as", "schema-search-url",
        "schema-is-part-of", "schema-breadcrumbs", "schema-video-upload-date", "schema-video-duration",
        "schema-video-content-url", "schema-video-embed-url", "schema-job-org", "schema-job-posted",
        "schema-job-valid-through", "schema-job-city", "schema-job-country", "schema-thing-sameas"
    ].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = "";
    });
    const remoteCb = document.getElementById("schema-job-remote");
    if (remoteCb) remoteCb.checked = false;
    const faqList = document.getElementById("schema-faq-list");
    if (faqList) faqList.innerHTML = "";
    syncSchemaFormFields();
    document.getElementById("schema-results-container").classList.add("hidden");
});


// ========================================================
// 6. TOOL: YOUTUBE SHORTS TREND HUNTER
// ========================================================
let currentShortsResults = [];

document.getElementById("shorts-btn")?.addEventListener("click", async () => {
    const query = document.getElementById("shorts-query").value.trim();
    const max_results = document.getElementById("shorts-max").value;
    if (!query) return alert("Please enter a niche or search query.");

    const btn = document.getElementById("shorts-btn");
    btn.disabled = true;
    showStatus("shorts-status", "Hunting YouTube for viral competitor shorts...", true);
    document.getElementById("shorts-results-container").classList.add("hidden");

    try {
        const resp = await fetch(`${API_BASE}/api/shorts-hunter`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ query, max_results })
        });
        if (!resp.ok) throw new Error(await resp.text());
        const data = await resp.json();
        currentShortsResults = data.results || [];

        document.getElementById("shorts-results-title").textContent = `Discovered ${currentShortsResults.length} Short(s)`;
        const tbody = document.getElementById("shorts-table-body");
        tbody.innerHTML = "";

        currentShortsResults.forEach((item, idx) => {
            const tr = document.createElement("tr");
            tr.innerHTML = `
                <td>${idx + 1}</td>
                <td style="max-width:340px; font-weight:600; color:var(--brand-white);">${escapeHtml(item.title)}</td>
                <td>${escapeHtml(item.channel)}</td>
                <td><span class="pill pill-ok">${escapeHtml(item.views)}</span></td>
                <td>${escapeHtml(item.duration)}</td>
                <td><a href="${item.url}" target="_blank" class="btn secondary" style="padding:4px 10px; font-size:11px;">Watch ↗</a></td>
            `;
            tbody.appendChild(tr);
        });

        document.getElementById("shorts-results-container").classList.remove("hidden");
        hideStatus("shorts-status");
    } catch (err) {
        showStatus("shorts-status", `Error: ${err.message}`);
    } finally {
        btn.disabled = false;
    }
});

document.getElementById("shorts-export-csv-btn")?.addEventListener("click", () => {
    if (currentShortsResults.length === 0) return;
    let csv = "Index,Title,Channel,Views,Duration,URL\n";
    currentShortsResults.forEach((item, idx) => {
        csv += `${idx + 1},"${item.title.replace(/"/g, '""')}","${item.channel.replace(/"/g, '""')}","${item.views}","${item.duration}","${item.url}"\n`;
    });
    downloadText(csv, "viral_shorts_trends.csv", "text/csv");
});

document.getElementById("shorts-clear-btn")?.addEventListener("click", () => {
    document.getElementById("shorts-query").value = "";
    document.getElementById("shorts-results-container").classList.add("hidden");
    hideStatus("shorts-status");
});


// ========================================================
// 7. TOOL: UNIVERSAL VIDEO DOWNLOADER (FROM UNIVERSAL_DOWNLOADER.PY)
// ========================================================
let currentVideoDirectUrl = "";

document.getElementById("video-clear-btn")?.addEventListener("click", () => {
    const inp = document.getElementById("video-url-input");
    if (inp) inp.value = "";
    const player = document.getElementById("video-player-preview");
    if (player) {
        player.pause();
        player.removeAttribute("src");
        player.classList.add("hidden");
    }
    document.getElementById("video-results-container")?.classList.add("hidden");
    hideStatus("video-status");
    currentVideoDirectUrl = "";
});

document.getElementById("video-copy-url-btn")?.addEventListener("click", () => {
    if (!currentVideoDirectUrl) return;
    navigator.clipboard.writeText(currentVideoDirectUrl).then(() => {
        alert("Direct video stream link copied to clipboard!");
    });
});

document.getElementById("video-fetch-btn")?.addEventListener("click", async () => {
    const url = document.getElementById("video-url-input").value.trim();
    if (!url) return alert("Please enter a video URL (YouTube, Instagram Reel, etc.)");

    const btn = document.getElementById("video-fetch-btn");
    btn.disabled = true;
    showStatus("video-status", "Extracting video metadata and direct media streams...", true);
    document.getElementById("video-results-container").classList.add("hidden");

    const player = document.getElementById("video-player-preview");
    if (player) {
        player.pause();
        player.removeAttribute("src");
        player.classList.add("hidden");
    }

    try {
        const resp = await fetch(`${API_BASE}/api/video-downloader`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ url })
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || "Video extraction failed");

        document.getElementById("video-title").textContent = data.title;
        document.getElementById("video-channel").textContent = data.uploader;
        document.getElementById("video-duration").textContent = data.duration;
        document.getElementById("video-thumb-img").src = data.thumbnail || "data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' width='240' height='140'><rect fill='%23e2e8f0' width='240' height='140'/><text fill='%2364748b' x='50%' y='50%' dominant-baseline='middle' text-anchor='middle'>No Thumbnail</text></svg>";

        const srcLink = document.getElementById("video-source-link");
        srcLink.href = data.source_url;

        currentVideoDirectUrl = data.download_url || "";

        const primaryBtn = document.getElementById("video-primary-download-btn");
        const copyBtn = document.getElementById("video-copy-url-btn");
        const downloadHref = data.proxy_download_url || data.download_url || "";
        if (primaryBtn) {
            if (downloadHref) {
                primaryBtn.href = downloadHref;
                primaryBtn.setAttribute("download", data.filename || "video.mp4");
                if (data.proxy_download_url) {
                    primaryBtn.removeAttribute("target");
                } else {
                    primaryBtn.setAttribute("target", "_blank");
                }
                primaryBtn.classList.remove("hidden");
            } else {
                primaryBtn.classList.add("hidden");
            }
        }
        if (copyBtn) {
            copyBtn.classList.toggle("hidden", !currentVideoDirectUrl);
        }

        if (player && data.download_url && !data.download_url.includes(".m3u8")) {
            player.src = data.download_url;
            player.classList.remove("hidden");
        }

        const formatsList = document.getElementById("video-formats-list");
        const noteEl = document.getElementById("video-download-note");
        formatsList.innerHTML = "";
        if (noteEl) noteEl.textContent = "";

        if (data.formats && data.formats.length > 0) {
            data.formats.forEach(fmt => {
                const link = document.createElement("a");
                const useProxy = Boolean(fmt.proxy_url);
                link.href = useProxy ? fmt.proxy_url : fmt.url;
                link.setAttribute("download", fmt.filename || `video.${fmt.ext || "mp4"}`);
                if (!useProxy) {
                    link.target = "_blank";
                    link.rel = "noopener";
                }
                link.className = "btn download";
                link.style.padding = "6px 14px";
                link.style.fontSize = "12px";

                const tag = fmt.has_video && fmt.has_audio ? "" : (!fmt.has_video ? " [Audio]" : " [Video Only]");
                const sizeTxt = fmt.filesize_mb ? ` • ${fmt.filesize_mb} MB` : "";
                link.textContent = `↓ ${fmt.resolution} (${(fmt.ext || "mp4").toUpperCase()}${tag}${sizeTxt})`;
                formatsList.appendChild(link);
            });
            if (noteEl) {
                const hasDirectOnly = data.formats.some(f => !f.proxy_url);
                noteEl.textContent = hasDirectOnly
                    ? "Tip: If a large video opens in a new tab instead of auto-saving, click the 3-dots menu (⋮) → Download or press Ctrl+S."
                    : "Direct file download enabled (audio + video streams prioritized).";
            }
        } else if (data.download_url) {
            const link = document.createElement("a");
            link.href = data.proxy_download_url || data.download_url;
            link.target = "_blank";
            link.rel = "noopener";
            link.setAttribute("download", data.filename || "video.mp4");
            link.className = "btn download";
            link.style.padding = "6px 14px";
            link.style.fontSize = "12px";
            link.textContent = "↓ Download Direct Stream";
            formatsList.appendChild(link);
        } else {
            formatsList.innerHTML = `<span style="font-size:12px; color:var(--text-muted);">No downloadable stream returned. Click 'Open Original ↗' above.</span>`;
        }

        document.getElementById("video-results-container").classList.remove("hidden");
        hideStatus("video-status");
    } catch (err) {
        showStatus("video-status", `Error: ${err.message}`);
    } finally {
        btn.disabled = false;
    }
});


// ========================================================
// 8. TOOL: FULL ON-PAGE & TECHNICAL CHECKLIST AUDITOR
// ========================================================
let currentChecklistChecks = [];
let currentChecklistUrl = "";
let checklistBatchResults = [];

function parseChecklistUrls(raw) {
    if (!raw) return [];
    // Extract http/https URLs even if pasted from visual tree (├──, └──, etc.)
    const matches = raw.match(/https?:\/\/[^\s,|"'<>]+/gi);
    if (matches && matches.length > 0) {
        return Array.from(new Set(matches.map(u => u.trim()))).slice(0, 100);
    }
    // Fallback: line/space/comma split cleaning tree chars
    const lines = raw
        .replace(/[├└│─🌐]/g, " ")
        .split(/[\n,\s]+/)
        .map(s => s.trim())
        .filter(s => s.length > 3 && s.includes("."));
    return Array.from(new Set(lines)).slice(0, 100);
}

const checklistInputEl = document.getElementById("checklist-url-input");
const checklistCountEl = document.getElementById("checklist-url-count");

if (checklistInputEl && checklistCountEl) {
    checklistInputEl.addEventListener("input", () => {
        const urls = parseChecklistUrls(checklistInputEl.value);
        checklistCountEl.textContent = `${urls.length} URL${urls.length === 1 ? "" : "s"}`;
    });
}

function formatChecklistValueChips(rawVal) {
    if (!rawVal) return `<div class="checklist-data-chip">—</div>`;
    const parts = String(rawVal).split(/\n|\s+\|\s+/).map(s => s.trim()).filter(Boolean);
    if (parts.length <= 1 && rawVal.length <= 160) {
        return `<div class="checklist-data-chip">${escapeHtml(rawVal)}</div>`;
    }
    if (parts.length <= 4) {
        return parts.map(p => `<div class="checklist-data-chip">${escapeHtml(p)}</div>`).join("");
    }
    const preview = parts.slice(0, 3).map(p => `<div class="checklist-data-chip">${escapeHtml(p)}</div>`).join("");
    const rest = parts.slice(3).map(p => `<div class="checklist-data-chip">${escapeHtml(p)}</div>`).join("");
    return `${preview}<details class="checklist-details-toggle"><summary>Show ${parts.length - 3} more lines</summary><div style="display:flex; flex-direction:column; gap:6px; margin-top:6px;">${rest}</div></details>`;
}

function renderHeadingTreeValue(tree) {
    if (!Array.isArray(tree) || tree.length === 0) {
        return `<div class="checklist-data-chip">No headings (H1–H6) found</div>`;
    }
    const counts = { h1: 0, h2: 0, h3: 0, h4: 0, h5: 0, h6: 0 };
    tree.forEach(h => { if (counts[h.tag] !== undefined) counts[h.tag]++; });
    const summaryHtml = Object.entries(counts)
        .filter(([t, c]) => c > 0 || t === "h1" || t === "h2" || t === "h3")
        .map(([t, c]) => `<span class="heading-tree-count-pill"><span class="heading-tag-${t}">${t.toUpperCase()}</span>: ${c}</span>`)
        .join("");
    const nodesHtml = tree.map(h => {
        const padPx = Math.max(0, (h.level || 1) - 1) * 18 + 4;
        const linkFlag = h.has_link ? `<span class="heading-link-flag" title="Heading contains an <a> link">&lt;a&gt;</span>` : "";
        return `
            <div class="heading-tree-node" style="padding-left: ${padPx}px;">
                <span class="heading-tag-badge heading-tag-${escapeHtml(h.tag)}">${escapeHtml(h.tag)}</span>
                <span class="heading-node-text">${escapeHtml(h.text)}</span>
                ${linkFlag}
            </div>
        `;
    }).join("");
    return `<div class="heading-tree-box"><div class="heading-tree-summary">${summaryHtml}</div>${nodesHtml}</div>`;
}

function mountSchemaInspector(mountEl, sv) {
    if (!mountEl || !sv) return;
    const groups = Array.isArray(sv.groups) ? sv.groups : [];
    let selectedGroupIdx = null;
    let selectedItemFilter = "ALL";
    let collapsedItems = {};

    const renderCounts = (errs, warns, items = null) => {
        const errCls = errs > 0 ? "sv-count-err" : "";
        const warnCls = warns > 0 ? "sv-count-warn" : "";
        const itemsHtml = items !== null ? `<span>${items} ${items === 1 ? "ITEM" : "ITEMS"}</span>` : "";
        return `<div class="sv-counts"><span class="${errCls}">${errs} ${errs === 1 ? "ERROR" : "ERRORS"}</span><span class="${warnCls}">${warns} ${warns === 1 ? "WARNING" : "WARNINGS"}</span>${itemsHtml}</div>`;
    };

    const render = () => {
        if (selectedGroupIdx === null || !groups[selectedGroupIdx]) {
            const typeOptions = groups.map((g, idx) => `<option value="${idx}">${escapeHtml(g.type)} (${g.item_count})</option>`).join("");
            const quickSelect = groups.length > 0
                ? `<select class="sv-select sv-quick-type-select" aria-label="Select schema to inspect"><option value="">Inspect Schema... ▾</option>${typeOptions}</select>`
                : "";
            const errBanner = sv.parse_errors > 0
                ? `<div class="checklist-data-chip" style="border-color:#FECACA; background:#FEF2F2; color:#991B1B;">⚠️ ${sv.parse_errors} malformed JSON-LD script block(s) could not be parsed.</div>`
                : "";
            const cardsHtml = groups.length > 0
                ? groups.map((g, idx) => `
                    <button type="button" class="sv-type-card" data-sv-group-idx="${idx}">
                        <span class="sv-type-name">${escapeHtml(g.type)}</span>
                        <span class="sv-header-right">
                            ${renderCounts(g.error_count || 0, g.warning_count || 0, g.item_count || 0)}
                            <span style="color:#64748B; font-size:15px; line-height:1;">▾</span>
                        </span>
                    </button>
                `).join("")
                : `<div style="font-size:13px; color:#64748B; padding:6px 2px;">No JSON-LD structured data items detected on this page.</div>`;

            mountEl.innerHTML = `
                <div class="sv-container">
                    <div class="sv-header">
                        <div class="sv-title-left">
                            <span class="sv-title">Detected</span>
                            ${quickSelect}
                        </div>
                        <div class="sv-header-right">
                            ${renderCounts(sv.total_errors || 0, sv.total_warnings || 0, sv.total_items || 0)}
                        </div>
                    </div>
                    <div class="sv-list-body">
                        ${errBanner}
                        ${cardsHtml}
                    </div>
                </div>
            `;

            mountEl.querySelectorAll(".sv-type-card").forEach(btn => {
                btn.addEventListener("click", () => {
                    selectedGroupIdx = parseInt(btn.getAttribute("data-sv-group-idx"), 10);
                    selectedItemFilter = "ALL";
                    collapsedItems = {};
                    render();
                });
            });
            mountEl.querySelector(".sv-quick-type-select")?.addEventListener("change", (e) => {
                if (e.target.value !== "") {
                    selectedGroupIdx = parseInt(e.target.value, 10);
                    selectedItemFilter = "ALL";
                    collapsedItems = {};
                    render();
                }
            });
            return;
        }

        const group = groups[selectedGroupIdx];
        const items = Array.isArray(group.items) ? group.items : [];
        const filterOpts = `<option value="ALL"${selectedItemFilter === "ALL" ? " selected" : ""}>All (${items.length})</option>` +
            items.map((it, idx) => `<option value="${idx}"${selectedItemFilter === String(idx) ? " selected" : ""}>Item #${idx + 1}${it.id ? ` — ${escapeHtml(it.id.split("/").pop() || it.id).slice(0, 28)}` : ""}</option>`).join("");

        const typeJumpOpts = groups.map((g, idx) => `<option value="${idx}"${idx === selectedGroupIdx ? " selected" : ""}>${escapeHtml(g.type)} (${g.item_count})</option>`).join("");

        const visibleItems = selectedItemFilter === "ALL"
            ? items.map((it, idx) => ({ it, idx }))
            : (items[parseInt(selectedItemFilter, 10)] ? [{ it: items[parseInt(selectedItemFilter, 10)], idx: parseInt(selectedItemFilter, 10) }] : []);

        const itemsHtml = visibleItems.map(({ it, idx }) => {
            const isCollapsed = !!collapsedItems[idx];
            const errList = (it.errors || []).map(e => `<div style="padding:6px 14px; font-size:12px; color:#991B1B; background:#FEF2F2; border-bottom:1px solid #FECACA;">Error: ${escapeHtml(e)}</div>`).join("");
            const rowsHtml = (it.rows || []).map(r => {
                const padLeft = 16 + ((r.i || 0) * 22);
                const rowClass = r.g ? " class=\"sv-section-row\"" : "";
                return `
                    <tr${rowClass}>
                        <td class="sv-key-cell" style="padding-left: ${padLeft}px;">${escapeHtml(r.k)}</td>
                        <td class="sv-val-cell">${r.v ? escapeHtml(r.v) : ""}</td>
                    </tr>
                `;
            }).join("");
            const emptyRows = (!rowsHtml) ? `<tr><td class="sv-val-cell" colspan="2" style="color:#64748B;">No properties inside this node.</td></tr>` : "";
            return `
                <div class="sv-item-card">
                    <button type="button" class="sv-item-card-header" data-sv-toggle-idx="${idx}">
                        <div>
                            <div class="sv-item-card-title">${escapeHtml(group.type)}${items.length > 1 ? ` (#${idx + 1})` : ""}</div>
                            ${it.id ? `<div class="sv-item-card-id">ID: ${escapeHtml(it.id)}</div>` : ""}
                        </div>
                        <div class="sv-header-right">
                            ${renderCounts((it.errors || []).length, (it.warnings || []).length, null)}
                            <span class="sv-item-chevron">${isCollapsed ? "⌄" : "⌃"}</span>
                        </div>
                    </button>
                    <div class="${isCollapsed ? "hidden" : ""}">
                        ${errList}
                        <table class="sv-table"><tbody>${rowsHtml}${emptyRows}</tbody></table>
                    </div>
                </div>
            `;
        }).join("");

        mountEl.innerHTML = `
            <div class="sv-container">
                <div class="sv-header">
                    <div class="sv-title-left">
                        <button type="button" class="sv-back-btn">← ${escapeHtml(group.type)}</button>
                        ${groups.length > 1 ? `<select class="sv-select sv-switch-type-select" aria-label="Switch schema type">${typeJumpOpts}</select>` : ""}
                    </div>
                    <div class="sv-header-right">
                        <select class="sv-select sv-item-filter-select" aria-label="Filter items">${filterOpts}</select>
                    </div>
                </div>
                <div class="sv-list-body">
                    ${itemsHtml}
                </div>
            </div>
        `;

        mountEl.querySelector(".sv-back-btn")?.addEventListener("click", () => {
            selectedGroupIdx = null;
            render();
        });
        mountEl.querySelector(".sv-switch-type-select")?.addEventListener("change", (e) => {
            selectedGroupIdx = parseInt(e.target.value, 10);
            selectedItemFilter = "ALL";
            collapsedItems = {};
            render();
        });
        mountEl.querySelector(".sv-item-filter-select")?.addEventListener("change", (e) => {
            selectedItemFilter = e.target.value;
            render();
        });
        mountEl.querySelectorAll(".sv-item-card-header").forEach(btn => {
            btn.addEventListener("click", () => {
                const idx = btn.getAttribute("data-sv-toggle-idx");
                collapsedItems[idx] = !collapsedItems[idx];
                render();
            });
        });
    };

    render();
}

function renderChecklistTable(filter = "ALL") {
    const container = document.getElementById("checklist-cards-container");
    if (!container) return;
    container.innerHTML = "";

    const filtered = filter === "ALL"
        ? currentChecklistChecks
        : currentChecklistChecks.filter(c => c.status === filter);

    if (filtered.length === 0) {
        container.innerHTML = `<div class="card" style="text-align:center; color:var(--text-muted); font-family:var(--font-mono);">No checks match this filter.</div>`;
        return;
    }

    // Group checks by category preserving order
    const groups = [];
    const groupMap = {};
    filtered.forEach(chk => {
        if (!groupMap[chk.category]) {
            groupMap[chk.category] = [];
            groups.push(chk.category);
        }
        groupMap[chk.category].push(chk);
    });

    let globalIdx = 1;
    groups.forEach(cat => {
        const items = groupMap[cat];
        const passCount = items.filter(i => i.status === "PASS").length;
        const failCount = items.filter(i => i.status === "FAIL").length;
        const warnCount = items.filter(i => i.status === "WARN").length;

        const card = document.createElement("div");
        card.className = "checklist-category-group";

        const headerEl = document.createElement("div");
        headerEl.className = "checklist-category-header";
        headerEl.innerHTML = `
            <span class="checklist-category-title">${escapeHtml(cat)}</span>
            <div style="display:flex; gap:6px; flex-wrap:wrap;">
                <span class="pill pill-ok">${passCount} Pass</span>
                ${warnCount ? `<span class="pill pill-warn">${warnCount} Warn</span>` : ""}
                ${failCount ? `<span class="pill pill-bad">${failCount} Fail</span>` : ""}
            </div>
        `;

        const colHeadersEl = document.createElement("div");
        colHeadersEl.className = "checklist-col-headers";
        colHeadersEl.innerHTML = `
            <div>#</div>
            <div>Status</div>
            <div>Particular</div>
            <div>Detected Value</div>
            <div>Remark</div>
        `;

        const rowsWrap = document.createElement("div");
        items.forEach(chk => {
            const pillClass = chk.status === "PASS" ? "pill-ok" : (chk.status === "WARN" ? "pill-warn" : "pill-bad");
            const rowEl = document.createElement("div");
            rowEl.className = "checklist-item-row";

            let detectedHtml = "";
            if (Array.isArray(chk.heading_tree)) {
                detectedHtml = renderHeadingTreeValue(chk.heading_tree);
            } else if (chk.schema_viewer) {
                const sv = chk.schema_viewer;
                const detNames = (sv.groups || []).map(g => `${g.type} (${g.item_count})`).join(", ") || "None";
                const expLine = String(chk.value || "").split("\n").find(l => l.startsWith("Expected:")) || "";
                detectedHtml = `<div class="checklist-data-chip">Detected (${sv.total_items || 0}): ${escapeHtml(detNames)}</div>` +
                    (expLine ? `<div class="checklist-data-chip">${escapeHtml(expLine)}</div>` : "");
            } else {
                detectedHtml = formatChecklistValueChips(chk.value);
            }

            rowEl.innerHTML = `
                <div class="checklist-row-num">#${globalIdx++}</div>
                <div><span class="pill ${pillClass}" style="margin-left:0; padding:4px 10px;">${chk.status}</span></div>
                <div class="checklist-item-title">${escapeHtml(chk.particular)}</div>
                <div class="checklist-data-chips">${detectedHtml}</div>
                <div class="checklist-item-remark">${escapeHtml(chk.remark)}</div>
            `;

            if (chk.schema_viewer) {
                const svWrap = document.createElement("div");
                svWrap.className = "checklist-schema-inspector-wrap";
                rowEl.appendChild(svWrap);
                mountSchemaInspector(svWrap, chk.schema_viewer);
            }

            rowsWrap.appendChild(rowEl);
        });

        card.appendChild(headerEl);
        card.appendChild(colHeadersEl);
        card.appendChild(rowsWrap);
        container.appendChild(card);
    });
}

let currentDisplayedInternalLinks = [];

function displayChecklistResult(data) {
    if (!data) return;
    currentChecklistUrl = data.url;
    currentChecklistChecks = data.checks || [];
    currentDisplayedInternalLinks = data.internal_links || [];

    const scoreEl = document.getElementById("checklist-score");
    scoreEl.textContent = `${data.score}%`;
    scoreEl.className = `stat-value ${data.score >= 80 ? 'ok' : data.score >= 50 ? 'warn' : 'bad'}`;

    document.getElementById("checklist-passed").textContent = data.summary.passed;
    document.getElementById("checklist-warned").textContent = data.summary.warned;
    document.getElementById("checklist-failed").textContent = data.summary.failed;

    const psLink = document.getElementById("checklist-pagespeed-link");
    if (psLink) {
        psLink.href = `https://pagespeed.web.dev/analysis?url=${encodeURIComponent(data.url)}`;
    }

    // Reset filter visual to All
    document.querySelectorAll(".checklist-filter-btn").forEach(b => {
        const isAll = b.getAttribute("data-filter") === "ALL";
        b.style.borderColor = isAll ? "var(--brand-cobalt)" : "var(--border-color)";
        b.style.color = isAll ? "var(--brand-cobalt)" : "var(--text-navy)";
    });

    renderChecklistTable("ALL");

    const treeCard = document.getElementById("checklist-link-tree-card");
    const treeEl = document.getElementById("checklist-link-tree");
    const intLinks = currentDisplayedInternalLinks;
    if (treeCard && treeEl && intLinks.length > 0) {
        let html = `<div style="font-weight:700; color:var(--brand-cobalt); font-size:13px;">🌐 ${escapeHtml(data.url)} — ${intLinks.length} unique body internal link(s)</div>`;
        html += `<div class="link-tree-grid">`;
        intLinks.forEach(lnk => {
            html += `<a href="${lnk}" target="_blank" class="link-tree-node" title="${escapeHtml(lnk)}">↗ ${escapeHtml(lnk)}</a>`;
        });
        html += `</div>`;
        treeEl.innerHTML = html;
        treeCard.classList.remove("hidden");
    } else if (treeCard) {
        treeCard.classList.add("hidden");
    }
}

document.getElementById("checklist-copy-links-btn")?.addEventListener("click", () => {
    if (!currentDisplayedInternalLinks || currentDisplayedInternalLinks.length === 0) return;
    navigator.clipboard.writeText(currentDisplayedInternalLinks.join("\n")).then(() => {
        alert(`Copied ${currentDisplayedInternalLinks.length} internal URLs to clipboard!`);
    });
});

document.getElementById("checklist-page-select")?.addEventListener("change", (e) => {
    const idx = parseInt(e.target.value, 10);
    if (!isNaN(idx) && checklistBatchResults[idx]) {
        displayChecklistResult(checklistBatchResults[idx]);
    }
});

async function discoverChecklistUrls(autoRun = false) {
    const srcEl = document.getElementById("checklist-auto-source");
    const limitEl = document.getElementById("checklist-auto-limit");
    const loadBtn = document.getElementById("checklist-load-source-btn");
    const runBtn = document.getElementById("checklist-auto-run-btn");

    const sourceUrl = (srcEl?.value || "").trim();
    if (!sourceUrl) return alert("Please enter a website URL, /robots.txt URL, or sitemap.xml URL.");
    const maxUrls = parseInt(limitEl?.value || "30", 10) || 30;

    if (loadBtn) loadBtn.disabled = true;
    if (runBtn) runBtn.disabled = true;
    showStatus("checklist-discover-status", `Scanning ${escapeHtml(sourceUrl)} for sitemaps & page URLs...`, true);

    try {
        const resp = await fetch(`${API_BASE}/api/full-checklist-audit`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
                action: "discover_urls",
                source_url: sourceUrl,
                max_urls: maxUrls
            })
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || "Discovery failed");

        const urls = data.urls || [];
        if (checklistInputEl) {
            checklistInputEl.value = urls.join("\n");
            checklistInputEl.dispatchEvent(new Event("input"));
        }
        const totalMsg = data.total_found && data.total_found > urls.length
            ? ` (loaded top ${urls.length} of ${data.total_found} found across ${(data.sitemaps_checked || []).length} sitemap(s))`
            : ` across ${(data.sitemaps_checked || []).length} sitemap(s)`;
        showStatus("checklist-discover-status", `✅ Loaded ${urls.length} page URL(s)${totalMsg}.`, false);

        if (autoRun && urls.length > 0) {
            document.getElementById("checklist-run-btn")?.click();
        }
    } catch (err) {
        showStatus("checklist-discover-status", `❌ ${escapeHtml(err.message)}`, false);
    } finally {
        if (loadBtn) loadBtn.disabled = false;
        if (runBtn) runBtn.disabled = false;
    }
}

document.getElementById("checklist-load-source-btn")?.addEventListener("click", () => discoverChecklistUrls(false));
document.getElementById("checklist-auto-run-btn")?.addEventListener("click", () => discoverChecklistUrls(true));

document.getElementById("checklist-clear-btn")?.addEventListener("click", () => {
    const srcEl = document.getElementById("checklist-auto-source");
    if (srcEl) srcEl.value = "";
    hideStatus("checklist-discover-status");
    if (checklistInputEl) checklistInputEl.value = "";
    if (checklistCountEl) checklistCountEl.textContent = "0 URLs";
    document.getElementById("checklist-results-container").classList.add("hidden");
    hideStatus("checklist-status");
    checklistBatchResults = [];
    currentChecklistChecks = [];
    currentChecklistUrl = "";
});

document.getElementById("checklist-run-btn")?.addEventListener("click", async () => {
    const raw = document.getElementById("checklist-url-input").value;
    const urls = parseChecklistUrls(raw);
    if (urls.length === 0) return alert("Please enter at least one valid website URL.");

    const btn = document.getElementById("checklist-run-btn");
    btn.disabled = true;
    document.getElementById("checklist-results-container").classList.add("hidden");
    checklistBatchResults = [];
    const domainSiteCache = {};

    try {
        for (let i = 0; i < urls.length; i++) {
            const targetUrl = urls[i];
            showStatus("checklist-status", `Auditing (${i + 1}/${urls.length}): ${targetUrl}...`, true);

            let hostKey = targetUrl;
            try {
                hostKey = new URL(targetUrl.startsWith("http") ? targetUrl : "https://" + targetUrl).hostname.replace(/^www\./, "");
            } catch (e) {}

            const resp = await fetch(`${API_BASE}/api/full-checklist-audit`, {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    action: "audit",
                    url: targetUrl,
                    cached_site_checks: domainSiteCache[hostKey] || null
                })
            });

            if (!resp.ok) {
                const errText = await resp.text();
                throw new Error(`Failed on ${targetUrl}: ${errText}`);
            }

            const data = await resp.json();
            if (data.site_checks_cache && !domainSiteCache[hostKey]) {
                domainSiteCache[hostKey] = data.site_checks_cache;
            }
            checklistBatchResults.push(data);
        }

        const selWrap = document.getElementById("checklist-page-selector-wrap");
        const selEl = document.getElementById("checklist-page-select");
        if (selWrap && selEl) {
            if (checklistBatchResults.length > 1) {
                selEl.innerHTML = "";
                checklistBatchResults.forEach((res, idx) => {
                    const opt = document.createElement("option");
                    opt.value = idx;
                    opt.textContent = `[${res.score}%] ${res.url} (${res.summary.passed} Pass / ${res.summary.warned} Warn / ${res.summary.failed} Fail)`;
                    selEl.appendChild(opt);
                });
                selWrap.classList.remove("hidden");
            } else {
                selWrap.classList.add("hidden");
            }
        }

        if (checklistBatchResults.length > 0) {
            displayChecklistResult(checklistBatchResults[0]);
            document.getElementById("checklist-results-container").classList.remove("hidden");
        }
        hideStatus("checklist-status");
    } catch (err) {
        showStatus("checklist-status", `Error: ${err.message}`);
    } finally {
        btn.disabled = false;
    }
});

document.querySelectorAll(".checklist-filter-btn").forEach(btn => {
    btn.addEventListener("click", () => {
        document.querySelectorAll(".checklist-filter-btn").forEach(b => {
            b.style.borderColor = "var(--border-color)";
            b.style.color = "var(--text-navy)";
        });
        btn.style.borderColor = "var(--brand-cobalt)";
        btn.style.color = "var(--brand-cobalt)";
        renderChecklistTable(btn.getAttribute("data-filter"));
    });
});

document.getElementById("checklist-export-btn")?.addEventListener("click", async () => {
    if (checklistBatchResults.length === 0) return alert("Please run the checklist first.");
    const btn = document.getElementById("checklist-export-btn");
    btn.disabled = true;
    btn.textContent = "Generating Excel...";

    try {
        const exportResults = checklistBatchResults.map(pageRes => ({
            ...pageRes,
            checks: (pageRes.checks || []).map(({ schema_viewer, heading_tree, ...rest }) => rest)
        }));
        const resp = await fetch(`${API_BASE}/api/full-checklist-audit`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ action: "export_batch_excel", results: exportResults })
        });
        if (!resp.ok) throw new Error("Export failed");
        const blob = await resp.blob();
        downloadBlob(blob, `full_seo_checklist_${new Date().toISOString().slice(0, 10)}.xlsx`);
    } catch (err) {
        alert("Failed to export Excel: " + err.message);
    } finally {
        btn.disabled = false;
        btn.textContent = "↓ Export Checklist & Old Data (.xlsx)";
    }
});

