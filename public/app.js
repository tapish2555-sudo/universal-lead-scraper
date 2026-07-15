const SESSION_KEY = "leadScraper.session";
const ACCOUNT_KEY = "leadScraper.account";
const HISTORY_KEY = "leadScraper.history";
const SETTINGS_KEY = "leadScraper.settings";
const LOCAL_SERVER_ORIGIN = "http://localhost:3000";
const DEFAULT_SETTINGS = {
    export: {
        defaultFormat: "xlsx",
        fields: []
    },
    notifications: {
        scrapeComplete: true,
        errorAlert: true
    },
    appearance: {
        theme: "light"
    }
};
const DEFAULT_SESSION = {
    name: "Lead Scraper User",
    email: "local@lead-scraper",
    company: "",
    role: "Lead manager",
    phone: ""
};

function redirectFilePageToServer() {
    if (window.location.protocol !== "file:") return false;

    const fileName = decodeURIComponent(window.location.pathname.split(/[\\/]/).pop() || "").toLowerCase();
    const routes = {
        "index.html": "/",
        "dashboard.html": "/dashboard",
        "leads.html": "/leads",
        "profile.html": "/profile",
        "settings.html": "/settings",
        "saved-leads.html": "/saved-leads"
    };
    const route = routes[fileName] || "/";
    window.location.replace(LOCAL_SERVER_ORIGIN + route + window.location.search + window.location.hash);
    return true;
}

const redirectingToLocalServer = redirectFilePageToServer();
const params = new URLSearchParams(window.location.search);
const pagePath = window.location.pathname;
const isAuthPage = pagePath === "/" || pagePath.endsWith("/index.html");

function escapeHtml(value) {
    return String(value || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#039;");
}

function readJson(key, fallback) {
    try {
        return JSON.parse(localStorage.getItem(key)) || fallback;
    } catch {
        return fallback;
    }
}

function writeJson(key, value) {
    localStorage.setItem(key, JSON.stringify(value));
}

function showToast(message, state = "success") {
    let host = document.getElementById("toastHost");
    if (!host) {
        host = document.createElement("div");
        host.id = "toastHost";
        host.className = "toast-host";
        document.body.appendChild(host);
    }

    const toast = document.createElement("div");
    toast.className = "toast " + state;
    toast.setAttribute("role", "status");
    toast.textContent = message;
    host.appendChild(toast);

    window.setTimeout(() => {
        toast.classList.add("leaving");
        window.setTimeout(() => toast.remove(), 220);
    }, 2600);
}

function wait(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
}

function getAccount() {
    return readJson(ACCOUNT_KEY, null);
}

function setSession(user) {
    writeJson(SESSION_KEY, user);
}

function getSession() {
    return readJson(SESSION_KEY, null);
}

function getHistory() {
    return readJson(HISTORY_KEY, []);
}

function getSettings() {
    const settings = readJson(SETTINGS_KEY, DEFAULT_SETTINGS);
    return {
        ...DEFAULT_SETTINGS,
        ...settings,
        export: { ...DEFAULT_SETTINGS.export, ...(settings.export || {}) },
        notifications: { ...DEFAULT_SETTINGS.notifications, ...(settings.notifications || {}) },
        appearance: { ...DEFAULT_SETTINGS.appearance, ...(settings.appearance || {}) }
    };
}

function saveSettings(settings) {
    writeJson(SETTINGS_KEY, settings);
}

function applyAppearance() {
    document.body.classList.toggle("dark-mode", getSettings().appearance.theme === "dark");
}

function initials(name, email) {
    const source = (name || email || "Lead Scraper").trim();
    const parts = source.split(/\s+/).filter(Boolean);
    if (parts.length >= 2) return (parts[0][0] + parts[1][0]).toUpperCase();
    return source.slice(0, 2).toUpperCase();
}

function saveHistory(entry) {
    const history = getHistory();
    const next = [
        {
            ...entry,
            savedAt: new Date().toISOString()
        },
        ...history
    ];
    writeJson(HISTORY_KEY, next);
}

function buildExportUrl(format, filters = {}) {
    const query = new URLSearchParams({ format });
    if (filters.file) query.set("file", filters.file);
    if (filters.business) query.set("business", filters.business);
    if (filters.city) query.set("city", filters.city);
    const fields = Array.isArray(filters.fields) ? filters.fields : [];
    if (fields.length) query.set("fields", fields.join(","));
    return "/download?" + query.toString();
}

function renderExportButtons(filters = {}) {
    const formats = [
        ["csv", "CSV"],
        ["xlsx", "Excel"],
        ["docx", "DOC"],
        ["pdf", "PDF"]
    ];

    return '<div class="actions export-actions">' + formats.map(([format, label]) => (
            '<a class="button secondary-button" href="' + buildExportUrl(format, filters) + '" data-export-link="' + format + '">' + label + '</a>'
    )).join("") + '</div>';
}

function requireSession() {
    if (isAuthPage) return null;

    const session = getSession();
    if (!session) {
        const defaultSession = { ...DEFAULT_SESSION };
        setSession(defaultSession);
        return defaultSession;
    }

    return session;
}

function hydrateUser(session) {
    if (!session) return;

    document.querySelectorAll("#userName").forEach(el => {
        el.textContent = session.name || "Lead Scraper User";
    });

    document.querySelectorAll("#userEmail").forEach(el => {
        el.textContent = session.email || "";
    });

    document.querySelectorAll("#userInitials").forEach(el => {
        el.textContent = initials(session.name, session.email);
    });
}

function setupLogout() {
    document.querySelectorAll("[data-logout]").forEach(button => {
        button.addEventListener("click", () => {
            localStorage.removeItem(SESSION_KEY);
            window.location.href = "/";
        });
    });
}

function setupAuthPage() {
    if (!isAuthPage) return;

    if (getSession()) {
        window.location.href = "/dashboard";
        return;
    }

    const tabButtons = document.querySelectorAll(".auth-tabs [data-auth-tab]");
    const authTabTriggers = document.querySelectorAll("[data-auth-tab]");
    const panels = document.querySelectorAll("[data-auth-panel]");

    authTabTriggers.forEach(button => {
        button.addEventListener("click", () => {
            const target = button.dataset.authTab;
            tabButtons.forEach(item => item.classList.toggle("active", item.dataset.authTab === target));
            panels.forEach(panel => panel.classList.toggle("hidden", panel.dataset.authPanel !== target));
        });
    });

    const loginForm = document.getElementById("loginForm");
    const registerForm = document.getElementById("registerForm");
    const forgotPasswordForm = document.getElementById("forgotPasswordForm");
    const forgotPasswordMessage = document.getElementById("forgotPasswordMessage");

    document.querySelector("[data-show-forgot]")?.addEventListener("click", () => {
        tabButtons.forEach(item => item.classList.remove("active"));
        panels.forEach(panel => panel.classList.toggle("hidden", panel.dataset.authPanel !== "forgot"));
    });

    loginForm?.addEventListener("submit", event => {
        event.preventDefault();
        const form = new FormData(loginForm);
        const email = String(form.get("email") || "").trim();
        const account = getAccount();
        const nameFromEmail = email.split("@")[0].replace(/[._-]+/g, " ");
        const user = account && account.email === email
            ? account
            : { name: nameFromEmail || "Lead Scraper User", email, company: "", role: "Lead manager" };

        setSession(user);
        window.location.href = "/dashboard";
    });

    registerForm?.addEventListener("submit", event => {
        event.preventDefault();
        const form = new FormData(registerForm);
        const account = {
            name: String(form.get("name") || "").trim(),
            email: String(form.get("email") || "").trim(),
            company: String(form.get("company") || "").trim(),
            role: "Lead manager",
            phone: ""
        };

        writeJson(ACCOUNT_KEY, account);
        setSession(account);
        window.location.href = "/dashboard";
    });

    forgotPasswordForm?.addEventListener("submit", event => {
        event.preventDefault();
        const form = new FormData(forgotPasswordForm);
        const email = String(form.get("email") || "").trim();
        const account = getAccount();
        const updated = account && account.email === email
            ? { ...account }
            : {
                name: email.split("@")[0].replace(/[._-]+/g, " ") || "Lead Scraper User",
                email,
                company: "",
                role: "Lead manager",
                phone: ""
            };

        writeJson(ACCOUNT_KEY, updated);
        setSession(updated);
        if (forgotPasswordMessage) forgotPasswordMessage.textContent = "Password reset saved. Opening dashboard...";
        setTimeout(() => {
            window.location.href = "/dashboard";
        }, 700);
    });
}

function renderHistoryTable(target, history = getHistory().map(normalizeSearchHistoryItem)) {
    if (!history.length) {
        target.innerHTML = '<div class="empty slim">No lead searches saved yet.</div>';
        return;
    }

    target.innerHTML = history.map(item => {
        const date = new Date(item.savedAt).toLocaleString([], {
            dateStyle: "medium",
            timeStyle: "short"
        });

        return '<article class="activity-row">' +
            '<div>' +
                '<strong>' + escapeHtml(item.business) + ' in ' + escapeHtml(item.city) + '</strong>' +
                '<span>' + escapeHtml(date) + '</span>' +
            '</div>' +
            '<div><strong>' + Number(item.count || 0) + '</strong><span>leads</span></div>' +
            '<a class="text-link" href="' + buildExportUrl("xlsx", { business: item.business, city: item.city }) + '">XLSX</a>' +
        '</article>';
    }).join("");
}

function normalizeSearchHistoryItem(item) {
    return {
        business: item.business || item.Business || "",
        city: item.city || item.City || "",
        count: item.count ?? item.totalLeads ?? item.leadCount ?? 0,
        totalLinks: item.totalLinks || 0,
        durationLabel: item.durationLabel || "",
        durationMs: item.durationMs || 0,
        fileName: item.fileName || "",
        scrapeMode: item.scrapeMode || "",
        searchTargetCount: item.searchTargetCount || 0,
        savedAt: item.savedAt || item.finishedAt || item.createdAt || new Date().toISOString()
    };
}

async function loadSearchHistory() {
    try {
        const response = await fetch("/api/searches?limit=50");
        if (!response.ok) throw new Error("Could not load searches.");
        const data = await response.json();
        const searches = Array.isArray(data.searches) ? data.searches : [];
        return searches.map(normalizeSearchHistoryItem);
    } catch {
        return getHistory().map(normalizeSearchHistoryItem);
    }
}

async function loadSavedFiles() {
    try {
        const response = await fetch("/api/files");
        if (!response.ok) throw new Error("Could not load files.");
        return await response.json();
    } catch {
        return { files: [] };
    }
}

function renderPaginatedSavedFiles(target, summary, files, page = 1, pageSize = 10) {
    if (!target) return;

    const total = files.length;
    const formats = [
        ["xlsx", "Excel"],
        ["csv", "CSV"],
        ["docx", "DOC"],
        ["pdf", "PDF"]
    ];
    const selectedFormat = target.dataset.selectedFormat || getSettings().export.defaultFormat || "xlsx";
    target.dataset.selectedFormat = selectedFormat;
    const selectedLabel = formats.find(([format]) => format === selectedFormat)?.[1] || selectedFormat.toUpperCase();
    const formatPicker = '<div class="saved-download-picker">' +
        '<div class="saved-download-step">' +
            '<strong>1. Choose format</strong>' +
            '<span>Selected: ' + escapeHtml(selectedLabel) + '</span>' +
        '</div>' +
        '<div class="actions export-actions saved-file-format-actions" aria-label="Choose saved lead download format">' +
            formats.map(([format, label]) => (
                '<button class="secondary-button' + (format === selectedFormat ? ' active' : '') + '" type="button" data-saved-file-format="' + format + '">' + label + '</button>'
            )).join("") +
        '</div>' +
        '<div class="saved-download-step">' +
            '<strong>2. Choose saved lead file</strong>' +
            '<span>Tap a file below to download only that file as ' + escapeHtml(selectedLabel) + '.</span>' +
        '</div>' +
        '</div>';
    if (!total) {
        if (summary) summary.textContent = "No saved lead files found yet.";
        target.innerHTML = formatPicker + '<span class="muted">No lead files found yet.</span>';
        return;
    }

    const totalPages = Math.max(1, Math.ceil(total / pageSize));
    const currentPage = Math.min(Math.max(1, page), totalPages);
    const startIndex = (currentPage - 1) * pageSize;
    const endIndex = Math.min(startIndex + pageSize, total);
    const visibleFiles = files.slice(startIndex, endIndex);
    const rangeLabel = (startIndex + 1) + "-" + endIndex;

    if (summary) {
        summary.textContent = "Showing files " + rangeLabel + " of " + total + ".";
    }

    target.innerHTML = formatPicker + visibleFiles.map(file => (
        '<a class="file-pill saved-file-download-row" href="' + buildExportUrl(selectedFormat, { file: file.name }) + '" download>' +
            '<span class="saved-file-name-group">' +
                '<strong>' + escapeHtml(file.name) + '</strong>' +
            '<span>' + escapeHtml(file.sizeLabel) + ' · ' + selectedFormat.toUpperCase() + '</span>' +
            '</span>' +
            '<span class="saved-file-download-label">Download ' + escapeHtml(selectedLabel) + '</span>' +
        '</a>'
    )).join("") +
        '<div class="pagination-bar file-pagination" aria-label="Saved lead files pagination">' +
            '<button class="secondary-button" type="button" data-file-page-action="prev"' + (currentPage === 1 ? " disabled" : "") + '>Previous</button>' +
            '<span>Page ' + currentPage + ' of ' + totalPages + '</span>' +
            '<button class="secondary-button" type="button" data-file-page-action="next"' + (currentPage === totalPages ? " disabled" : "") + '>Next</button>' +
        '</div>';

    target.querySelector('[data-file-page-action="prev"]')?.addEventListener("click", () => {
        renderPaginatedSavedFiles(target, summary, files, currentPage - 1, pageSize);
    });
    target.querySelector('[data-file-page-action="next"]')?.addEventListener("click", () => {
        renderPaginatedSavedFiles(target, summary, files, currentPage + 1, pageSize);
    });
    target.querySelectorAll("[data-saved-file-format]").forEach(button => {
        button.addEventListener("click", () => {
            target.dataset.selectedFormat = button.dataset.savedFileFormat;
            renderPaginatedSavedFiles(target, summary, files, currentPage, pageSize);
        });
    });
}

function refreshExportLinks() {
    document.querySelectorAll("[data-export-link]").forEach(link => {
        link.href = buildExportUrl(link.dataset.exportLink);
    });
    document.querySelectorAll("[data-default-export]").forEach(link => {
        const format = getSettings().export.defaultFormat || "xlsx";
        link.href = buildExportUrl(format);
        const label = format === "xlsx" ? "Excel" : format === "docx" ? "DOC" : format.toUpperCase();
        const note = link.querySelector("span");
        if (note) note.textContent = "Uses your saved setting: " + label;
    });
}

function renderLeadTable(leads) {
    if (!leads.length) {
        return '<div class="empty">No leads were extracted for this search.</div>';
    }

    const hasContext = leads.some(lead => lead.Business || lead.City);
    const rows = leads.map(lead => {
        const website = lead.Website
            ? '<a href="' + escapeHtml(lead.Website) + '" target="_blank" rel="noreferrer">Open</a>'
            : "";

        return '<tr>' +
            (hasContext ? '<td>' + escapeHtml(lead.Business) + '</td><td>' + escapeHtml(lead.City) + '</td>' : '') +
            '<td>' + escapeHtml(lead.Name) + '</td>' +
            '<td>' + escapeHtml(lead.PinCode) + '</td>' +
            '<td>' + escapeHtml(lead.Phone) + '</td>' +
            '<td>' + escapeHtml(lead.Address) + '</td>' +
            '<td>' + website + '</td>' +
            '<td>' + escapeHtml(lead.Rating) + '</td>' +
            '<td>' + escapeHtml(lead.OpeningHours) + '</td>' +
        '</tr>';
    }).join("");

    return '<div class="table-wrap">' +
        '<table>' +
            '<thead><tr>' + (hasContext ? '<th>Business</th><th>City</th>' : '') + '<th>Name</th><th>PinCode</th><th>Phone</th><th>Address</th><th>Website</th><th>Rating</th><th>Opening Hours</th></tr></thead>' +
            '<tbody>' + rows + '</tbody>' +
        '</table>' +
    '</div>';
}

function setStatus(statusBox, state, title, message) {
    statusBox.className = "panel status " + state;
    statusBox.innerHTML = '<strong>' + escapeHtml(title) + '</strong>' + escapeHtml(message);
}

function formatLiveProgressNote(progress = {}) {
    if (progress.phase === "pincodes") {
        const pinCodeCount = Number(progress.pinCodeCount || progress.pinCodeAreaCount || 0);
        const checked = Number(progress.checkedPinCodeCandidates || 0);
        const total = Number(progress.totalPinCodeCandidates || 0);
        if (checked && total) {
            return "Unique pincodes found: " + pinCodeCount + " · checked " + checked + "/" + total;
        }
        return "Unique pincodes found: " + pinCodeCount;
    }

    if (progress.searchTargetCount) {
        if (progress.currentPinCode) {
            return "Pincode " + escapeHtml(progress.currentPinCode) + " (" + Number(progress.currentPinCodeIndex || 0) + "/" + Number(progress.currentPinCodeTotal || 0) + ")";
        }

        return "Area searches " + Number(progress.completedSearchTargets || 0) + "/" + Number(progress.searchTargetCount || 0);
    }

    return progress.message || "Scrape running";
}

function showLeadError(message) {
    const statusBox = document.getElementById("status");
    const results = document.getElementById("results");
    if (!statusBox || !results) return;

    setStatus(statusBox, "error-state", "Scraper error", message);
    results.innerHTML = "";
}

async function setupLeadsPage() {
    if (!pagePath.includes("/leads")) return;

    const business = (params.get("business") || "").trim();
    const city = (params.get("city") || "").trim();
    const searchTitle = document.getElementById("searchTitle");
    const statusBox = document.getElementById("status");
    const results = document.getElementById("results");
    const leadCount = document.getElementById("leadCount");
    const leadCountNote = document.getElementById("leadCountNote");
    const listingCount = document.getElementById("listingCount");
    const exportName = document.getElementById("exportName");
    const timeTaken = document.getElementById("timeTaken");
    const timeTakenNote = document.getElementById("timeTakenNote");
    const businessInput = document.getElementById("businessInput");
    const cityInput = document.getElementById("cityInput");

    if (businessInput) businessInput.value = business;
    if (cityInput) cityInput.value = city;

    if (!business || !city) {
        searchTitle.textContent = "Find leads";
        return;
    }

    searchTitle.textContent = business + " in " + city;
    setStatus(statusBox, "loading", "Scraping leads...", "Keep this page open while places are checked in hidden background tabs.");

    try {
        const search = new URLSearchParams({
            business,
            city,
            mode: (params.get("mode") || "max").trim(),
            asyncJob: "true"
        });

        ["completePinCodeCoverage", "maxSearchTargets", "maxQueries", "maxLinks", "searchConcurrency", "detailConcurrency", "searchDelayMs", "detailDelayMs", "failedSearchDelayMs", "feedTimeoutMs", "navigationTimeoutMs", "detailNavigationTimeoutMs", "maxScrollRounds", "scrollStableRounds", "browserLaunchTimeoutMs", "headless", "strictCityFilter", "maxHighYieldAreas", "cityAreas", "usePinCodeCoverage", "pinCodeOnly", "pinCodes", "maxPinCodes", "pinCodeAliasCount", "pinCodeLookupDelayMs", "pinCodeLookupRetries", "pinCodeRangeLookupDelayMs", "streamPinCodeRangeScrape", "requirePinCodeCountBeforeScrape", "fetchWebsiteEmails", "areaRadiusKm", "areaCoverageRadiusKm", "areaCoverageStepKm", "areaCoverageCount", "areaAliasCount", "keepDuplicateLeads", "detailOpenAttemptsPerTry", "failedLinkRetries", "failedLinkRetryDelayMs"].forEach(key => {
            const value = params.get(key);
            if (value !== null) search.set(key, value);
        });

        const response = await fetch("/api/leads?" + search.toString());
        let data = await response.json();

        if (!response.ok) {
            throw new Error(data.error || "Could not scrape leads.");
        }

        if (response.status === 202 && data.id) {
            let job = data;

            while (job.status === "running") {
                const progress = job.progress || {};
                leadCount.textContent = Number(progress.leadCount || 0);
                leadCountNote.textContent = formatLiveProgressNote(progress);
                listingCount.textContent = Number(progress.totalLinks || 0);
                exportName.textContent = progress.fileName || "Saving...";
                timeTaken.textContent = job.durationLabel || progress.durationLabel || "0s";
                timeTakenNote.textContent = progress.processedLinks
                    ? (progress.currentPinCode
                        ? "This pincode leads: " + Number(progress.currentPinCodeLeads || 0)
                        : "Opened " + Number(progress.processedLinks || 0) + " listing pages")
                    : "Live scrape in progress";
                setStatus(statusBox, "loading", "Scraping leads...", progress.message || "The scrape is running in the background.");

                await wait(4000);
                const jobResponse = await fetch("/api/scrape-job?id=" + encodeURIComponent(job.id));
                job = await jobResponse.json();

                if (!jobResponse.ok) {
                    throw new Error(job.error || "Could not read scrape progress.");
                }
            }

            if (job.status === "failed") {
                throw new Error(job.error || "Scrape failed.");
            }

            data = job.result;
            if (!data) throw new Error("Scrape finished without a result payload.");
        }

        const searchTargetNote = data.searchTargetCount
            ? "Searched " + data.searchTargetCount + " targeted searches"
            : "Completed for " + city;

        leadCount.textContent = data.results.length;
        leadCountNote.textContent = searchTargetNote;
        listingCount.textContent = data.totalLinks;
        exportName.textContent = data.fileName;
        timeTaken.textContent = data.durationLabel || "0s";
        timeTakenNote.textContent = data.averageMsPerLead
            ? "Average " + Math.round(data.averageMsPerLead / 1000) + "s per lead"
            : "No leads scraped";

        const stats = data.scrapeStats || {};
        const cityFilterNote = stats.outsideCitySkipped
            ? " Skipped " + stats.outsideCitySkipped + " listings outside " + city + "."
            : "";
        const nearbyNote = stats.includedNearby
            ? " Included " + stats.includedNearby + " nearby/listed results."
            : "";
        const skippedNote = stats.duplicateSkipped || stats.noNameSkipped || stats.failedOpen
            ? " Skipped " + (stats.duplicateSkipped || 0) + " duplicates, " + (stats.noNameSkipped || 0) + " without names, " + (stats.failedOpen || 0) + " failed links."
            : "";
        const duplicateNote = stats.keepDuplicateLeads
            ? " Duplicate listings were kept."
            : "";
        const areaNote = stats.cityAreaCount
            ? " Covered " + stats.cityAreaCount + " city areas one by one with " + (data.areaTargetCount || stats.areaTargetCount || 0) + " Google Maps area searches."
            : (stats.areaTargetCount || data.areaTargetCount)
            ? " Covered " + (data.areaTargetCount || stats.areaTargetCount || 0) + " generated Google Maps area searches."
            : "";
        const pinCodeNote = stats.pinCodeCount
            ? " Covered " + (stats.pinCodeAreaCount || (data.pinCodeAreas || []).length || stats.pinCodeCount) + " pincode areas (" + stats.pinCodeCount + " pincodes) one by one with " + (data.pinCodeTargetCount || stats.pinCodeTargetCount || 0) + " pincode searches."
            : "";

        const sourceLabel = data.totalLinks + " Google Maps listings";
        setStatus(statusBox, "done", "Done", "Scraped " + data.results.length + " leads from " + sourceLabel + " across " + (data.searchTargetCount || 1) + " targeted searches in " + (data.durationLabel || "0s") + "." + pinCodeNote + areaNote + duplicateNote + nearbyNote + cityFilterNote + skippedNote);
        if (getSettings().notifications.scrapeComplete && "Notification" in window) {
            if (Notification.permission === "granted") new Notification("Lead scrape complete", { body: "Scraped " + data.results.length + " leads for " + business + " in " + city + "." });
            else if (Notification.permission !== "denied") Notification.requestPermission();
        }
        results.innerHTML = '<div class="download-action">' +
            renderExportButtons({ business, city }) +
            '<a class="text-link legacy-download" href="/download?file=' + encodeURIComponent(data.fileName) + '">Original Excel file</a>' +
            '</div>' + renderLeadTable(data.results);

        saveHistory({
            business,
            city,
            count: data.results.length,
            totalLinks: data.totalLinks,
            durationLabel: data.durationLabel,
            durationMs: data.durationMs,
            fileName: data.fileName,
            scrapeMode: data.scrapeMode,
            searchTargetCount: data.searchTargetCount
        });
    } catch (error) {
        if (getSettings().notifications.errorAlert) window.alert("Scraper error: " + error.message);
        showLeadError(error.message);
    }
}

async function setupSavedLeadsPage() {
    if (!pagePath.includes("/saved-leads")) return;

    const fileList = document.getElementById("fileList");
    const fileListSummary = document.getElementById("fileListSummary");
    if (!fileList) return;

    const filesData = await loadSavedFiles();
    renderPaginatedSavedFiles(fileList, fileListSummary, filesData.files || []);
}

function setupSettings(session) {
    if (!pagePath.includes("/settings")) return;

    const settings = getSettings();
    const message = document.getElementById("settingsMessage");
    const exportForm = document.getElementById("exportSettingsForm");
    const notificationForm = document.getElementById("notificationSettingsForm");
    const appearanceForm = document.getElementById("appearanceSettingsForm");
    const securityForm = document.getElementById("securitySettingsForm");
    const restoreInput = document.getElementById("restoreDataInput");
    const deleteConfirm = document.getElementById("deleteLeadsConfirm");
    const deleteButton = document.getElementById("deleteAllLeadsButton");
    const setMessage = text => {
        if (message) message.textContent = "";
        showToast(text, /error|failed|could not|enter|type/i.test(text) ? "error" : "success");
    };

    if (exportForm) {
        exportForm.elements.defaultFormat.value = settings.export.defaultFormat;
        exportForm.querySelectorAll('input[name="fields"]').forEach(input => {
            input.checked = settings.export.fields.includes(input.value);
        });
        exportForm.addEventListener("submit", event => {
            event.preventDefault();
            const form = new FormData(exportForm);
            const next = getSettings();
            next.export.defaultFormat = String(form.get("defaultFormat") || "xlsx");
            next.export.fields = form.getAll("fields").map(String);
            saveSettings(next);
            refreshExportLinks();
            setMessage("Export settings saved.");
        });
    }

    if (notificationForm) {
        notificationForm.elements.scrapeComplete.checked = settings.notifications.scrapeComplete;
        notificationForm.elements.errorAlert.checked = settings.notifications.errorAlert;
        notificationForm.addEventListener("submit", event => {
            event.preventDefault();
            const next = getSettings();
            next.notifications.scrapeComplete = notificationForm.elements.scrapeComplete.checked;
            next.notifications.errorAlert = notificationForm.elements.errorAlert.checked;
            saveSettings(next);
            if (next.notifications.scrapeComplete && "Notification" in window && Notification.permission === "default") {
                Notification.requestPermission();
            }
            setMessage("Notification settings saved.");
        });
    }

    if (appearanceForm) {
        appearanceForm.elements.theme.value = settings.appearance.theme;
        appearanceForm.addEventListener("submit", event => {
            event.preventDefault();
            const next = getSettings();
            next.appearance.theme = String(new FormData(appearanceForm).get("theme") || "light");
            saveSettings(next);
            applyAppearance();
            setMessage("Appearance saved.");
        });
    }

    restoreInput?.addEventListener("change", async () => {
        const file = restoreInput.files && restoreInput.files[0];
        if (!file) return;
        try {
            const database = JSON.parse(await file.text());
            const response = await fetch("/api/database-restore", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify(database)
            });
            const data = await response.json();
            if (!response.ok) throw new Error(data.error || "Restore failed.");
            setMessage("Data restored. Leads: " + Number(data.summary?.leadCount || 0));
        } catch (error) {
            setMessage(error.message);
        } finally {
            restoreInput.value = "";
        }
    });

    deleteButton?.addEventListener("click", async () => {
        if ((deleteConfirm?.value || "") !== "DELETE") {
            setMessage("Type DELETE before deleting all leads.");
            return;
        }
        const response = await fetch("/api/database-leads", { method: "DELETE" });
        const data = await response.json();
        if (!response.ok) {
            setMessage(data.error || "Could not delete leads.");
            return;
        }
        deleteConfirm.value = "";
        setMessage("All leads deleted.");
    });

    securityForm?.addEventListener("submit", event => {
        event.preventDefault();
        const password = String(new FormData(securityForm).get("password") || "").trim();
        if (!password) {
            setMessage("Enter a new password first.");
            return;
        }
        const account = getAccount() || session || DEFAULT_SESSION;
        writeJson(ACCOUNT_KEY, { ...account, passwordUpdatedAt: new Date().toISOString() });
        securityForm.reset();
        setMessage("Password changed.");
    });

    document.querySelector("[data-logout-all]")?.addEventListener("click", () => {
        localStorage.removeItem(SESSION_KEY);
        window.location.href = "/";
    });
}

function setupProfile(session) {
    if (!pagePath.includes("/profile") || !session) return;

    const profileInitials = document.getElementById("profileInitials");
    const profileName = document.getElementById("profileName");
    const profileEmail = document.getElementById("profileEmail");
    const profileSearchCount = document.getElementById("profileSearchCount");
    const profileForm = document.getElementById("profileForm");
    const profileMessage = document.getElementById("profileMessage");

    profileInitials.textContent = initials(session.name, session.email);
    profileName.textContent = session.name || "Lead Scraper User";
    profileEmail.textContent = session.email || "";
    profileSearchCount.textContent = getHistory().length;

    ["name", "email", "company", "role", "phone"].forEach(field => {
        if (profileForm.elements[field]) profileForm.elements[field].value = session[field] || "";
    });

    profileForm.addEventListener("submit", event => {
        event.preventDefault();
        const form = new FormData(profileForm);
        const updated = {
            ...session,
            name: String(form.get("name") || "").trim(),
            email: String(form.get("email") || "").trim(),
            company: String(form.get("company") || "").trim(),
            role: String(form.get("role") || "").trim(),
            phone: String(form.get("phone") || "").trim()
        };

        writeJson(ACCOUNT_KEY, updated);
        setSession(updated);
        hydrateUser(updated);
        profileInitials.textContent = initials(updated.name, updated.email);
        profileName.textContent = updated.name;
        profileEmail.textContent = updated.email;
        profileMessage.textContent = "Profile saved.";
    });
}

if (!redirectingToLocalServer) {
    applyAppearance();
    setupAuthPage();
    const session = requireSession();
    hydrateUser(session);
    setupLogout();
    setupLeadsPage();
    setupSavedLeadsPage();
    setupProfile(session);
    setupSettings(session);
    refreshExportLinks();
}
