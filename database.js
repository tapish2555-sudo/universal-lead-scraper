const fs = require("fs");
const path = require("path");
const XLSX = require("xlsx");

const DATA_DIR = path.join(__dirname, "data");
const DB_PATH = path.join(DATA_DIR, "leads-db.json");
const LEAD_DETAIL_DIR = path.join(__dirname, "lead detail");
const LEAD_COLUMNS = ["Name", "Phone", "Email", "Address", "City", "Website", "Rating", "ReviewCount", "PinCode", "Category", "OpeningHours", "Status", "PriceRange", "PlusCode", "GoogleMapsUrl", "BusinessDetails"];
const EXPORT_COLUMNS = ["Name", "Phone", "Email", "Address", "City", "Website", "Rating", "Reviews", "PinCode", "Category", "OpeningHours", "Status", "PriceRange", "PlusCode", "GoogleMapsUrl", "BusinessDetails"];
const REMOVED_LEAD_COLUMNS = new Set([]);
const INTERNAL_COLUMNS = new Set(["id"]);
const EXPORT_COLUMN_ALIASES = {
    Reviews: ["ReviewCount", "Reviews"],
    Email: ["Email", "E-mail", "E mail"],
    City: ["City"],
    PinCode: ["PinCode", "Pincode", "Postcode", "PostalCode"],
    Name: ["Name"],
    Phone: ["Phone"],
    Address: ["Address"],
    Website: ["Website"],
    Rating: ["Rating"]
};
const IMPORT_CACHE_MS = 2000;

let databaseCache = null;
let databaseCacheSignature = "";
let importCache = null;
let importCacheCheckedAt = 0;

function getFileSignature(filePath) {
    try {
        const stats = fs.statSync(filePath);
        return `${stats.size}:${stats.mtimeMs}`;
    } catch {
        return "";
    }
}

function ensureDataDir() {
    if (!fs.existsSync(DATA_DIR)) {
        fs.mkdirSync(DATA_DIR, { recursive: true });
    }
}

function ensureLeadDetailDir() {
    if (!fs.existsSync(LEAD_DETAIL_DIR)) {
        fs.mkdirSync(LEAD_DETAIL_DIR, { recursive: true });
    }
}

function createEmptyDatabase() {
    const now = new Date().toISOString();
    return {
        version: 1,
        createdAt: now,
        updatedAt: now,
        leads: [],
        searches: [],
        importedFiles: {}
    };
}

function readDatabase() {
    ensureDataDir();

    if (!fs.existsSync(DB_PATH)) {
        const database = createEmptyDatabase();
        writeDatabase(database);
        return database;
    }

    try {
        const signature = getFileSignature(DB_PATH);
        if (databaseCache && databaseCacheSignature === signature) {
            return databaseCache;
        }

        const database = JSON.parse(fs.readFileSync(DB_PATH, "utf8"));
        databaseCache = {
            ...createEmptyDatabase(),
            ...database,
            leads: Array.isArray(database.leads) ? database.leads.map(stripRemovedLeadColumns) : [],
            searches: Array.isArray(database.searches) ? database.searches : [],
            importedFiles: database.importedFiles && typeof database.importedFiles === "object" ? database.importedFiles : {}
        };
        databaseCacheSignature = signature;
        return databaseCache;
    } catch {
        const database = createEmptyDatabase();
        writeDatabase(database);
        return database;
    }
}

function writeDatabase(database) {
    ensureDataDir();
    const nextDatabase = {
        ...database,
        leads: Array.isArray(database.leads) ? database.leads.map(stripRemovedLeadColumns) : [],
        updatedAt: new Date().toISOString()
    };
    const tempPath = `${DB_PATH}.tmp`;
    fs.writeFileSync(tempPath, JSON.stringify(nextDatabase, null, 2));
    fs.renameSync(tempPath, DB_PATH);
    databaseCache = nextDatabase;
    databaseCacheSignature = getFileSignature(DB_PATH);
    importCache = nextDatabase;
    importCacheCheckedAt = Date.now();
}

function normalizeLeadValue(value) {
    if (value === null || value === undefined) return "";

    return String(value)
        .replace(/[\uE000-\uF8FF]/g, "")
        .replace(/^(?:\u00ee[\u0080-\u00bf]{2}|î[\u0080-\u00bf]{2})\s*/u, "")
        .replace(/^î\S{0,2}\s*/u, "")
        .replace(/^(?:address|phone|website|plus code|open|closed|hours):\s*/i, "")
        .replace(/\r?\n+/g, " ")
        .replace(/\s+/g, " ")
        .trim();
}

function normalizeLeadObject(lead) {
    return Object.fromEntries(
        Object.entries(lead || {})
            .filter(([key]) => key && !INTERNAL_COLUMNS.has(key) && !REMOVED_LEAD_COLUMNS.has(key))
            .map(([key, value]) => [key, normalizeLeadValue(value)])
    );
}

function stripRemovedLeadColumns(lead) {
    return Object.fromEntries(
        Object.entries(lead || {}).filter(([key]) => !REMOVED_LEAD_COLUMNS.has(key))
    );
}

function normalizeLeadForDatabase(lead, context = {}) {
    return {
        ...normalizeLeadObject(lead),
        Business: normalizeLeadValue(context.business || lead.Business),
        City: normalizeLeadValue(context.city || lead.City),
        Name: normalizeLeadValue(lead.Name),
        Address: normalizeLeadValue(lead.Address),
        PinCode: normalizeLeadValue(lead.PinCode || lead.Pincode || lead.Postcode || lead.PostalCode),
        Phone: normalizeLeadValue(lead.Phone),
        Email: normalizeLeadValue(lead.Email || lead["E-mail"] || lead["E mail"]),
        Website: normalizeLeadValue(lead.Website),
        Rating: normalizeLeadValue(lead.Rating),
        ReviewCount: normalizeLeadValue(lead.ReviewCount || lead.Reviews),
        SavedAt: normalizeLeadValue(lead.SavedAt),
        UpdatedAt: normalizeLeadValue(lead.UpdatedAt)
    };
}

function getLeadDbKey(lead) {
    return [
        lead.Name,
        lead.Address,
        lead.Phone,
        lead.Website
    ].map(value => normalizeLeadValue(value).toLowerCase()).join("|");
}

function createLeadId() {
    return `lead_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
}

function inferLeadContextFromFileName(fileName) {
    let baseName = fileName.replace(/\.autosave\.csv$/i, "").replace(/\.(xlsx|csv)$/i, "");
    const lastUnderscore = baseName.lastIndexOf("_");

    if (lastUnderscore === -1) {
        return { business: "", city: "" };
    }

    return {
        business: baseName.slice(0, lastUnderscore).trim(),
        city: baseName.slice(lastUnderscore + 1).trim()
    };
}

function readExistingLeads(filePath) {
    if (!fs.existsSync(filePath)) return [];

    try {
        const workbook = XLSX.readFile(filePath);
        const sheetName = workbook.SheetNames[0];
        if (!sheetName) return [];

        return XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: "" });
    } catch {
        return [];
    }
}

function listImportableLeadFiles() {
    ensureLeadDetailDir();

    return fs.readdirSync(LEAD_DETAIL_DIR)
        .filter(fileName => {
            const lowerName = fileName.toLowerCase();
            return lowerName.endsWith(".xlsx") || lowerName.endsWith(".autosave.csv");
        })
        .filter(fileName => !fileName.startsWith("~$"));
}

function upsertLeadsInDatabase(database, leads, context = {}) {
    const leadIndex = new Map(database.leads.map((lead, index) => [getLeadDbKey(lead), index]));
    const allowDuplicates = context.allowDuplicates === true;
    const now = new Date().toISOString();
    const leadIds = [];
    let changed = false;

    for (const rawLead of leads) {
        const lead = normalizeLeadForDatabase(rawLead, context);
        const key = getLeadDbKey(lead);
        if (!lead.Name || !key.replace(/\|/g, "")) continue;

        if (!allowDuplicates && leadIndex.has(key)) {
            const index = leadIndex.get(key);
            const existing = database.leads[index];
            database.leads[index] = {
                ...existing,
                ...Object.fromEntries(Object.entries(lead).filter(([, value]) => value)),
                UpdatedAt: now
            };
            leadIds.push(existing.id);
            changed = true;
            continue;
        }

        const savedLead = {
            id: createLeadId(),
            ...lead,
            SavedAt: lead.SavedAt || now,
            UpdatedAt: now
        };
        database.leads.push(savedLead);
        if (!allowDuplicates) {
            leadIndex.set(key, database.leads.length - 1);
        }
        leadIds.push(savedLead.id);
        changed = true;
    }

    return { changed, leadIds };
}

function saveLeadToDatabase(lead, context = {}) {
    const database = readDatabase();
    const result = upsertLeadsInDatabase(database, [lead], context);

    if (result.changed) {
        writeDatabase(database);
    }

    return result.leadIds[0] || "";
}

function recordSearchInDatabase(search) {
    const database = readDatabase();
    database.searches.unshift({
        id: `search_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`,
        ...search,
        createdAt: new Date().toISOString()
    });
    database.searches = database.searches.slice(0, 200);
    writeDatabase(database);
}

function importLeadFilesIntoDatabase() {
    const now = Date.now();
    if (importCache && now - importCacheCheckedAt < IMPORT_CACHE_MS) {
        return importCache;
    }

    const database = readDatabase();
    let changed = false;
    let importStateChanged = false;

    for (const fileName of listImportableLeadFiles()) {
        const filePath = path.join(LEAD_DETAIL_DIR, fileName);
        const stats = fs.statSync(filePath);
        const importKey = `${stats.size}:${stats.mtimeMs}`;

        if (database.importedFiles[fileName] === importKey) continue;

        const leads = readExistingLeads(filePath);
        const context = {
            ...inferLeadContextFromFileName(fileName),
            sourceFile: fileName
        };
        const result = upsertLeadsInDatabase(database, leads, context);

        database.importedFiles[fileName] = importKey;
        importStateChanged = true;
        changed = result.changed || changed;
    }

    if (changed || importStateChanged) {
        writeDatabase(database);
    }

    importCache = database;
    importCacheCheckedAt = now;
    return database;
}

function getDatabaseSummary() {
    const database = importLeadFilesIntoDatabase();
    const cities = new Set(database.leads.map(lead => String(lead.City || "").toLowerCase()).filter(Boolean));
    const businesses = new Set(database.leads.map(lead => String(lead.Business || "").toLowerCase()).filter(Boolean));

    return {
        path: DB_PATH,
        leadCount: database.leads.length,
        searchCount: database.searches.length,
        cityCount: cities.size,
        businessCount: businesses.size,
        updatedAt: database.updatedAt
    };
}

function getDatabaseSearches(limit = 50) {
    const database = readDatabase();
    const maxItems = Math.max(1, Math.min(200, Number(limit) || 50));
    return database.searches.slice(0, maxItems);
}

function getDatabaseLeads(filters = {}) {
    const database = importLeadFilesIntoDatabase();
    const business = String(filters.business || "").trim().toLowerCase();
    const city = String(filters.city || "").trim().toLowerCase();

    return database.leads
        .filter(lead => !business || String(lead.Business || "").toLowerCase() === business)
        .filter(lead => !city || String(lead.City || "").toLowerCase() === city)
        .sort((a, b) => String(a.Name || "").localeCompare(String(b.Name || "")));
}

function getExportColumns(leads = []) {
    const columns = [...EXPORT_COLUMNS];
    const knownColumns = new Set(columns);
    const aliasColumns = new Set(Object.values(EXPORT_COLUMN_ALIASES).flat());

    for (const lead of leads) {
        for (const column of Object.keys(lead || {})) {
            if (INTERNAL_COLUMNS.has(column) || REMOVED_LEAD_COLUMNS.has(column) || knownColumns.has(column) || aliasColumns.has(column)) continue;
            knownColumns.add(column);
            columns.push(column);
        }
    }

    return columns;
}

function getLeadExportValue(lead, column) {
    const aliases = EXPORT_COLUMN_ALIASES[column] || [column];
    for (const alias of aliases) {
        const value = normalizeLeadValue(lead[alias]);
        if (value) return value;
    }
    return "";
}

function toExportRow(lead, columns = getExportColumns([lead])) {
    const row = {};
    for (const column of columns) {
        row[column] = getLeadExportValue(lead, column);
    }
    return row;
}

module.exports = {
    DB_PATH,
    LEAD_DETAIL_DIR,
    LEAD_COLUMNS,
    EXPORT_COLUMNS,
    ensureLeadDetailDir,
    getDatabaseLeads,
    getDatabaseSearches,
    getDatabaseSummary,
    getExportColumns,
    normalizeLeadValue,
    readDatabase,
    readExistingLeads,
    recordSearchInDatabase,
    saveLeadToDatabase,
    toExportRow,
    upsertLeadsInDatabase,
    writeDatabase
};
