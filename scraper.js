const http = require("http");
const https = require("https");
const fs = require("fs");
const path = require("path");
const puppeteer = require("puppeteer");
const XLSX = require("xlsx");
const {
    LEAD_DETAIL_DIR,
    LEAD_COLUMNS,
    ensureLeadDetailDir,
    getDatabaseLeads,
    getDatabaseSearches,
    getDatabaseSummary,
    getExportColumns,
    readDatabase,
    readExistingLeads,
    recordSearchInDatabase,
    toExportRow,
    upsertLeadsInDatabase,
    writeDatabase
} = require("./database");

function loadLocalEnvFile() {
    const envPath = path.join(__dirname, ".env");
    if (!fs.existsSync(envPath)) return;

    const lines = fs.readFileSync(envPath, "utf8").split(/\r?\n/);
    for (const line of lines) {
        const trimmed = line.trim();
        if (!trimmed || trimmed.startsWith("#")) continue;

        const separatorIndex = trimmed.indexOf("=");
        if (separatorIndex <= 0) continue;

        const key = trimmed.slice(0, separatorIndex).trim();
        let value = trimmed.slice(separatorIndex + 1).trim();
        if (!key || process.env[key] !== undefined) continue;

        if ((value.startsWith('"') && value.endsWith('"')) || (value.startsWith("'") && value.endsWith("'"))) {
            value = value.slice(1, -1);
        }

        process.env[key] = value;
    }
}

loadLocalEnvFile();

const PORT = Number(process.env.PORT) || 3000;
const PORT_RETRY_COUNT = Math.max(1, Math.floor(Number(process.env.PORT_RETRY_COUNT) || 20));
const SERVER_BACKLOG = Number(process.env.SERVER_BACKLOG) || 16384;
const SERVER_MAX_CONNECTIONS = Number(process.env.SERVER_MAX_CONNECTIONS) || 100000;
const LOAD_TEST_CACHE_MS = Number(process.env.LOAD_TEST_CACHE_MS) || 30 * 1000;
const PUBLIC_DIR = path.join(__dirname, "public");
const delay = ms => new Promise(res => setTimeout(res, ms));
let activeScrapeState = null;
const loadTestResponseCache = new Map();
const scrapeJobs = new Map();
const SCRAPE_JOB_TTL_MS = Number(process.env.SCRAPE_JOB_TTL_MS) || 24 * 60 * 60 * 1000;
const mimeTypes = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".csv": "text/csv; charset=utf-8",
    ".pdf": "application/pdf",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
};

const exportContentTypes = {
    csv: "text/csv; charset=utf-8",
    xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    pdf: "application/pdf",
    docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
};

const SCRAPE_MODE_DEFAULTS = {
    quick: {
        maxSearchTargets: 12,
        maxScrollRounds: 10,
        scrollStableRounds: 3,
        maxLinks: 120
    },
    deep: {
        maxSearchTargets: 5000,
        maxScrollRounds: 18,
        scrollStableRounds: 6,
        maxLinks: 5000
    },
    max: {
        maxSearchTargets: 0,
        maxAreaCoverageCount: 0,
        maxScrollRounds: 32,
        scrollStableRounds: 6,
        maxLinks: 0
    }
};

const SAVE_BATCH_SIZE = Number(process.env.SCRAPE_SAVE_BATCH_SIZE) || 10;
const SAVE_BATCH_MS = Number(process.env.SCRAPE_SAVE_BATCH_MS) || 15000;
const POSTAL_PINCODE_API_URL = process.env.POSTAL_PINCODE_API_URL || "https://api.postalpincode.in/postoffice";
const POSTAL_PINCODE_LOOKUP_API_URL = process.env.POSTAL_PINCODE_LOOKUP_API_URL || "https://api.postalpincode.in/pincode";
const PINCODE_CACHE_TTL_MS = Number(process.env.PINCODE_CACHE_TTL_MS) || 30 * 24 * 60 * 60 * 1000;
const GOOGLE_MAPS_COVERAGE_DEFAULTS = {
    quick: { radiusKm: 0, stepKm: 5, zoom: 14 },
    deep: { radiusKm: 35, stepKm: 5, zoom: 14 },
    max: { radiusKm: 150, stepKm: 1, zoom: 15 }
};

const HIGH_YIELD_AREAS = [
    "market",
    "city center",
    "commercial area",
    "main road",
    "business district",
    "shopping complex",
    "industrial area",
    "near transit station"
];

const CITY_AREA_GROUPS = {
    udaipur: [
        "City Palace",
        "Lake Pichola",
        "Fateh Sagar Lake",
        "Hathipole",
        "Surajpole",
        "Bapu Bazaar",
        "Chetak Circle",
        "Ashok Nagar",
        "Saheliyon Ki Bari",
        "Sukhadia Circle",
        "Shobhagpura",
        "Bhuwana",
        "Hiran Magri",
        "Sector 3 Hiran Magri",
        "Sector 4 Hiran Magri",
        "Sector 5 Hiran Magri",
        "Sector 11 Hiran Magri",
        "Pratap Nagar",
        "Madhuban",
        "Panchwati",
        "University Road",
        "Goverdhan Vilas",
        "Savina",
        "Tekri",
        "Fatehpura",
        "Ambamata",
        "Malla Talai",
        "Rani Road",
        "Bedla",
        "Badi"
    ],
    varanasi: [
        "Assi Ghat",
        "Lanka",
        "Bhelupur",
        "Godowlia",
        "Dashashwamedh",
        "Chowk",
        "Maidagin",
        "Lahurabir",
        "Sigra",
        "Chetganj",
        "Mahmoorganj",
        "Shivpur",
        "Sarnath",
        "Pandeypur",
        "Orderly Bazaar",
        "Nadesar",
        "Cantonment",
        "Manduadih",
        "Rohania",
        "Ramnagar"
    ]
};

const CITY_CENTER_FALLBACKS = {
    udaipur: { lat: 24.5854, lng: 73.7125, zoom: 12 },
    jaipur: { lat: 26.9124, lng: 75.7873, zoom: 12 },
    varanasi: { lat: 25.3176, lng: 82.9739, zoom: 12 },
    noida: { lat: 28.5355, lng: 77.3910, zoom: 12 },
    delhi: { lat: 28.6139, lng: 77.2090, zoom: 11 },
    mumbai: { lat: 19.0760, lng: 72.8777, zoom: 11 },
    lucknow: { lat: 26.8467, lng: 80.9462, zoom: 12 },
    kanpur: { lat: 26.4499, lng: 80.3319, zoom: 12 }
};

const STATE_PINCODE_DISTRICT_SEARCHES = {
    rajasthan: [
        "Ajmer",
        "Alwar",
        "Anupgarh",
        "Balotra",
        "Banswara",
        "Baran",
        "Barmer",
        "Beawar",
        "Bharatpur",
        "Bhilwara",
        "Bikaner",
        "Bundi",
        "Chittorgarh",
        "Churu",
        "Dausa",
        "Deeg",
        "Didwana Kuchaman",
        "Dholpur",
        "Dudu",
        "Dungarpur",
        "Ganganagar",
        "Gangapur City",
        "Hanumangarh",
        "Jaipur",
        "Jaipur Rural",
        "Jaisalmer",
        "Jalore",
        "Jhalawar",
        "Jhunjhunu",
        "Jodhpur",
        "Jodhpur Rural",
        "Karauli",
        "Kekri",
        "Khairthal Tijara",
        "Kota",
        "Kotputli Behror",
        "Nagaur",
        "Neem Ka Thana",
        "Pali",
        "Phalodi",
        "Pratapgarh",
        "Rajsamand",
        "Salumbar",
        "Sanchore",
        "Sawai Madhopur",
        "Shahpura",
        "Sikar",
        "Sirohi",
        "Tonk",
        "Udaipur"
    ]
};

const STATE_PINCODE_RANGE_SCANS = {
    rajasthan: { start: 300000, end: 345999, minExpected: 1000 }
};

const BUSINESS_ALIAS_GROUPS = [
    {
        match: ["cafe", "cafes", "café", "cafés", "coffee shop", "coffee shops"],
        aliases: [
            "cafe",
            "cafes",
            "café",
            "cafés",
            "coffee shop",
            "coffee shops",
            "espresso bar",
            "tea house"
        ]
    },
    {
        match: ["restaurant", "restaurants", "resturant", "resturants", "restuarant"],
        aliases: [
            "restaurant",
            "restaurants",
            "family restaurant",
            "veg restaurant",
            "non veg restaurant",
            "north indian restaurant",
            "south indian restaurant",
            "chinese restaurant",
            "fast food restaurant",
            "biryani restaurant",
            "dhaba",
            "cafe",
            "food court",
            "takeaway restaurant"
        ]
    },
    {
        match: ["saloon", "saloons", "salon", "salons"],
        aliases: ["salon", "salons", "hair salon", "beauty salon", "unisex salon", "saloon"]
    },
    {
        match: ["gym", "gyms", "fitness"],
        aliases: [
            "gym",
            "gyms",
            "fitness center",
            "fitness centre",
            "health club",
            "crossfit gym",
            "fitness club",
            "personal training gym",
            "weight loss center",
            "bodybuilding gym",
            "ladies gym",
            "yoga studio",
            "pilates studio",
            "zumba class",
            "martial arts gym"
        ]
    },
    {
        match: ["hospital", "hospitals"],
        aliases: ["hospital", "hospitals", "clinic", "medical center", "nursing home"]
    },
    {
        match: ["hotel", "hotels"],
        aliases: ["hotel", "hotels", "lodging", "resort", "guest house"]
    },
    {
        match: ["mall", "malls"],
        aliases: ["mall", "shopping mall", "shopping center", "shopping centre"]
    },
    {
        match: ["jewellery", "jewelry", "jwellery", "jewellery shop", "jewelry shop", "jwellery shop", "jewellery store", "jewelry store"],
        aliases: [
            "jewellery shop",
            "jewelry shop",
            "jwellery shop",
            "jewellery store",
            "jewelry store",
            "jewellery showroom",
            "jewelry showroom",
            "jeweller",
            "jewellers",
            "jewelers",
            "gold jewellery",
            "gold jewelry",
            "silver jewellery",
            "silver jewelry",
            "diamond jewellery",
            "diamond jewelry",
            "ornament shop",
            "bridal jewellery",
            "fashion jewellery",
            "jewellery franchise",
            "jewelry franchise"
        ]
    },
    {
        match: ["medical store", "pharmacy", "chemist"],
        aliases: ["medical store", "pharmacy", "chemist", "medicine shop"]
    }
];

function parsePositiveNumber(value, fallback) {
    const number = Number(value);
    if (!Number.isFinite(number) || number <= 0) return fallback;
    return number;
}

function parseNonNegativeNumber(value, fallback) {
    const number = Number(value);
    if (!Number.isFinite(number) || number < 0) return fallback;
    return number;
}

function hasOptionValue(value) {
    return value !== undefined && value !== null && String(value).trim() !== "";
}

function firstConfiguredValue(...values) {
    return values.find(hasOptionValue);
}

function parseBooleanOption(value, fallback) {
    if (!hasOptionValue(value)) return fallback;
    return ["true", "1", "yes"].includes(String(value).trim().toLowerCase());
}

function isPlaceholderApiKey(value) {
    const normalized = String(value || "").trim().toLowerCase();
    return !normalized || normalized.includes("your_") || normalized.includes("actual") || normalized.includes("here");
}

function normalizeIdentity(value) {
    return String(value || "")
        .toLowerCase()
        .normalize("NFKD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/&/g, " and ")
        .replace(/[^a-z0-9]+/g, " ")
        .replace(/\s+/g, " ")
        .trim();
}

function normalizeCategoryValue(value) {
    return normalizeIdentity(value)
        .replace(/\b(?:business|store|shop|service|services)\b/g, " ")
        .replace(/\s+/g, " ")
        .trim();
}

function categoryVariants(value) {
    const normalized = normalizeCategoryValue(value);
    if (!normalized) return new Set();

    const variants = new Set([normalized]);
    if (normalized.endsWith("ies") && normalized.length > 3) {
        variants.add(`${normalized.slice(0, -3)}y`);
    }
    if (normalized.endsWith("es") && normalized.length > 2) {
        variants.add(normalized.slice(0, -2));
    }
    if (normalized.endsWith("s") && normalized.length > 1) {
        variants.add(normalized.slice(0, -1));
    } else {
        variants.add(`${normalized}s`);
    }

    return variants;
}

function categoryMatchesRequestedCategory(actualCategory, requestedCategory) {
    const actualVariants = categoryVariants(actualCategory);
    const requestedVariants = categoryVariants(requestedCategory);
    if (!actualVariants.size || !requestedVariants.size) return false;

    for (const group of BUSINESS_ALIAS_GROUPS) {
        const groupVariants = new Set(group.aliases.flatMap(alias => [...categoryVariants(alias)]));
        const requestedMatchesGroup = [...requestedVariants].some(variant => groupVariants.has(variant));
        if (!requestedMatchesGroup) continue;

        if ([...actualVariants].some(variant => groupVariants.has(variant))) return true;
    }

    for (const variant of actualVariants) {
        if (requestedVariants.has(variant)) return true;
    }

    return false;
}

function uniqueValues(values) {
    const results = [];
    const seen = new Set();

    for (const value of values) {
        const text = String(value || "").replace(/\s+/g, " ").trim();
        const key = normalizeIdentity(text);
        if (!text || !key || seen.has(key)) continue;

        seen.add(key);
        results.push(text);
    }

    return results;
}

function resolveScrapeOptions(rawOptions = {}) {
    const requestedMode = String(rawOptions.mode || process.env.SCRAPE_MODE || "max").trim().toLowerCase();
    const mode = SCRAPE_MODE_DEFAULTS[requestedMode] ? requestedMode : "deep";
    const defaults = SCRAPE_MODE_DEFAULTS[mode];
    const completePinCodeCoverage = parseBooleanOption(rawOptions.completePinCodeCoverage ?? process.env.SCRAPE_COMPLETE_PINCODE_COVERAGE, true);
    const headlessValue = rawOptions.headless ?? process.env.SCRAPE_HEADLESS ?? "true";
    const strictCityValue = rawOptions.strictCityFilter ?? process.env.SCRAPE_STRICT_CITY_FILTER ?? "false";
    const configuredAreaCoverageCount = firstConfiguredValue(rawOptions.areaCoverageCount, process.env.SCRAPE_AREA_COVERAGE_COUNT);
    const areaCoverageCount = Math.floor(parseNonNegativeNumber(configuredAreaCoverageCount, defaults.maxAreaCoverageCount ?? 25));
    const configuredMaxSearchTargets = firstConfiguredValue(rawOptions.maxSearchTargets, rawOptions.maxQueries, process.env.SCRAPE_MAX_SEARCH_TARGETS);
    const maxSearchTargets = Math.floor(parseNonNegativeNumber(
        configuredMaxSearchTargets,
        configuredAreaCoverageCount !== undefined ? areaCoverageCount : defaults.maxSearchTargets
    ));
    const usePinCodeCoverage = parseBooleanOption(rawOptions.usePinCodeCoverage ?? process.env.SCRAPE_USE_PINCODE_COVERAGE, true);

    return {
        mode,
        completePinCodeCoverage,
        maxSearchTargets: completePinCodeCoverage ? 0 : maxSearchTargets,
        maxScrollRounds: completePinCodeCoverage
            ? Math.floor(parsePositiveNumber(firstConfiguredValue(rawOptions.maxScrollRounds, process.env.SCRAPE_MAX_SCROLL_ROUNDS), 250))
            : Math.floor(parsePositiveNumber(firstConfiguredValue(rawOptions.maxScrollRounds, process.env.SCRAPE_MAX_SCROLL_ROUNDS), defaults.maxScrollRounds)),
        scrollStableRounds: completePinCodeCoverage
            ? Math.floor(parsePositiveNumber(firstConfiguredValue(rawOptions.scrollStableRounds, process.env.SCRAPE_SCROLL_STABLE_ROUNDS), 12))
            : Math.floor(parsePositiveNumber(firstConfiguredValue(rawOptions.scrollStableRounds, process.env.SCRAPE_SCROLL_STABLE_ROUNDS), defaults.scrollStableRounds)),
        maxLinks: completePinCodeCoverage ? 0 : Math.floor(parseNonNegativeNumber(rawOptions.maxLinks || process.env.SCRAPE_MAX_LINKS, defaults.maxLinks)),
        searchDelayMs: Math.floor(parseNonNegativeNumber(firstConfiguredValue(rawOptions.searchDelayMs, process.env.SCRAPE_SEARCH_DELAY_MS), mode === "max" ? 150 : 450)),
        detailDelayMs: Math.floor(parseNonNegativeNumber(firstConfiguredValue(rawOptions.detailDelayMs, process.env.SCRAPE_DETAIL_DELAY_MS), mode === "max" ? 0 : 300)),
        failedSearchDelayMs: Math.floor(parseNonNegativeNumber(firstConfiguredValue(rawOptions.failedSearchDelayMs, process.env.SCRAPE_FAILED_SEARCH_DELAY_MS), mode === "max" ? 1500 : 800)),
        feedTimeoutMs: Math.floor(parsePositiveNumber(firstConfiguredValue(rawOptions.feedTimeoutMs, process.env.SCRAPE_FEED_TIMEOUT_MS), mode === "max" ? 15000 : 45000)),
        navigationTimeoutMs: Math.floor(parsePositiveNumber(firstConfiguredValue(rawOptions.navigationTimeoutMs, process.env.SCRAPE_NAVIGATION_TIMEOUT_MS), mode === "max" ? 30000 : 60000)),
        browserLaunchTimeoutMs: Math.floor(parsePositiveNumber(rawOptions.browserLaunchTimeoutMs || process.env.SCRAPE_BROWSER_LAUNCH_TIMEOUT_MS, 120000)),
        headless: ["true", "1", "yes"].includes(String(headlessValue).trim().toLowerCase()),
        strictCityFilter: ["true", "1", "yes"].includes(String(strictCityValue).trim().toLowerCase()),
        searchConcurrency: Math.floor(parsePositiveNumber(rawOptions.searchConcurrency || process.env.SCRAPE_SEARCH_CONCURRENCY, mode === "max" ? 6 : 3)),
        detailConcurrency: Math.floor(parsePositiveNumber(rawOptions.detailConcurrency || process.env.SCRAPE_DETAIL_CONCURRENCY, mode === "max" ? 16 : 6)),
        detailOpenAttemptsPerTry: Math.floor(parsePositiveNumber(rawOptions.detailOpenAttemptsPerTry || process.env.SCRAPE_DETAIL_OPEN_ATTEMPTS_PER_TRY, mode === "max" ? 1 : 3)),
        detailNavigationTimeoutMs: Math.floor(parsePositiveNumber(rawOptions.detailNavigationTimeoutMs || process.env.SCRAPE_DETAIL_NAVIGATION_TIMEOUT_MS, mode === "max" ? 7000 : 25000)),
        failedLinkRetries: Math.floor(parseNonNegativeNumber(rawOptions.failedLinkRetries || process.env.SCRAPE_FAILED_LINK_RETRIES, mode === "max" ? 0 : 2)),
        failedLinkRetryDelayMs: Math.floor(parseNonNegativeNumber(rawOptions.failedLinkRetryDelayMs || process.env.SCRAPE_FAILED_LINK_RETRY_DELAY_MS, mode === "max" ? 0 : 1200)),
        maxHighYieldAreas: Math.floor(parseNonNegativeNumber(rawOptions.maxHighYieldAreas || process.env.SCRAPE_MAX_HIGH_YIELD_AREAS, 12)),
        cityAreas: rawOptions.cityAreas || process.env.SCRAPE_CITY_AREAS || "",
        pinCodes: rawOptions.pinCodes || process.env.SCRAPE_PINCODES || "",
        pinCodeDistricts: rawOptions.pinCodeDistricts || process.env.SCRAPE_PINCODE_DISTRICTS || "",
        usePinCodeCoverage: completePinCodeCoverage ? true : usePinCodeCoverage,
        pinCodeOnly: completePinCodeCoverage ? true : parseBooleanOption(rawOptions.pinCodeOnly ?? process.env.SCRAPE_PINCODE_ONLY, usePinCodeCoverage),
        maxPinCodes: completePinCodeCoverage ? 0 : Math.floor(parseNonNegativeNumber(rawOptions.maxPinCodes || process.env.SCRAPE_MAX_PINCODES, 0)),
        pinCodeAliasCount: Math.floor(parsePositiveNumber(rawOptions.pinCodeAliasCount || process.env.SCRAPE_PINCODE_ALIAS_COUNT, mode === "max" ? 5 : 2)),
        pinCodeLookupDelayMs: Math.floor(parseNonNegativeNumber(rawOptions.pinCodeLookupDelayMs || process.env.SCRAPE_PINCODE_LOOKUP_DELAY_MS, 250)),
        pinCodeLookupRetries: Math.floor(parsePositiveNumber(rawOptions.pinCodeLookupRetries || process.env.SCRAPE_PINCODE_LOOKUP_RETRIES, 3)),
        pinCodeRangeLookupDelayMs: Math.floor(parseNonNegativeNumber(rawOptions.pinCodeRangeLookupDelayMs || process.env.SCRAPE_PINCODE_RANGE_LOOKUP_DELAY_MS, 0)),
        streamPinCodeRangeScrape: parseBooleanOption(rawOptions.streamPinCodeRangeScrape ?? process.env.SCRAPE_STREAM_PINCODE_RANGE, true),
        requirePinCodeCountBeforeScrape: parseBooleanOption(rawOptions.requirePinCodeCountBeforeScrape ?? process.env.SCRAPE_REQUIRE_PINCODE_COUNT_BEFORE_SCRAPE, false),
        fetchWebsiteEmails: parseBooleanOption(rawOptions.fetchWebsiteEmails ?? process.env.SCRAPE_FETCH_WEBSITE_EMAILS, mode !== "max"),
        websiteEmailTimeoutMs: Math.floor(parsePositiveNumber(rawOptions.websiteEmailTimeoutMs || process.env.SCRAPE_WEBSITE_EMAIL_TIMEOUT_MS, 7000)),
        areaCoverageRadiusKm: parsePositiveNumber(rawOptions.areaCoverageRadiusKm || process.env.SCRAPE_AREA_COVERAGE_RADIUS_KM, 0),
        areaCoverageStepKm: parsePositiveNumber(rawOptions.areaCoverageStepKm || process.env.SCRAPE_AREA_COVERAGE_STEP_KM, 0),
        areaRadiusKm: parsePositiveNumber(rawOptions.areaRadiusKm || process.env.SCRAPE_AREA_RADIUS_KM, mode === "max" ? 2.5 : 3),
        areaCoverageCount,
        areaAliasCount: Math.floor(parsePositiveNumber(rawOptions.areaAliasCount || process.env.SCRAPE_AREA_ALIAS_COUNT, mode === "max" ? 4 : 1)),
        strictCategoryFilter: parseBooleanOption(rawOptions.strictCategoryFilter ?? process.env.SCRAPE_STRICT_CATEGORY_FILTER, false),
        keepDuplicateLeads: parseBooleanOption(
            rawOptions.keepDuplicateLeads,
            ["true", "1", "yes"].includes(String(process.env.SCRAPE_KEEP_DUPLICATE_LEADS || "false").trim().toLowerCase())
        )
    };
}

function getBrowserLaunchOptions(options, overrides = {}) {
    return {
        timeout: options.browserLaunchTimeoutMs,
        protocolTimeout: Math.max(options.browserLaunchTimeoutMs, 180000),
        args: ["--disable-dev-shm-usage", "--disable-extensions"],
        ...overrides
    };
}

function buildMapsSearchUrl(searchText, location = null) {
    const query = encodeURIComponent(searchText.trim());
    if (location && Number.isFinite(location.lat) && Number.isFinite(location.lng)) {
        const lat = location.lat.toFixed(6);
        const lng = location.lng.toFixed(6);
        const zoom = location.zoom || 14;
        return `https://www.google.com/maps/search/${query}/@${lat},${lng},${zoom}z`;
    }

    return `https://www.google.com/maps/search/${query}`;
}

function getBusinessAliases(business) {
    const trimmed = business.trim();
    const aliases = [trimmed];
    const normalized = normalizeIdentity(trimmed);

    for (const group of BUSINESS_ALIAS_GROUPS) {
        if (group.match.some(value => normalizeIdentity(value) === normalized)) {
            aliases.push(...group.aliases);
            break;
        }
    }

    if (trimmed.length > 2) {
        if (/s$/i.test(trimmed)) {
            aliases.push(trimmed.replace(/s$/i, ""));
        } else {
            aliases.push(`${trimmed}s`);
        }
    }

    return uniqueValues(aliases);
}

function limitValues(values, limit) {
    return limit > 0 ? values.slice(0, limit) : values;
}

function parseListOption(value) {
    return String(value || "")
        .split(/[,;\n\r]+/)
        .map(item => item.replace(/\s+/g, " ").trim())
        .filter(Boolean);
}

function normalizePinCode(value) {
    const match = String(value || "").match(/\b\d{6}\b/);
    return match ? match[0] : "";
}

function extractPinCodesFromText(value) {
    return Array.from(new Set(String(value || "").match(/\b\d{6}\b/g) || []));
}

function getLeadPinCode(lead) {
    return normalizePinCode(lead.PinCode || lead.Pincode || lead.Postcode || lead.PostalCode || lead.Address);
}

function countUniquePinCodes(values) {
    return uniqueValues((values || []).map(value => normalizePinCode(value?.pinCode || value)).filter(Boolean)).length;
}

function parsePinCodeOption(value) {
    return uniqueValues(parseListOption(value).map(normalizePinCode).filter(Boolean));
}

function pinCodeAreaFromCode(pinCode, city = "") {
    return {
        key: `manual:${pinCode}`,
        pinCode,
        areaName: `Pincode ${pinCode}`,
        officeName: "",
        district: city,
        state: "",
        location: null
    };
}

function postalPinCodeToArea(postOffice, city) {
    const pinCode = normalizePinCode(postOffice?.Pincode);
    if (!pinCode) return null;

    const officeName = String(postOffice?.Name || "").replace(/\s+/g, " ").trim();
    const district = String(postOffice?.District || "").replace(/\s+/g, " ").trim();
    const state = String(postOffice?.State || "").replace(/\s+/g, " ").trim();
    const branchType = String(postOffice?.BranchType || "").replace(/\s+/g, " ").trim();
    const areaName = uniqueValues([
        officeName,
        district && normalizeIdentity(district) !== normalizeIdentity(city) ? district : "",
        state
    ]).join(" ");

    return {
        key: normalizeIdentity(`${pinCode} ${officeName || areaName}`),
        pinCode,
        areaName: areaName || `Pincode ${pinCode}`,
        officeName,
        branchType,
        district,
        state,
        location: null
    };
}

function getStatePinCodeSearchTerms(city, options = {}) {
    const configuredDistricts = parseListOption(options.pinCodeDistricts || process.env.SCRAPE_PINCODE_DISTRICTS);
    if (configuredDistricts.length) return uniqueValues(configuredDistricts);

    return STATE_PINCODE_DISTRICT_SEARCHES[normalizeIdentity(city)] || [];
}

function getStatePinCodeRangeScan(city) {
    return STATE_PINCODE_RANGE_SCANS[normalizeIdentity(city)] || null;
}

function shouldStreamPinCodeRangeScrape(city, options = {}) {
    if (options.requirePinCodeCountBeforeScrape) return false;
    if (!options.streamPinCodeRangeScrape || !options.pinCodeOnly || !options.usePinCodeCoverage) return false;
    if (parsePinCodeOption(options.pinCodes || process.env.SCRAPE_PINCODES).length) return false;
    return Boolean(getStatePinCodeRangeScan(city));
}

function getPinCodeCachePath(city) {
    return path.join(__dirname, "data", `pincode-cache-${safeFileName(normalizeIdentity(city) || "city")}.json`);
}

function readCachedPinCodeAreas(city) {
    const cachePath = getPinCodeCachePath(city);
    if (!fs.existsSync(cachePath)) return [];

    try {
        const cache = JSON.parse(fs.readFileSync(cachePath, "utf8"));
        const updatedAt = new Date(cache.updatedAt || 0).getTime();
        if (!Array.isArray(cache.areas) || !updatedAt || Date.now() - updatedAt > PINCODE_CACHE_TTL_MS) return [];
        return mergeAreasByPinCode(cache.areas);
    } catch {
        return [];
    }
}

function writeCachedPinCodeAreas(city, areas) {
    try {
        const cachePath = getPinCodeCachePath(city);
        fs.mkdirSync(path.dirname(cachePath), { recursive: true });
        fs.writeFileSync(cachePath, JSON.stringify({
            city,
            updatedAt: new Date().toISOString(),
            count: areas.length,
            areas
        }, null, 2));
    } catch (error) {
        console.warn(`[pincodes] Could not write pincode cache for ${city}: ${error.message}`);
    }
}

function mergeAreasByPinCode(areas) {
    const groups = new Map();

    for (const area of areas) {
        const pinCode = normalizePinCode(area?.pinCode || area);
        if (!pinCode) continue;

        if (!groups.has(pinCode)) {
            groups.set(pinCode, {
                ...area,
                key: `pincode:${pinCode}`,
                pinCode,
                areaName: area.areaName || `Pincode ${pinCode}`
            });
            continue;
        }

        const current = groups.get(pinCode);
        current.areaName = uniqueValues([
            current.areaName,
            area.areaName,
            area.officeName
        ]).filter(name => !/^pincode\s+\d{6}$/i.test(name)).slice(0, 3).join(" ") || `Pincode ${pinCode}`;
    }

    return [...groups.values()].sort((a, b) => a.pinCode.localeCompare(b.pinCode, "en", { numeric: true }));
}

function getKnownCityAreas(city, options = {}) {
    const customAreas = parseListOption(options.cityAreas || process.env.SCRAPE_CITY_AREAS);
    if (customAreas.length) return uniqueValues(customAreas);

    const cityKey = normalizeIdentity(city);
    const areas = CITY_AREA_GROUPS[cityKey] || [];
    return uniqueValues(areas);
}

function getKnownCityCenter(city) {
    return CITY_CENTER_FALLBACKS[normalizeIdentity(city)] || null;
}

function buildSearchQueries(business, city, options = {}) {
    const cityText = city.trim();
    const aliases = getBusinessAliases(business);
    const primaryAliases = aliases.slice(0, 3);
    const areaAliases = aliases.slice(0, 2);
    const maxAliasCount = options.mode === "max" ? 8 : 5;
    const queryAliases = aliases.slice(0, maxAliasCount);
    const highYieldAreas = limitValues(HIGH_YIELD_AREAS, options.maxHighYieldAreas ?? 6);
    const queries = [];

    for (const alias of primaryAliases) {
        queries.push(`${alias} in ${cityText}`);
        queries.push(`${alias} near ${cityText}`);
        queries.push(`${alias} ${cityText}`);
    }

    for (const area of highYieldAreas) {
        for (const alias of areaAliases) {
            queries.push(`${alias} in ${area} ${cityText}`);
            queries.push(`${alias} near ${area} ${cityText}`);
        }
    }

    for (const alias of queryAliases.slice(3)) {
        queries.push(`${alias} in ${cityText}`);
        queries.push(`${alias} near ${cityText}`);
    }

    return uniqueValues(queries);
}

function buildPinCodeSearchTargets(business, city, pinCodeAreas, options = {}) {
    const cityText = city.trim();
    const aliases = getBusinessAliases(business);
    const aliasCount = Math.max(1, Math.floor(parsePositiveNumber(options.pinCodeAliasCount, options.mode === "max" ? 5 : 2)));
    const areaAliases = aliases.slice(0, aliasCount);
    const targets = [];

    pinCodeAreas.forEach((area, index) => {
        const pinCode = normalizePinCode(area.pinCode || area);
        if (!pinCode) return;

        const areaName = area.areaName || area.officeName || `Pincode ${pinCode}`;
        const pinCodeAreaKey = area.key || normalizeIdentity(`${pinCode} ${areaName}`);
        const areaIndex = index + 1;
        const areaTotal = pinCodeAreas.length;
        const location = area.location || null;

        for (const alias of areaAliases) {
            const queries = [
                `${alias} ${pinCode}`,
                `${alias} near ${pinCode}`,
                `${alias} in ${pinCode} ${cityText}`
            ];
            if (areaName && !/^pincode\s+\d{6}$/i.test(areaName)) {
                queries.push(`${alias} in ${areaName} ${pinCode}`);
            }

            for (const query of uniqueValues(queries)) {
                targets.push({
                    mode: "pincode",
                    query,
                    url: buildMapsSearchUrl(query, location),
                    areaName,
                    pinCode,
                    pinCodeAreaKey,
                    areaIndex,
                    areaTotal,
                    location
                });
            }
        }
    });

    return targets;
}

function buildAreaSearchTargets(business, city, cityAreas, areaCenters, options = {}) {
    const cityText = city.trim();
    const aliases = getBusinessAliases(business);
    const aliasCount = Math.max(1, Math.floor(parsePositiveNumber(options.areaAliasCount, options.mode === "max" ? 4 : 1)));
    const areaAliases = aliases.slice(0, aliasCount);
    const includeNearQueries = options.mode !== "quick";
    const areaRadiusKm = parsePositiveNumber(options.areaRadiusKm || process.env.SCRAPE_AREA_RADIUS_KM, 3);
    const targets = [];

    cityAreas.forEach((areaName, index) => {
        const areaIndex = index + 1;
        const areaTotal = cityAreas.length;
        const location = areaCenters.get(normalizeIdentity(areaName)) || null;

        for (const alias of areaAliases) {
            const queries = [`${alias} in ${areaName} ${cityText}`];
            if (includeNearQueries) queries.push(`${alias} near ${areaName} ${cityText}`);

            for (const query of queries) {
                targets.push({
                    mode: "area",
                    query,
                    url: buildMapsSearchUrl(query, location),
                    areaName,
                    areaIndex,
                    areaTotal,
                    location: location
                        ? {
                            lat: location.lat,
                            lng: location.lng,
                            zoom: location.zoom || 14,
                            distanceKm: 0,
                            radiusKm: location.radiusKm || areaRadiusKm
                        }
                        : null
                });
            }
        }
    });

    return targets;
}

function getCompassAreaName(point, index) {
    if (!point.distanceKm) return "Central area";

    const northSouth = point.yKm > 0 ? "North" : point.yKm < 0 ? "South" : "";
    const eastWest = point.xKm > 0 ? "East" : point.xKm < 0 ? "West" : "";
    const direction = [northSouth, eastWest].filter(Boolean).join(" ");
    return direction ? `${direction} area ${index + 1}` : `Area ${index + 1}`;
}

function getCoverageSweepPriority(point) {
    if (!point.distanceKm) return 0;

    const absX = Math.abs(point.xKm);
    const absY = Math.abs(point.yKm);
    if (absX >= absY && point.xKm < 0) return 1;
    if (absX >= absY && point.xKm > 0) return 2;
    if (absY > absX && point.yKm > 0) return 3;
    if (absY > absX && point.yKm < 0) return 4;
    return 5;
}

function buildCityCoveragePoints(center, options = {}) {
    if (!center || !Number.isFinite(center.lat) || !Number.isFinite(center.lng)) return [];

    const coverageDefaults = GOOGLE_MAPS_COVERAGE_DEFAULTS[options.mode] || GOOGLE_MAPS_COVERAGE_DEFAULTS.deep;
    const radiusKm = parsePositiveNumber(options.areaCoverageRadiusKm, coverageDefaults.radiusKm);
    if (radiusKm <= 0) return [];

    const stepKm = parsePositiveNumber(options.areaCoverageStepKm, coverageDefaults.stepKm);
    const areaRadiusKm = parsePositiveNumber(options.areaRadiusKm, 3);
    const steps = Math.max(1, Math.ceil(radiusKm / stepKm));
    const lngKm = 111 * Math.max(Math.cos(center.lat * Math.PI / 180), 0.2);
    const points = [];

    for (let x = -steps; x <= steps; x++) {
        for (let y = -steps; y <= steps; y++) {
            const xKm = x * stepKm;
            const yKm = y * stepKm;
            const distanceKm = Math.sqrt((xKm * xKm) + (yKm * yKm));
            if (distanceKm > radiusKm) continue;

            points.push({
                lat: center.lat + (yKm / 111),
                lng: center.lng + (xKm / lngKm),
                zoom: coverageDefaults.zoom,
                distanceKm,
                ring: Math.round(distanceKm / stepKm),
                radiusKm: areaRadiusKm,
                xKm,
                yKm,
                generatedArea: true
            });
        }
    }

    const sortedPoints = points
        .sort((a, b) => (
            a.ring - b.ring
            || getCoverageSweepPriority(a) - getCoverageSweepPriority(b)
            || a.distanceKm - b.distanceKm
            || Math.abs(a.xKm) - Math.abs(b.xKm)
            || Math.abs(a.yKm) - Math.abs(b.yKm)
        ));
    const coverageCount = Math.floor(parseNonNegativeNumber(options.areaCoverageCount, 25));
    const coveredPoints = coverageCount > 0 ? sortedPoints.slice(0, coverageCount) : sortedPoints;

    return coveredPoints
        .map((point, index) => ({
            ...point,
            areaName: getCompassAreaName(point, index),
            areaIndex: index + 1,
            areaTotal: coveredPoints.length
        }));
}

function buildCoverageAreaSearchTargets(business, city, cityCenter, options = {}) {
    const aliases = getBusinessAliases(business);
    const aliasCount = Math.max(1, Math.floor(parsePositiveNumber(options.areaAliasCount, options.mode === "max" ? 4 : 1)));
    const areaAliases = aliases.slice(0, aliasCount);
    const points = buildCityCoveragePoints(cityCenter, options);
    const targets = [];

    for (const point of points) {
        for (const alias of areaAliases) {
            const lat = Number(point.lat).toFixed(5);
            const lng = Number(point.lng).toFixed(5);
            const query = `${alias} near ${lat}, ${lng}`;

            targets.push({
                mode: "area",
                query,
                url: buildMapsSearchUrl(query, point),
                areaName: point.areaName,
                areaIndex: point.areaIndex,
                areaTotal: point.areaTotal,
                generatedArea: true,
                location: {
                    lat: point.lat,
                    lng: point.lng,
                    zoom: point.zoom,
                    distanceKm: point.distanceKm,
                    radiusKm: point.radiusKm
                }
            });
        }
    }

    return targets;
}

function parseMapsCenter(value) {
    const match = String(value || "").match(/@(-?\d+(?:\.\d+)?),(-?\d+(?:\.\d+)?),(\d+(?:\.\d+)?)z/);
    if (!match) return null;

    const lat = Number(match[1]);
    const lng = Number(match[2]);
    const zoom = Number(match[3]);
    if (!Number.isFinite(lat) || !Number.isFinite(lng)) return null;

    return { lat, lng, zoom: Number.isFinite(zoom) ? zoom : 12 };
}

async function resolveCityCenterFromGeocoder(city, options = {}) {
    const url = `https://nominatim.openstreetmap.org/search?format=json&limit=1&countrycodes=in&q=${encodeURIComponent(city.trim())}`;
    const data = await requestJson(url, { timeoutMs: Math.min(options.navigationTimeoutMs || 15000, 15000) });
    const result = Array.isArray(data) ? data[0] : null;
    const lat = Number(result?.lat);
    const lng = Number(result?.lon);
    if (!Number.isFinite(lat) || !Number.isFinite(lng)) return null;

    return { lat, lng, zoom: 12 };
}

async function resolveCityCenter(page, city, options) {
    await page.goto(buildMapsSearchUrl(`${city.trim()} India`), {
        waitUntil: "domcontentloaded",
        timeout: options.navigationTimeoutMs
    });

    const deadline = Date.now() + Math.min(options.navigationTimeoutMs, 15000);
    while (Date.now() < deadline) {
        const center = parseMapsCenter(page.url());
        if (center) return center;
        await delay(500);
    }

    try {
        const geocodedCenter = await resolveCityCenterFromGeocoder(city, options);
        if (geocodedCenter) return geocodedCenter;
    } catch (error) {
        console.warn(`[areas] Could not geocode ${city}: ${error.message}`);
    }

    return getKnownCityCenter(city);
}

function getSearchTargetKey(target) {
    return normalizeIdentity(`${target.mode || ""} ${target.query || ""} ${target.url || ""}`);
}

function uniqueSearchTargets(targets) {
    const uniqueTargets = [];
    const seen = new Set();

    for (const target of targets) {
        const key = getSearchTargetKey(target);
        if (!key || seen.has(key)) continue;

        seen.add(key);
        uniqueTargets.push(target);
    }

    return uniqueTargets;
}

function requestJson(url, { method = "GET", headers = {}, body = null, timeoutMs = 20000 } = {}) {
    return new Promise((resolve, reject) => {
        const requestUrl = new URL(url);
        const transport = requestUrl.protocol === "http:" ? http : https;
        const requestHeaders = {
            "User-Agent": "Lead-Scraper/1.0 (local desktop app)",
            "Accept": "application/json",
            ...headers
        };
        const request = transport.request(requestUrl, { method, headers: requestHeaders, timeout: timeoutMs }, response => {
            const chunks = [];

            response.on("data", chunk => chunks.push(chunk));
            response.on("end", () => {
                const text = Buffer.concat(chunks).toString("utf8");
                let data = {};

                try {
                    data = text ? JSON.parse(text) : {};
                } catch (error) {
                    reject(new Error(`Pincode source returned invalid JSON: ${error.message}`));
                    return;
                }

                if (response.statusCode < 200 || response.statusCode >= 300) {
                    reject(new Error(data.message || `HTTP ${response.statusCode}`));
                    return;
                }

                resolve(data);
            });
        });

        request.on("timeout", () => request.destroy(new Error("Pincode source request timed out")));
        request.on("error", reject);

        if (body) request.write(body);
        request.end();
    });
}

function requestText(url, { method = "GET", headers = {}, body = null, timeoutMs = 12000, maxBytes = 1024 * 1024, redirects = 3 } = {}) {
    return new Promise((resolve, reject) => {
        let requestUrl;
        try {
            requestUrl = new URL(url);
        } catch (error) {
            reject(error);
            return;
        }

        const transport = requestUrl.protocol === "http:" ? http : https;
        const requestHeaders = {
            "User-Agent": "Lead-Scraper/1.0 (local desktop app)",
            "Accept": "text/html,application/xhtml+xml,text/plain;q=0.9,*/*;q=0.5",
            ...headers
        };
        const request = transport.request(requestUrl, { method, headers: requestHeaders, timeout: timeoutMs }, response => {
            const location = response.headers.location;
            if ([301, 302, 303, 307, 308].includes(response.statusCode) && location && redirects > 0) {
                response.resume();
                const nextUrl = new URL(location, requestUrl).href;
                requestText(nextUrl, { method: "GET", headers, timeoutMs, maxBytes, redirects: redirects - 1 })
                    .then(resolve)
                    .catch(reject);
                return;
            }

            if (response.statusCode < 200 || response.statusCode >= 300) {
                response.resume();
                reject(new Error(`HTTP ${response.statusCode}`));
                return;
            }

            const chunks = [];
            let totalBytes = 0;
            response.on("data", chunk => {
                totalBytes += chunk.length;
                if (totalBytes <= maxBytes) {
                    chunks.push(chunk);
                    return;
                }

                request.destroy(new Error("Response exceeded maximum size"));
            });
            response.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
        });

        request.on("timeout", () => request.destroy(new Error("Request timed out")));
        request.on("error", reject);

        if (body) request.write(body);
        request.end();
    });
}

const PUBLIC_EMAIL_PATTERN = /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/ig;
const EXCLUDED_EMAIL_SUFFIXES = /\.(?:png|jpe?g|gif|webp|svg|css|js|ico|pdf)$/i;

function extractPublicEmailsFromText(text) {
    return uniqueValues(String(text || "")
        .replace(/\\u0040/gi, "@")
        .replace(/\s*\[\s*at\s*\]\s*/gi, "@")
        .replace(/\s*\(\s*at\s*\)\s*/gi, "@")
        .replace(/\s+at\s+/gi, "@")
        .match(PUBLIC_EMAIL_PATTERN) || [])
        .map(email => email.replace(/[.,;:)\]}>"']+$/g, ""))
        .filter(email => !EXCLUDED_EMAIL_SUFFIXES.test(email))
        .slice(0, 10);
}

function getWebsiteEmailCandidateUrls(website) {
    try {
        const baseUrl = new URL(website);
        return uniqueValues([
            baseUrl.href,
            new URL("/contact", baseUrl).href,
            new URL("/contact-us", baseUrl).href,
            new URL("/about", baseUrl).href
        ]);
    } catch {
        return [];
    }
}

async function findPublicEmailsOnWebsite(website, options = {}) {
    const urls = getWebsiteEmailCandidateUrls(website);
    const timeoutMs = Math.max(2500, Math.min(Number(options.websiteEmailTimeoutMs) || 7000, 15000));

    for (const url of urls) {
        try {
            const html = await requestText(url, { timeoutMs, maxBytes: 750 * 1024 });
            const emails = extractPublicEmailsFromText(html);
            if (emails.length) return emails;
        } catch {
            // Public business websites vary a lot; absence or timeout just means no email found here.
        }
    }

    return [];
}

async function enrichLeadWithPublicWebsiteEmail(lead, options = {}) {
    if (lead.Email || !lead.Website) return lead;

    const emails = await findPublicEmailsOnWebsite(lead.Website, options);
    if (!emails.length) return lead;

    lead.Email = emails.join(", ");
    lead.EmailSource = "Website";
    return lead;
}

async function openMapsSearchBrowser(options) {
    const browser = await puppeteer.launch(getBrowserLaunchOptions(options, {
        headless: options.headless,
        defaultViewport: options.headless ? { width: 1366, height: 900 } : null
    }));

    const browserPages = await browser.pages();
    const page = browserPages[0] || await browser.newPage();
    page.on("popup", popup => popup.close().catch(() => {}));
    await closeExtraBrowserPages(browser, page);
    await configureMapsPage(page, options);

    return { browser, page };
}

async function closeBrowserQuietly(browser, label) {
    if (!browser) return;

    try {
        await browser.close();
    } catch (error) {
        const message = error?.message || String(error);
        if (/EBUSY|resource busy or locked|puppeteer_dev_chrome_profile/i.test(message)) {
            console.warn(`[${label}] Chrome closed, but Windows kept a temp profile file locked: ${message}`);
            return;
        }

        if (isRecoverablePuppeteerPageError(error)) {
            console.warn(`[${label}] Browser was already closing: ${message}`);
            return;
        }

        console.warn(`[${label}] Browser close skipped: ${message}`);
    }
}

function isRecoverablePuppeteerPageError(error) {
    const message = error?.message || String(error || "");
    return /target session|target closed|session closed|detached|frame was detached|protocol error|connection closed|page crashed/i.test(message);
}

function isBrowserConnected(browser) {
    if (!browser) return false;
    if (typeof browser.isConnected === "function") return browser.isConnected();
    return browser.connected !== false;
}

async function createConfiguredMapsPage(browser, options) {
    if (!isBrowserConnected(browser)) throw new Error("Browser connection closed");

    const page = await browser.newPage();
    page.on("popup", popup => popup.close().catch(() => {}));
    page.on("error", error => {
        console.warn(`[browser-page] Page error skipped: ${error.message}`);
    });
    await configureMapsPage(page, options);
    return page;
}

function buildSearchTargets(business, city, cityCenter, options, areaCenters = new Map(), pinCodeAreas = []) {
    const cityAreas = getKnownCityAreas(city, options);
    const usePinCodeCoverage = Boolean(options.usePinCodeCoverage);
    const pinCodeTargets = usePinCodeCoverage && pinCodeAreas.length
        ? buildPinCodeSearchTargets(business, city, pinCodeAreas, options)
        : [];
    const uniquePinCodeTargets = uniqueSearchTargets(pinCodeTargets);

    if (uniquePinCodeTargets.length && options.pinCodeOnly) return uniquePinCodeTargets;

    const coverageAreaTargets = buildCoverageAreaSearchTargets(business, city, cityCenter, options);
    const namedAreaTargets = cityAreas.length
        ? buildAreaSearchTargets(business, city, cityAreas, areaCenters, options)
        : [];
    const maxSearchTargets = Math.floor(parseNonNegativeNumber(options.maxSearchTargets, 0));
    const hasSearchTargetLimit = maxSearchTargets > 0;
    let remainingTargetBudget = hasSearchTargetLimit
        ? Math.max(0, maxSearchTargets - uniquePinCodeTargets.length)
        : Number.POSITIVE_INFINITY;
    const extraAreaTargets = uniqueSearchTargets([...namedAreaTargets, ...coverageAreaTargets]);
    const cappedExtraAreaTargets = hasSearchTargetLimit
        ? extraAreaTargets.slice(0, remainingTargetBudget)
        : extraAreaTargets;
    const targets = [...uniquePinCodeTargets, ...cappedExtraAreaTargets];
    if (hasSearchTargetLimit) {
        remainingTargetBudget = Math.max(0, remainingTargetBudget - cappedExtraAreaTargets.length);
    }

    const textQueries = buildSearchQueries(business, city, options);
    const textTargetBudget = hasSearchTargetLimit ? remainingTargetBudget : textQueries.length;
    const firstTextBudget = Math.min(textQueries.length, textTargetBudget);

    for (const query of textQueries.slice(0, firstTextBudget)) {
        targets.push({
            mode: "text",
            query,
            url: buildMapsSearchUrl(query)
        });
    }

    for (const query of textQueries.slice(firstTextBudget, textTargetBudget)) {
        targets.push({
            mode: "text",
            query,
            url: buildMapsSearchUrl(query)
        });
    }

    return uniqueSearchTargets(targets);
}

function safeFileName(value) {
    return value.replace(/[<>:"/\\|?*\x00-\x1F]/g, "_").replace(/\s+/g, " ").trim();
}

function getLeadFileName(business, city) {
    return `${safeFileName(business)}_${safeFileName(city)}.xlsx`;
}

function getLeadFilePath(fileName) {
    return path.join(LEAD_DETAIL_DIR, path.basename(fileName));
}

function getBusinessKey(data) {
    const name = normalizeIdentity(data.Name);
    const address = normalizeIdentity(data.Address);
    const phone = String(data.Phone || "").replace(/\D+/g, "");
    const website = normalizeIdentity(String(data.Website || "").replace(/^https?:\/\//i, "").replace(/^www\./i, ""));
    const mapsKey = normalizeMapsLinkKey(data.GoogleMapsUrl);

    if (name && address) return `name-address:${name}|${address}`;
    if (mapsKey) return `maps:${mapsKey}`;
    if (phone) return `phone:${phone}`;
    if (website) return `website:${website}`;
    if (name) return `name:${name}`;
    return "";
}

function mergeLeadFields(existing, incoming) {
    let changed = false;
    const merged = { ...existing };
    const columns = uniqueValues([...LEAD_COLUMNS, ...Object.keys(existing || {}), ...Object.keys(incoming || {})]);

    for (const column of columns) {
        if (!merged[column] && incoming[column]) {
            merged[column] = incoming[column];
            changed = true;
        }
    }

    return { merged, changed };
}

function prepareLeadForSave(lead, context = {}) {
    return {
        ...lead,
        Email: lead.Email || "",
        City: lead.City || context.city || ""
    };
}

function getCityMatchTerms(city) {
    const normalizedCity = normalizeIdentity(city);
    const terms = [city];

    if (normalizedCity === "delhi" || normalizedCity === "new delhi") {
        terms.push("New Delhi");
    }

    if (normalizedCity === "varanasi" || normalizedCity === "banaras") {
        terms.push("Varanasi", "Banaras");
    }

    if (normalizedCity === "gujrat" || normalizedCity === "gujarat") {
        terms.push("Gujrat", "Gujarat");
    }

    return uniqueValues(terms).map(term => normalizeIdentity(term)).filter(Boolean);
}

function identityContainsPhrase(source, phrase) {
    if (!source || !phrase) return false;
    return ` ${source} `.includes(` ${phrase} `);
}

function isLeadInRequestedCity(lead, city) {
    const cityTerms = getCityMatchTerms(city);
    if (!cityTerms.length) return true;

    const address = normalizeIdentity(lead.Address);
    if (!address) return false;

    return cityTerms.some(term => identityContainsPhrase(address, term));
}

function shouldKeepLeadForCity(lead, city, options = {}) {
    return !options.strictCityFilter || isLeadInRequestedCity(lead, city);
}

function filterLeadsForCity(leads, city) {
    const kept = [];
    const rejected = [];

    for (const lead of leads) {
        if (isLeadInRequestedCity(lead, city)) {
            kept.push(lead);
        } else {
            rejected.push(lead);
        }
    }

    return { kept, rejected };
}

function mergeUniqueLeads(...leadGroups) {
    const results = [];
    const seenBusinessKeys = new Set();

    for (const leads of leadGroups) {
        for (const lead of leads) {
            const businessKey = getBusinessKey(lead);
            if (!lead.Name || !businessKey || seenBusinessKeys.has(businessKey)) continue;

            seenBusinessKeys.add(businessKey);
            results.push(lead);
        }
    }

    return { results, seenBusinessKeys };
}

function collectLeadsWithDuplicates(...leadGroups) {
    const results = [];
    const seenBusinessKeys = new Set();

    for (const leads of leadGroups) {
        for (const lead of leads) {
            const businessKey = getBusinessKey(lead);
            if (!lead.Name) continue;

            if (businessKey) seenBusinessKeys.add(businessKey);
            results.push(lead);
        }
    }

    return { results, seenBusinessKeys };
}

function formatCsvCell(value) {
    const text = String(value || "");
    return `"${text.replace(/"/g, '""')}"`;
}

function writeLeadsWorkbook(results, filePath, context = {}) {
    fs.mkdirSync(path.dirname(filePath), { recursive: true });

    const preparedLeads = results.map(lead => prepareLeadForSave(lead, context));
    const columns = getExportColumns(preparedLeads);
    const rows = [
        columns,
        ...preparedLeads.map(lead => {
            const row = toExportRow(lead, columns);
            return columns.map(column => row[column] || "");
        })
    ];
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    sheet["!cols"] = columns.map(column => ({
        wch: Math.min(Math.max(column.length + 2, 12), column === "Address" ? 65 : 35)
    }));
    sheet["!autofilter"] = {
        ref: XLSX.utils.encode_range({
            s: { r: 0, c: 0 },
            e: { r: Math.max(rows.length - 1, 0), c: columns.length - 1 }
        })
    };
    XLSX.utils.book_append_sheet(workbook, sheet, "Leads");

    const tempPath = `${filePath}.tmp.xlsx`;
    XLSX.writeFile(workbook, tempPath);
    fs.renameSync(tempPath, filePath);
}

function buildCsvExport(leads) {
    const columns = getExportColumns(leads);
    const rows = [
        columns.map(formatCsvCell).join(","),
        ...leads.map(lead => columns.map(column => formatCsvCell(lead[column])).join(","))
    ];
    return Buffer.from(`${rows.join("\n")}\n`, "utf8");
}

function buildXlsxExport(leads) {
    const columns = getExportColumns(leads);
    const rows = [
        columns,
        ...leads.map(lead => columns.map(column => lead[column] || ""))
    ];
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    sheet["!cols"] = columns.map(column => ({
        wch: Math.min(Math.max(column.length + 2, 12), column === "Address" ? 55 : 35)
    }));
    sheet["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(rows.length - 1, 0), c: columns.length - 1 } }) };
    XLSX.utils.book_append_sheet(workbook, sheet, "Leads");
    return XLSX.write(workbook, { type: "buffer", bookType: "xlsx" });
}

function escapePdfText(value) {
    return String(value || "")
        .replace(/\\/g, "\\\\")
        .replace(/\(/g, "\\(")
        .replace(/\)/g, "\\)")
        .replace(/[\r\n\t]+/g, " ");
}

function wrapText(value, width) {
    const words = String(value || "").replace(/\s+/g, " ").trim().split(" ").filter(Boolean);
    const lines = [];
    let current = "";

    for (const word of words) {
        if (!current) {
            current = word;
            continue;
        }

        if ((current + " " + word).length > width) {
            lines.push(current);
            current = word;
        } else {
            current += " " + word;
        }
    }

    if (current) lines.push(current);
    return lines.length ? lines : [""];
}

function buildPdfExport(leads) {
    const columns = getExportColumns(leads);
    const lines = [
        "Lead Scraper Database Export",
        `Generated: ${new Date().toLocaleString()}`,
        `Total leads: ${leads.length}`,
        ""
    ];

    leads.forEach((lead, index) => {
        lines.push(...wrapText(`${index + 1}. ${lead.Name || "Unnamed lead"}`, 92));
        for (const column of columns) {
            if (column === "Name") continue;
            const value = lead[column];
            if (!value) continue;
            lines.push(...wrapText(`${column}: ${value}`, 92));
        }
        lines.push("");
    });

    const pages = [];
    for (let i = 0; i < lines.length; i += 52) {
        pages.push(lines.slice(i, i + 52));
    }

    const objects = [];
    const addObject = body => {
        objects.push(body);
        return objects.length;
    };

    const catalogId = addObject("<< /Type /Catalog /Pages 2 0 R >>");
    const pagesId = addObject("");
    const fontId = addObject("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
    const pageIds = [];

    for (const pageLines of pages.length ? pages : [[]]) {
        const content = "BT\n/F1 10 Tf\n14 TL\n40 790 Td\n" +
            pageLines.map((line, index) => `${index === 0 ? "" : "T* "}(${escapePdfText(line)}) Tj`).join("\n") +
            "\nET";
        const contentId = addObject(`<< /Length ${Buffer.byteLength(content)} >>\nstream\n${content}\nendstream`);
        const pageId = addObject(`<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 612 842] /Resources << /Font << /F1 ${fontId} 0 R >> >> /Contents ${contentId} 0 R >>`);
        pageIds.push(pageId);
    }

    objects[pagesId - 1] = `<< /Type /Pages /Kids [${pageIds.map(id => `${id} 0 R`).join(" ")}] /Count ${pageIds.length} >>`;

    let pdf = "%PDF-1.4\n";
    const offsets = [0];
    objects.forEach((body, index) => {
        offsets.push(Buffer.byteLength(pdf));
        pdf += `${index + 1} 0 obj\n${body}\nendobj\n`;
    });

    const xrefOffset = Buffer.byteLength(pdf);
    pdf += `xref\n0 ${objects.length + 1}\n`;
    pdf += "0000000000 65535 f \n";
    for (let i = 1; i < offsets.length; i++) {
        pdf += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
    }
    pdf += `trailer\n<< /Size ${objects.length + 1} /Root ${catalogId} 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`;

    return Buffer.from(pdf, "utf8");
}

function escapeXml(value) {
    return String(value || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&apos;");
}

const crcTable = (() => {
    const table = [];
    for (let n = 0; n < 256; n++) {
        let c = n;
        for (let k = 0; k < 8; k++) {
            c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        }
        table[n] = c >>> 0;
    }
    return table;
})();

function crc32(buffer) {
    let crc = 0xffffffff;
    for (const byte of buffer) {
        crc = crcTable[(crc ^ byte) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
}

function getDosDateTime(date = new Date()) {
    const time = (date.getHours() << 11) | (date.getMinutes() << 5) | Math.floor(date.getSeconds() / 2);
    const day = ((date.getFullYear() - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate();
    return { time, day };
}

function createZip(entries) {
    const fileParts = [];
    const centralParts = [];
    const { time, day } = getDosDateTime();
    let offset = 0;

    for (const entry of entries) {
        const nameBuffer = Buffer.from(entry.name, "utf8");
        const dataBuffer = Buffer.isBuffer(entry.data) ? entry.data : Buffer.from(entry.data, "utf8");
        const crc = crc32(dataBuffer);

        const localHeader = Buffer.alloc(30);
        localHeader.writeUInt32LE(0x04034b50, 0);
        localHeader.writeUInt16LE(20, 4);
        localHeader.writeUInt16LE(0, 6);
        localHeader.writeUInt16LE(0, 8);
        localHeader.writeUInt16LE(time, 10);
        localHeader.writeUInt16LE(day, 12);
        localHeader.writeUInt32LE(crc, 14);
        localHeader.writeUInt32LE(dataBuffer.length, 18);
        localHeader.writeUInt32LE(dataBuffer.length, 22);
        localHeader.writeUInt16LE(nameBuffer.length, 26);
        localHeader.writeUInt16LE(0, 28);
        fileParts.push(localHeader, nameBuffer, dataBuffer);

        const centralHeader = Buffer.alloc(46);
        centralHeader.writeUInt32LE(0x02014b50, 0);
        centralHeader.writeUInt16LE(20, 4);
        centralHeader.writeUInt16LE(20, 6);
        centralHeader.writeUInt16LE(0, 8);
        centralHeader.writeUInt16LE(0, 10);
        centralHeader.writeUInt16LE(time, 12);
        centralHeader.writeUInt16LE(day, 14);
        centralHeader.writeUInt32LE(crc, 16);
        centralHeader.writeUInt32LE(dataBuffer.length, 20);
        centralHeader.writeUInt32LE(dataBuffer.length, 24);
        centralHeader.writeUInt16LE(nameBuffer.length, 28);
        centralHeader.writeUInt16LE(0, 30);
        centralHeader.writeUInt16LE(0, 32);
        centralHeader.writeUInt16LE(0, 34);
        centralHeader.writeUInt16LE(0, 36);
        centralHeader.writeUInt32LE(0, 38);
        centralHeader.writeUInt32LE(offset, 42);
        centralParts.push(centralHeader, nameBuffer);

        offset += localHeader.length + nameBuffer.length + dataBuffer.length;
    }

    const centralOffset = offset;
    const centralBuffer = Buffer.concat(centralParts);
    const endRecord = Buffer.alloc(22);
    endRecord.writeUInt32LE(0x06054b50, 0);
    endRecord.writeUInt16LE(0, 4);
    endRecord.writeUInt16LE(0, 6);
    endRecord.writeUInt16LE(entries.length, 8);
    endRecord.writeUInt16LE(entries.length, 10);
    endRecord.writeUInt32LE(centralBuffer.length, 12);
    endRecord.writeUInt32LE(centralOffset, 16);
    endRecord.writeUInt16LE(0, 20);

    return Buffer.concat([...fileParts, centralBuffer, endRecord]);
}

function docxParagraph(text, options = {}) {
    const style = options.bold ? "<w:rPr><w:b/></w:rPr>" : "";
    return `<w:p><w:r>${style}<w:t>${escapeXml(text)}</w:t></w:r></w:p>`;
}

function buildDocxExport(leads) {
    const columns = getExportColumns(leads);
    const leadParagraphs = leads.map((lead, index) => {
        const details = columns
            .filter(column => column !== "Name" && lead[column])
            .map(column => docxParagraph(`${column}: ${lead[column]}`))
            .join("");

        return [
            docxParagraph(`${index + 1}. ${lead.Name || "Unnamed lead"}`, { bold: true }),
            details,
            docxParagraph("")
        ].join("");
    }).join("");

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>
${docxParagraph("Lead Scraper Database Export", { bold: true })}
${docxParagraph(`Generated: ${new Date().toLocaleString()}`)}
${docxParagraph(`Total leads: ${leads.length}`)}
${docxParagraph("")}
${leadParagraphs}
<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>
</w:body>
</w:document>`;

    return createZip([
        {
            name: "[Content_Types].xml",
            data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
        },
        {
            name: "_rels/.rels",
            data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
        },
        {
            name: "word/document.xml",
            data: documentXml
        }
    ]);
}

function buildExport(format, filters = {}) {
    const databaseLeads = getDatabaseLeads(filters);
    const rawLeads = filters.city ? filterLeadsForCity(databaseLeads, filters.city).kept : databaseLeads;
    let columns = getExportColumns(rawLeads);
    if (Array.isArray(filters.fields) && filters.fields.length) {
        const requestedColumns = new Set(["Business", "City", "Name", ...filters.fields]);
        columns = columns.filter(column => requestedColumns.has(column));
    }
    const leads = rawLeads.map(lead => toExportRow(lead, columns));

    if (format === "csv") return { buffer: buildCsvExport(leads), leads };
    if (format === "xlsx") return { buffer: buildXlsxExport(leads), leads };
    if (format === "pdf") return { buffer: buildPdfExport(leads), leads };
    if (format === "docx") return { buffer: buildDocxExport(leads), leads };

    throw new Error("Unsupported export format.");
}

function buildExportFromLeadFile(format, fileName, filters = {}) {
    const safeName = path.basename(fileName || "");
    const lowerName = safeName.toLowerCase();
    const filePath = getLeadFilePath(safeName);

    if ((!lowerName.endsWith(".xlsx") && !lowerName.endsWith(".csv")) || !fs.existsSync(filePath)) {
        const error = new Error("File not found");
        error.statusCode = 404;
        throw error;
    }

    const rawLeads = readExistingLeads(filePath);
    let columns = getExportColumns(rawLeads);
    if (Array.isArray(filters.fields) && filters.fields.length) {
        const requestedColumns = new Set(["Business", "City", "Name", ...filters.fields]);
        columns = columns.filter(column => requestedColumns.has(column));
    }
    const leads = rawLeads.map(lead => toExportRow(lead, columns));

    if (format === "csv") return { buffer: buildCsvExport(leads), leads, sourceFileName: safeName };
    if (format === "xlsx") return { buffer: buildXlsxExport(leads), leads, sourceFileName: safeName };
    if (format === "pdf") return { buffer: buildPdfExport(leads), leads, sourceFileName: safeName };
    if (format === "docx") return { buffer: buildDocxExport(leads), leads, sourceFileName: safeName };

    throw new Error("Unsupported export format.");
}

function saveLeadProgress(results, filePath, context = {}) {
    try {
        writeLeadsWorkbook(results, filePath, context);
        return true;
    } catch (error) {
        console.error(`Could not update Excel file yet: ${error.message}`);
        return false;
    }
}

function flushActiveScrape() {
    if (!activeScrapeState) return;

    saveLeadProgress(activeScrapeState.results, activeScrapeState.filePath, activeScrapeState.context);
}

function shouldFlushScrapeProgress(lastSaveAt, pendingCount) {
    if (pendingCount <= 0) return false;
    return pendingCount >= SAVE_BATCH_SIZE || Date.now() - lastSaveAt >= SAVE_BATCH_MS;
}

function sendJsonText(res, statusCode, body) {
    res.writeHead(statusCode, {
        "Content-Type": "application/json; charset=utf-8",
        "Content-Length": Buffer.byteLength(body)
    });
    res.end(body);
}

function sendJson(res, statusCode, data) {
    sendJsonText(res, statusCode, JSON.stringify(data));
}

function readRequestBody(req, maxBytes = 10 * 1024 * 1024) {
    return new Promise((resolve, reject) => {
        let body = "";
        req.on("data", chunk => {
            body += chunk;
            if (Buffer.byteLength(body) > maxBytes) {
                reject(new Error("Request body is too large."));
                req.destroy();
            }
        });
        req.on("end", () => resolve(body));
        req.on("error", reject);
    });
}

function sendFile(res, filePath) {
    const ext = path.extname(filePath);
    res.writeHead(200, { "Content-Type": mimeTypes[ext] || "application/octet-stream" });
    fs.createReadStream(filePath).pipe(res);
}

function formatFileSize(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function formatDuration(ms) {
    const totalSeconds = Math.round(ms / 1000);
    const minutes = Math.floor(totalSeconds / 60);
    const seconds = totalSeconds % 60;

    if (minutes === 0) return `${seconds}s`;
    return `${minutes}m ${seconds}s`;
}

function createJobId() {
    return `scrape_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
}

function cleanupScrapeJobs() {
    const now = Date.now();
    for (const [id, job] of scrapeJobs) {
        if (job.status !== "running" && now - job.updatedAtMs > SCRAPE_JOB_TTL_MS) {
            scrapeJobs.delete(id);
        }
    }
}

function getRunningScrapeJob() {
    for (const job of scrapeJobs.values()) {
        if (job.status === "running") return job;
    }

    return null;
}

function serializeScrapeJob(job) {
    if (!job) return null;

    return {
        id: job.id,
        status: job.status,
        business: job.business,
        city: job.city,
        startedAt: job.startedAt,
        updatedAt: job.updatedAt,
        durationMs: Date.now() - job.startedAtMs,
        durationLabel: formatDuration(Date.now() - job.startedAtMs),
        progress: job.progress,
        result: job.status === "completed" ? job.result : null,
        error: job.error || ""
    };
}

function updateScrapeJob(job, progress = {}) {
    job.updatedAtMs = Date.now();
    job.updatedAt = new Date(job.updatedAtMs).toISOString();
    job.progress = {
        ...job.progress,
        ...progress,
        updatedAt: job.updatedAt,
        durationMs: job.updatedAtMs - job.startedAtMs,
        durationLabel: formatDuration(job.updatedAtMs - job.startedAtMs)
    };
}

function getScrapeOptionsFromSearchParams(searchParams) {
    return {
        mode: searchParams.get("mode"),
        completePinCodeCoverage: searchParams.get("completePinCodeCoverage"),
        maxSearchTargets: searchParams.get("maxSearchTargets") || searchParams.get("maxQueries"),
        maxLinks: searchParams.get("maxLinks"),
        searchConcurrency: searchParams.get("searchConcurrency"),
        detailConcurrency: searchParams.get("detailConcurrency"),
        searchDelayMs: searchParams.get("searchDelayMs"),
        detailDelayMs: searchParams.get("detailDelayMs"),
        failedSearchDelayMs: searchParams.get("failedSearchDelayMs"),
        feedTimeoutMs: searchParams.get("feedTimeoutMs"),
        navigationTimeoutMs: searchParams.get("navigationTimeoutMs"),
        detailNavigationTimeoutMs: searchParams.get("detailNavigationTimeoutMs"),
        maxScrollRounds: searchParams.get("maxScrollRounds"),
        scrollStableRounds: searchParams.get("scrollStableRounds"),
        detailOpenAttemptsPerTry: searchParams.get("detailOpenAttemptsPerTry"),
        failedLinkRetries: searchParams.get("failedLinkRetries"),
        failedLinkRetryDelayMs: searchParams.get("failedLinkRetryDelayMs"),
        browserLaunchTimeoutMs: searchParams.get("browserLaunchTimeoutMs"),
        headless: searchParams.get("headless"),
        strictCityFilter: searchParams.get("strictCityFilter"),
        maxHighYieldAreas: searchParams.get("maxHighYieldAreas"),
        cityAreas: searchParams.get("cityAreas"),
        usePinCodeCoverage: searchParams.get("usePinCodeCoverage"),
        pinCodeOnly: searchParams.get("pinCodeOnly"),
        pinCodes: searchParams.get("pinCodes"),
        pinCodeDistricts: searchParams.get("pinCodeDistricts"),
        maxPinCodes: searchParams.get("maxPinCodes"),
        pinCodeAliasCount: searchParams.get("pinCodeAliasCount"),
        pinCodeLookupDelayMs: searchParams.get("pinCodeLookupDelayMs"),
        pinCodeLookupRetries: searchParams.get("pinCodeLookupRetries"),
        pinCodeRangeLookupDelayMs: searchParams.get("pinCodeRangeLookupDelayMs"),
        streamPinCodeRangeScrape: searchParams.get("streamPinCodeRangeScrape"),
        requirePinCodeCountBeforeScrape: searchParams.get("requirePinCodeCountBeforeScrape"),
        fetchWebsiteEmails: searchParams.get("fetchWebsiteEmails"),
        websiteEmailTimeoutMs: searchParams.get("websiteEmailTimeoutMs"),
        areaRadiusKm: searchParams.get("areaRadiusKm"),
        areaCoverageRadiusKm: searchParams.get("areaCoverageRadiusKm"),
        areaCoverageStepKm: searchParams.get("areaCoverageStepKm"),
        areaCoverageCount: searchParams.get("areaCoverageCount"),
        areaAliasCount: searchParams.get("areaAliasCount"),
        strictCategoryFilter: searchParams.get("strictCategoryFilter"),
        keepDuplicateLeads: searchParams.get("keepDuplicateLeads")
    };
}

function startScrapeJob(business, city, options) {
    cleanupScrapeJobs();

    const runningJob = getRunningScrapeJob();
    if (runningJob) return { error: `Another scrape is already running for ${runningJob.business} in ${runningJob.city}.`, runningJob };

    const now = Date.now();
    const job = {
        id: createJobId(),
        status: "running",
        business,
        city,
        startedAtMs: now,
        updatedAtMs: now,
        startedAt: new Date(now).toISOString(),
        updatedAt: new Date(now).toISOString(),
        progress: {
            phase: "queued",
            message: "Scrape queued.",
            leadCount: 0,
            totalLinks: 0,
            completedSearchTargets: 0,
            searchTargetCount: 0,
            processedLinks: 0,
            updatedAt: new Date(now).toISOString(),
            durationMs: 0,
            durationLabel: "0s"
        },
        result: null,
        error: ""
    };

    scrapeJobs.set(job.id, job);
    scrapeLeads(business, city, {
        ...options,
        onProgress: progress => updateScrapeJob(job, progress)
    }).then(result => {
        job.status = "completed";
        job.result = result;
        updateScrapeJob(job, {
            phase: "completed",
            message: `Completed with ${result.results.length} leads.`,
            leadCount: result.results.length,
            totalLinks: result.totalLinks || 0,
            fileName: result.fileName,
            searchTargetCount: result.searchTargetCount || 0,
            completedSearchTargets: result.searchStats?.length || result.searchTargetCount || 0
        });
    }).catch(error => {
        job.status = "failed";
        job.error = error.message;
        updateScrapeJob(job, {
            phase: "failed",
            message: error.message
        });
    });

    return { job };
}

function getStoredLeadsForLoadTest(business, city) {
    const leads = filterLeadsForCity(getDatabaseLeads({ business, city }), city).kept.map(lead => {
        const row = {};
        for (const column of LEAD_COLUMNS) {
            row[column] = lead[column] || "";
        }
        return row;
    });

    return {
        fileName: getLeadFileName(business, city),
        results: leads,
        totalLinks: leads.length,
        durationMs: 0,
        durationLabel: "0s",
        loadedFromDatabase: true
    };
}

function getLoadTestCacheKey(business, city) {
    return `${String(business || "").trim().toLowerCase()}|${String(city || "").trim().toLowerCase()}`;
}

function getStoredLeadsForLoadTestResponse(business, city) {
    const cacheKey = getLoadTestCacheKey(business, city);
    const cached = loadTestResponseCache.get(cacheKey);
    const now = Date.now();

    if (cached && cached.expiresAt > now) {
        return cached;
    }

    const data = getStoredLeadsForLoadTest(business, city);
    const next = {
        data,
        body: JSON.stringify(data),
        expiresAt: now + LOAD_TEST_CACHE_MS
    };

    if (data.results.length) {
        loadTestResponseCache.set(cacheKey, next);
    }

    return next;
}

function listLeadFiles() {
    getDatabaseSummary();
    ensureLeadDetailDir();

    return fs.readdirSync(LEAD_DETAIL_DIR)
        .filter(fileName => {
            const lowerName = fileName.toLowerCase();
            return lowerName.endsWith(".xlsx") || lowerName.endsWith(".csv");
        })
        .map(fileName => {
            const filePath = getLeadFilePath(fileName);
            const stats = fs.statSync(filePath);

            return {
                name: fileName,
                size: stats.size,
                sizeLabel: formatFileSize(stats.size),
                updatedAt: stats.mtime.toISOString()
            };
        })
        .sort((a, b) => new Date(b.updatedAt) - new Date(a.updatedAt));
}

function serveStaticFile(res, requestedPath) {
    const cleanPath = requestedPath === "/" ? "index.html" : requestedPath.replace(/^\/+/, "");
    const filePath = path.normalize(path.join(PUBLIC_DIR, cleanPath));

    if (!filePath.startsWith(PUBLIC_DIR) || !fs.existsSync(filePath) || !fs.statSync(filePath).isFile()) {
        res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
        res.end("Not found");
        return;
    }

    sendFile(res, filePath);
}

function normalizeMapsLinkKey(value) {
    try {
        const url = new URL(value);
        const cid = url.searchParams.get("cid");
        if (cid) return `cid:${cid}`;

        const placeToken = String(value).match(/!1s([^!]+)/);
        if (placeToken) return `place:${decodeURIComponent(placeToken[1])}`;

        return `${url.origin}${url.pathname.replace(/\/@[-\d.,z]+/i, "")}`.toLowerCase();
    } catch {
        return String(value || "").trim().toLowerCase();
    }
}

function addLinkToMap(linkMap, href, maxLinks) {
    if (!href) return false;
    if (maxLinks > 0 && linkMap.size >= maxLinks) return false;

    const key = normalizeMapsLinkKey(href);
    if (!key || linkMap.has(key)) return false;

    linkMap.set(key, href);
    return true;
}

function linkLimitReached(linkMap, options) {
    return options.maxLinks > 0 && linkMap.size >= options.maxLinks;
}

function getPostalRowsFromResponse(data) {
    return Array.isArray(data) ? data.flatMap(item => Array.isArray(item?.PostOffice) ? item.PostOffice : []) : [];
}

function postalRowMatchesRequestedPlace(row, place) {
    const terms = getCityMatchTerms(place);
    const district = normalizeIdentity(row?.District);
    const officeName = normalizeIdentity(row?.Name);

    return terms.some(term => (
        district === term
        || identityContainsPhrase(officeName, term)
    ));
}

async function requestPostalRowsForTerm(term, options = {}) {
    const attempts = Math.max(1, Math.floor(parsePositiveNumber(options.pinCodeLookupRetries, 3)));
    const url = `${POSTAL_PINCODE_API_URL}/${encodeURIComponent(term)}`;
    let lastError = null;

    for (let attempt = 1; attempt <= attempts; attempt++) {
        try {
            return getPostalRowsFromResponse(await requestJson(url, { timeoutMs: 25000 }));
        } catch (error) {
            lastError = error;
            if (attempt < attempts) {
                await delay(Math.max(500, options.pinCodeLookupDelayMs || 250) * attempt);
            }
        }
    }

    throw lastError || new Error(`Could not fetch pincodes for ${term}`);
}

async function requestPostalRowsForPinCode(pinCode, options = {}) {
    const attempts = Math.max(1, Math.floor(parsePositiveNumber(options.pinCodeLookupRetries, 3)));
    const url = `${POSTAL_PINCODE_LOOKUP_API_URL}/${encodeURIComponent(pinCode)}`;
    let lastError = null;

    for (let attempt = 1; attempt <= attempts; attempt++) {
        try {
            return getPostalRowsFromResponse(await requestJson(url, { timeoutMs: 25000 }));
        } catch (error) {
            lastError = error;
            if (attempt < attempts) {
                await delay(Math.max(500, options.pinCodeLookupDelayMs || 250) * attempt);
            }
        }
    }

    throw lastError || new Error(`Could not verify pincode ${pinCode}`);
}

async function scanRegisteredPinCodesForState(city, options = {}) {
    const scan = getStatePinCodeRangeScan(city);
    if (!scan) return [];

    const cachedAreas = readCachedPinCodeAreas(city);
    if (cachedAreas.length >= scan.minExpected) return cachedAreas;

    const areas = [...cachedAreas];
    const failedPins = [];
    const stateKey = normalizeIdentity(city);
    const totalCandidates = scan.end - scan.start + 1;
    const progressEvery = Math.max(100, Math.floor(parsePositiveNumber(options.pinCodeRangeProgressEvery, 500)));

    for (let code = scan.start; code <= scan.end; code++) {
        const pinCode = String(code).padStart(6, "0");
        try {
            const rows = await requestPostalRowsForPinCode(pinCode, options);
            const stateRows = rows.filter(row => normalizeIdentity(row?.State) === stateKey);
            if (stateRows.length) {
                areas.push(...stateRows.map(row => postalPinCodeToArea(row, city)).filter(Boolean));
            }
        } catch (error) {
            failedPins.push(`${pinCode}: ${error.message}`);
        }

        const checked = code - scan.start + 1;
        if (checked % progressEvery === 0 || code === scan.end) {
            const mergedAreas = mergeAreasByPinCode(areas);
            options.onPinCodeDiscoveryProgress?.({
                message: `Verified ${checked}/${totalCandidates} Rajasthan pincode candidates; found ${countUniquePinCodes(mergedAreas)} unique pincodes so far.`,
                checkedPinCodeCandidates: checked,
                totalPinCodeCandidates: totalCandidates,
                pinCodeCount: countUniquePinCodes(mergedAreas),
                pinCodeAreaCount: mergedAreas.length
            });
        }

        if (options.pinCodeRangeLookupDelayMs > 0) await delay(options.pinCodeRangeLookupDelayMs);
    }

    const pinCodeAreas = mergeAreasByPinCode(areas);
    if (failedPins.length) {
        console.warn(`[pincodes] Could not verify ${failedPins.length} ${city} pincode candidates; continuing with ${pinCodeAreas.length} available pincodes. First failures: ${failedPins.slice(0, 10).join("; ")}`);
        options.onPinCodeDiscoveryProgress?.({
            message: `Could not verify ${failedPins.length} pincode candidates; continuing with ${pinCodeAreas.length} available pincodes.`,
            failedPinCodeCount: failedPins.length,
            pinCodeCount: countUniquePinCodes(pinCodeAreas),
            pinCodeAreaCount: pinCodeAreas.length
        });
    }

    if (!pinCodeAreas.length) {
        throw new Error(`Only found ${pinCodeAreas.length} registered pincodes for ${city}; expected at least ${scan.minExpected}. Not starting an incomplete scrape.`);
    }

    writeCachedPinCodeAreas(city, pinCodeAreas);
    return pinCodeAreas;
}

async function fetchPinCodeAreasForCity(city, options = {}) {
    const cityText = city.trim();
    const manualPinCodes = uniqueValues([
        ...parsePinCodeOption(options.pinCodes || process.env.SCRAPE_PINCODES),
        ...extractPinCodesFromText(cityText)
    ]);
    if (manualPinCodes.length) {
        const manualAreas = manualPinCodes.map(pinCode => pinCodeAreaFromCode(pinCode, cityText));
        const pinCodeAreas = mergeAreasByPinCode(manualAreas);
        return options.maxPinCodes > 0 ? pinCodeAreas.slice(0, options.maxPinCodes) : pinCodeAreas;
    }

    const stateDistrictSearches = getStatePinCodeSearchTerms(cityText, options);
    const rows = [];
    const failedDistricts = [];

    if (stateDistrictSearches.length) {
        for (const district of stateDistrictSearches) {
            try {
                const districtRows = await requestPostalRowsForTerm(district, options);
                rows.push(...districtRows.filter(row => normalizeIdentity(row?.State) === normalizeIdentity(cityText)));
            } catch (error) {
                failedDistricts.push(`${district}: ${error.message}`);
            }
            await delay(options.pinCodeLookupDelayMs);
        }

        if (failedDistricts.length && !getStatePinCodeRangeScan(cityText)) {
            throw new Error(`Could not verify all pincode districts for ${cityText}: ${failedDistricts.join("; ")}`);
        }
    } else {
        const cityRows = await requestPostalRowsForTerm(cityText, options);
        rows.push(...cityRows.filter(row => postalRowMatchesRequestedPlace(row, cityText)));
    }

    const seen = new Set();
    const areas = [];

    for (const row of rows) {
        const area = postalPinCodeToArea(row, cityText);
        if (!area || seen.has(area.key)) continue;
        seen.add(area.key);
        areas.push(area);
    }

    const pinCodeAreas = mergeAreasByPinCode(areas);
    const rangeScan = getStatePinCodeRangeScan(cityText);
    if (rangeScan && options.maxPinCodes <= 0 && pinCodeAreas.length < rangeScan.minExpected) {
        options.onPinCodeDiscoveryProgress?.({
            message: `Postal name search found only ${countUniquePinCodes(pinCodeAreas)} unique pincodes for ${cityText}; starting full registered pincode verification.`,
            pinCodeCount: countUniquePinCodes(pinCodeAreas),
            pinCodeAreaCount: pinCodeAreas.length
        });
        return await scanRegisteredPinCodesForState(cityText, options);
    }

    return options.maxPinCodes > 0 ? pinCodeAreas.slice(0, options.maxPinCodes) : pinCodeAreas;
}

async function getVisibleResultLinks(page) {
    return await page.$$eval('a.hfpxzc, a[href*="/maps/place/"], a[href*="/maps?cid="], a[href*="?cid="]', items => {
        const links = items
            .map(el => el.href)
            .filter(href => href && /google\.[^/]+\/maps/i.test(href));

        return [...new Set(links)];
    });
}

async function getDirectPlaceLink(page) {
    const currentUrl = page.url();
    if (/\/maps\/place\//i.test(currentUrl)) return currentUrl;

    return await page.evaluate(() => {
        const placeLink = [...document.querySelectorAll('a[href*="/maps/place/"]')]
            .map(item => item.href)
            .find(Boolean);

        if (placeLink) return placeLink;
        return "";
    }).catch(() => "");
}

async function scrollAllResults(page, options) {
    const scrollPanel = await page.$('div[role="feed"]')
        || await page.waitForSelector('div[role="feed"]', { timeout: options.feedTimeoutMs }).catch(() => null);

    if (!scrollPanel) {
        return { count: 0, rounds: 0, reachedEnd: false, missingFeed: true };
    }

    let previousCount = 0;
    let stableRounds = 0;
    let rounds = 0;
    let reachedEnd = false;

    while (rounds < options.maxScrollRounds) {
        rounds++;
        await page.evaluate(el => {
            el.scrollTop = el.scrollHeight;
            el.dispatchEvent(new WheelEvent("wheel", { deltaY: 2500, bubbles: true }));
        }, scrollPanel);

        await delay(options.searchDelayMs);

        const currentCount = await page.$$eval("a.hfpxzc", items => new Set(items.map(el => el.href)).size);
        reachedEnd = await page.evaluate(() => {
            const text = document.body.innerText || "";
            return text.includes("You've reached the end of the list") || text.includes("reached the end of the list");
        });

        if (currentCount > previousCount) {
            previousCount = currentCount;
            stableRounds = 0;
        } else {
            stableRounds++;
        }

        if (reachedEnd || stableRounds >= options.scrollStableRounds) break;
    }

    return { count: previousCount, rounds, reachedEnd };
}

async function collectLinksFromSearch(page, target, linkMap, options) {
    await page.goto(target.url, {
        waitUntil: "domcontentloaded",
        timeout: options.navigationTimeoutMs
    });

    const before = linkMap.size;
    let links = [];
    let scrollInfo = { count: 0, rounds: 0, reachedEnd: false };
    const feed = await page.waitForSelector('div[role="feed"], h1', { timeout: options.feedTimeoutMs })
        .then(() => page.$('div[role="feed"]'))
        .catch(() => null);

    if (feed) {
        scrollInfo = await scrollAllResults(page, options);
        links = await getVisibleResultLinks(page);
    } else {
        const directLink = await getDirectPlaceLink(page);
        links = directLink ? [directLink] : await getVisibleResultLinks(page);
    }

    for (const link of links) {
        addLinkToMap(linkMap, link, options.maxLinks);
    }

    return {
        query: target.query,
        mode: target.mode,
        areaName: target.areaName || "",
        areaIndex: target.areaIndex || 0,
        areaTotal: target.areaTotal || 0,
        found: links.length,
        added: linkMap.size - before,
        totalUnique: linkMap.size,
        rounds: scrollInfo.rounds,
        reachedEnd: scrollInfo.reachedEnd
    };
}

async function collectLinksFromSearchTargets(browser, primaryPage, searchTargets, linkMap, options, callbacks = {}) {
    const workerCount = Math.max(1, Math.min(options.searchConcurrency, searchTargets.length || 1));
    const pages = [];
    let nextTargetIndex = 0;
    let completedSearchTargets = 0;

    const getNextTarget = () => {
        if (linkLimitReached(linkMap, options)) return null;
        if (nextTargetIndex >= searchTargets.length) return null;
        return searchTargets[nextTargetIndex++];
    };

    const runWorker = async page => {
        let workerPage = page;
        while (true) {
            const target = getNextTarget();
            if (!target) break;

            try {
                if (!workerPage || workerPage.isClosed()) {
                    workerPage = await createConfiguredMapsPage(browser, options);
                    pages.push(workerPage);
                }

                const stats = await collectLinksFromSearch(workerPage, target, linkMap, options);
                completedSearchTargets++;
                callbacks.onSuccess?.(target, stats, completedSearchTargets);
            } catch (error) {
                completedSearchTargets++;
                const stats = {
                    query: target.query,
                    mode: target.mode,
                    areaName: target.areaName || "",
                    areaIndex: target.areaIndex || 0,
                    areaTotal: target.areaTotal || 0,
                    found: 0,
                    added: 0,
                    totalUnique: linkMap.size,
                    error: error.message
                };
                callbacks.onFailure?.(target, stats, completedSearchTargets);
                if (isRecoverablePuppeteerPageError(error)) {
                    await workerPage?.close().catch(() => {});
                    workerPage = null;
                }
                await delay(options.failedSearchDelayMs);
            }
        }
    };

    try {
        for (let i = 0; i < workerCount; i++) {
            const page = i === 0 ? primaryPage : await createConfiguredMapsPage(browser, options);
            pages.push(page);
        }

        await Promise.all(pages.map(page => runWorker(page)));
    } finally {
        await Promise.all([...new Set(pages.slice(1))].map(page => page.close().catch(() => {})));
    }

    return completedSearchTargets;
}

async function openPageSafely(page, url, options) {
    const attempts = Math.max(1, Math.floor(parsePositiveNumber(options.detailOpenAttemptsPerTry, 3)));
    const detailTimeoutMs = Math.min(
        Math.floor(parsePositiveNumber(options.detailNavigationTimeoutMs, options.navigationTimeoutMs)),
        Math.floor(parsePositiveNumber(options.navigationTimeoutMs, 45000))
    );

    for (let i = 0; i < attempts; i++) {
        try {
            await page.goto(url, {
                waitUntil: "domcontentloaded",
                timeout: detailTimeoutMs
            });
            await page.waitForSelector('h1, button[data-item-id="address"]', {
                timeout: Math.min(4000, Math.max(1500, Math.floor(detailTimeoutMs / 4)))
            }).catch(() => null);

            return true;
        } catch (error) {
            const waitMs = Math.max(100, Math.floor(options.failedLinkRetryDelayMs || 250));
            if (i + 1 < attempts) await delay(waitMs);
        }
    }

    return false;
}

async function configureMapsPage(page, options = {}) {
    const navigationTimeoutMs = Math.floor(parsePositiveNumber(options.navigationTimeoutMs, 60000));
    const feedTimeoutMs = Math.floor(parsePositiveNumber(options.feedTimeoutMs, 45000));

    page.setDefaultNavigationTimeout(navigationTimeoutMs);
    page.setDefaultTimeout(feedTimeoutMs);

    await page.evaluateOnNewDocument(() => {
        window.open = url => {
            if (url) window.location.href = url;
            return window;
        };
    });
    await page.setRequestInterception(true);
    page.on("request", request => {
        const type = request.resourceType();
        if (type === "image" || type === "media" || type === "font") {
            request.abort().catch(() => {});
            return;
        }

        request.continue().catch(() => {});
    });
}

async function closeExtraBrowserPages(browser, primaryPage) {
    const pages = await browser.pages().catch(() => []);
    await Promise.all(pages.map(page => {
        if (page === primaryPage || page.isClosed()) return Promise.resolve();
        return page.close().catch(() => {});
    }));
}

function keepSingleBrowserPage(browser, getPrimaryPage) {
    browser.on("targetcreated", async target => {
        if (target.type() !== "page") return;

        const primaryPage = getPrimaryPage();
        const page = await target.page().catch(() => null);
        if (!page || page === primaryPage || page.isClosed()) return;

        await page.close().catch(() => {});
    });
}

async function extractData(page) {
    return await page.evaluate(() => {
        const cleanText = value => String(value || "")
            .replace(/[\uE000-\uF8FF]/g, "")
            .replace(/\s+/g, " ")
            .trim();
        const getText = selector => cleanText(document.querySelector(selector)?.innerText || "");
        const getByDataItem = selector => {
            const element = document.querySelector(selector);
            const label = element?.getAttribute("aria-label") || element?.innerText || "";
            return cleanText(label.replace(/^[^:]+:\s*/, ""));
        };
        const getButtonByLabel = label => {
            const button = [...document.querySelectorAll("button[aria-label]")]
                .find(item => item.getAttribute("aria-label").toLowerCase().startsWith(label));
            return cleanText((button?.getAttribute("aria-label") || "").replace(/^[^:]+:\s*/, ""));
        };
        const getFirstDetail = (...keys) => {
            const normalizedKeys = keys.map(key => key.toLowerCase());
            for (const [key, value] of Object.entries(detailMap)) {
                const normalizedKey = key.toLowerCase();
                if (normalizedKeys.some(item => normalizedKey.includes(item))) return value;
            }
            return "";
        };
        const firstMatch = (values, pattern) => values.find(value => pattern.test(value)) || "";
        const unique = values => [...new Set(values.map(cleanText).filter(Boolean))];
        const normalizeDetailKey = value => cleanText(value)
            .replace(/^[^a-z0-9]+/i, "")
            .replace(/[^a-z0-9]+(.)/gi, (_, char) => char.toUpperCase())
            .replace(/^[a-z]/, char => char.toUpperCase())
            .slice(0, 60);
        const emailPattern = /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/ig;
        const visibleText = document.body?.innerText || "";
        const emails = unique([
            ...[...document.querySelectorAll('a[href^="mailto:"]')]
                .map(link => decodeURIComponent((link.getAttribute("href") || "").replace(/^mailto:/i, "").split("?")[0])),
            ...(visibleText.match(emailPattern) || [])
        ]);
        const detailEntries = [];
        const addDetail = (label, value) => {
            const cleanLabel = cleanText(label).replace(/:$/, "");
            const cleanValue = cleanText(value);
            if (!cleanLabel || !cleanValue) return;
            if (cleanValue.length > 500) return;
            if (cleanLabel.toLowerCase() === cleanValue.toLowerCase()) return;
            detailEntries.push([cleanLabel, cleanValue]);
        };

        [...document.querySelectorAll("button[aria-label], a[aria-label], div[aria-label]")]
            .forEach(element => {
                const aria = cleanText(element.getAttribute("aria-label"));
                if (!aria || aria.length > 500) return;

                const separatorIndex = aria.indexOf(":");
                if (separatorIndex > 0) {
                    addDetail(aria.slice(0, separatorIndex), aria.slice(separatorIndex + 1));
                    return;
                }

                const dataItemId = cleanText(element.getAttribute("data-item-id"));
                if (dataItemId) addDetail(dataItemId.replace(/[-_]+/g, " "), aria);
            });

        const detailMap = {};
        for (const [label, value] of detailEntries) {
            const key = normalizeDetailKey(label);
            if (!key || detailMap[key]) continue;
            detailMap[key] = value;
        }

        const allDetailValues = Object.values(detailMap);
        const categoryButton = document.querySelector('button[jsaction*="category"], button[aria-label*="category" i]');
        const reviewText = getText(".UY7F9");
        const hoursElement = document.querySelector('div[aria-label*="Hours"], div[aria-label*="hours"], div[aria-label*="Open"], div[aria-label*="Closed"]');
        const website = document.querySelector('a[data-item-id="authority"], a[aria-label*="Website" i]')?.href
            || getFirstDetail("authority", "website")
            || [...document.querySelectorAll("a[href]")]
                .map(link => link.href)
                .find(href => /^https?:\/\//i.test(href) && !/google\./i.test(href) && !/gstatic\.com/i.test(href))
            || "";
        const address = getByDataItem('button[data-item-id="address"]')
            || getButtonByLabel("address")
            || getFirstDetail("address")
            || firstMatch(allDetailValues, /\b\d{6}\b/);
        const phone = getByDataItem('button[data-item-id^="phone"]')
            || getButtonByLabel("phone")
            || getFirstDetail("phone", "telephone", "mobile", "call")
            || firstMatch(allDetailValues, /(?:\+?\d[\d\s().-]{7,}\d)/);
        const category = cleanText(categoryButton?.innerText || categoryButton?.getAttribute("aria-label") || "")
            .replace(/^category:\s*/i, "")
            || getFirstDetail("category");
        const rating = getText(".MW4etd")
            || cleanText(document.querySelector('[aria-label*="stars" i]')?.getAttribute("aria-label") || "").match(/\d+(?:\.\d+)?/)?.[0]
            || "";
        const plusCode = getByDataItem('button[data-item-id="oloc"]')
            || firstMatch(allDetailValues, /^[23456789CFGHJMPQRVWX]{4,}\+[23456789CFGHJMPQRVWX]{2,}/i);
        const status = firstMatch([
            hoursElement?.getAttribute("aria-label") || "",
            hoursElement?.innerText || "",
            ...allDetailValues
        ], /\b(open|closed|temporarily closed|permanently closed)\b/i);
        const priceRange = firstMatch(allDetailValues, /^(?:[$₹€£]{1,4}|price range)/i);

        const detailColumns = Object.fromEntries(
            Object.entries(detailMap).map(([key, value]) => [`Detail${key}`, value])
        );

        return {
            Name: getText("h1"),
            Address: address,
            Phone: phone,
            Email: emails.join(", "),
            Website: website,
            Rating: rating,
            ReviewCount: reviewText.replace(/[()]/g, ""),
            Reviews: reviewText.replace(/[()]/g, ""),
            PinCode: (address.match(/\b\d{6}\b/) || visibleText.match(/\b\d{6}\b/) || [""])[0],
            Category: category,
            OpeningHours: cleanText(hoursElement?.getAttribute("aria-label") || hoursElement?.innerText || ""),
            PlusCode: plusCode,
            Status: status,
            PriceRange: priceRange,
            BusinessDetails: Object.entries(detailMap).map(([key, value]) => `${key}: ${value}`).join(" | "),
            GoogleMapsUrl: window.location.href,
            ...detailColumns
        };
    });
}

async function extractDataWithRetry(page, retries = 3) {
    let data = null;

    for (let attempt = 0; attempt < retries; attempt++) {
        if (attempt > 0) {
            await delay(500 + (attempt * 350));
        }

        await page.waitForSelector('h1, button[data-item-id="address"], button[data-item-id^="phone"]', {
            timeout: 5000
        }).catch(() => null);

        data = await extractData(page);
        if (data.Name) return data;
    }

    return data || {};
}

async function scrapeLeads(business, city, rawOptions = {}) {
    let browser;
    let detailBrowser;
    const scrapeOptions = resolveScrapeOptions(rawOptions);
    const onProgress = typeof rawOptions.onProgress === "function" ? rawOptions.onProgress : () => {};
    const startedAt = new Date();
    const startTime = Date.now();
    const fileName = getLeadFileName(business, city);
    const filePath = getLeadFilePath(fileName);
    let latestTotalLinks = 0;
    const existingLeads = readExistingLeads(filePath);
    const cityFilteredExisting = scrapeOptions.strictCityFilter
        ? filterLeadsForCity(existingLeads, city)
        : { kept: existingLeads, rejected: [] };
    const recovered = scrapeOptions.keepDuplicateLeads
        ? collectLeadsWithDuplicates(cityFilteredExisting.kept)
        : mergeUniqueLeads(cityFilteredExisting.kept);
    const results = recovered.results;
    const resumedLeadCount = results.length;
    const existingDetailLinkKeys = new Set(
        results
            .map(lead => normalizeMapsLinkKey(lead.GoogleMapsUrl))
            .filter(Boolean)
    );
    let rejectedCityCount = cityFilteredExisting.rejected.length;
    const seenBusinessKeys = recovered.seenBusinessKeys;
    const resultIndexByBusinessKey = new Map(
        results
            .map((lead, index) => [getBusinessKey(lead), index])
            .filter(([key]) => key)
    );
    const reportProgress = (progress = {}) => onProgress({
        fileName,
        leadCount: results.length,
        totalLinks: latestTotalLinks,
        ...progress
    });

    activeScrapeState = { results, filePath, context: { city } };
    reportProgress({
        phase: "starting",
        message: resumedLeadCount
            ? `Resuming from ${resumedLeadCount} saved leads.`
            : "Starting scraper and checking saved leads."
    });
    if (cityFilteredExisting.rejected.length) {
        saveLeadProgress(results, filePath, { city });
    }

    const database = readDatabase();
    const recoverySave = upsertLeadsInDatabase(database, results, { business, city, sourceFile: fileName });
    if (recoverySave.changed) writeDatabase(database);
    saveLeadProgress(results, filePath, { city });

    try {
        let cityCenter = null;
        let areaCenters = new Map();
        let pinCodeAreas = [];
        let page = null;
        const streamPinCodeRange = shouldStreamPinCodeRangeScrape(city, scrapeOptions);

        if (scrapeOptions.usePinCodeCoverage) {
            reportProgress({ phase: "pincodes", message: `Finding pincode areas for ${city}.` });
            if (streamPinCodeRange) {
                reportProgress({
                    phase: "pincodes",
                    message: `Rajasthan range mode: will verify each pincode and scrape it immediately when registered.`,
                    pinCodeCount: 0,
                    pinCodeAreaCount: 0
                });
            } else {
                if (scrapeOptions.requirePinCodeCountBeforeScrape && getStatePinCodeRangeScan(city)) {
                    reportProgress({
                        phase: "pincodes",
                        message: `Count-before-scrape mode is enabled, so all Rajasthan pincode candidates will be verified before scraping starts.`,
                        pinCodeCount: 0,
                        pinCodeAreaCount: 0
                    });
                }
                try {
                    scrapeOptions.onPinCodeDiscoveryProgress = progress => reportProgress({
                        phase: "pincodes",
                        ...progress
                    });
                    pinCodeAreas = await fetchPinCodeAreasForCity(city, scrapeOptions);
                    const discoveredPinCodeCount = countUniquePinCodes(pinCodeAreas);
                    reportProgress({
                        phase: "pincodes",
                        message: pinCodeAreas.length
                            ? `Found ${discoveredPinCodeCount} unique pincodes in ${city}. Preparing searches before scraping leads.`
                            : scrapeOptions.pinCodeOnly
                                ? `No unique pincodes found for ${city}.`
                                : `No unique pincodes found for ${city}; continuing with Google Maps city coverage.`,
                        pinCodeCount: discoveredPinCodeCount,
                        pinCodeAreaCount: pinCodeAreas.length
                    });
                } catch (error) {
                    console.warn(`[pincodes] Could not fetch pincode areas for ${city}: ${error.message}`);
                    if (scrapeOptions.pinCodeOnly) {
                        throw new Error(`Could not fetch pincode areas for ${city}: ${error.message}`);
                    }
                    pinCodeAreas = [];
                    reportProgress({
                        phase: "pincodes",
                        message: `Could not fetch unique pincodes for ${city}; continuing with Google Maps city coverage.`,
                        pinCodeCount: 0,
                        pinCodeAreaCount: 0
                    });
                }
            }
            if (scrapeOptions.pinCodeOnly && !pinCodeAreas.length && !streamPinCodeRange) {
                throw new Error(`No pincode areas found for ${city}. Add manual pincodes or use a more specific city name.`);
            }
        } else {
            reportProgress({
                phase: "areas",
                message: `Using Google Maps area-wise coverage for ${city}.`,
                pinCodeCount: 0,
                pinCodeAreaCount: 0
            });
        }

        reportProgress({ phase: "browser", message: "Opening Google Maps browser." });
        const mapsBrowser = await openMapsSearchBrowser(scrapeOptions);
        browser = mapsBrowser.browser;
        page = mapsBrowser.page;

        if (!scrapeOptions.pinCodeOnly) {
            try {
                cityCenter = await resolveCityCenter(page, city, scrapeOptions);
            } catch (error) {
                console.warn(`Could not resolve map center for ${city}: ${error.message}`);
            }

            if (!cityCenter) {
                cityCenter = getKnownCityCenter(city);
                if (cityCenter) {
                    reportProgress({
                        phase: "areas",
                        message: `Using saved map center for ${city} to build max area-wise coverage.`
                    });
                }
            }
        }

        const linkMap = new Map();
        const searchTargets = buildSearchTargets(business, city, cityCenter, scrapeOptions, areaCenters, pinCodeAreas);
        const areaTargetCount = searchTargets.filter(target => target.mode === "area").length;
        const pinCodeTargetCount = searchTargets.filter(target => target.mode === "pincode").length;
        const coveredCityAreas = uniqueValues(searchTargets
            .filter(target => target.mode === "area")
            .map(target => target.areaName));
        const coveredPinCodes = uniqueValues(searchTargets
            .filter(target => target.mode === "pincode")
            .map(target => target.pinCode));
        const coveredPinCodeAreas = uniqueValues(searchTargets
            .filter(target => target.mode === "pincode")
            .map(target => `${target.pinCode} ${target.areaName || ""}`));
        const searchedQueries = [];
        const searchStats = [];
        const scrapeStats = {
            cityAreaCount: coveredCityAreas.length,
            areaTargetCount,
            pinCodeCount: coveredPinCodes.length,
            pinCodeAreaCount: coveredPinCodeAreas.length,
            pinCodeTargetCount,
            areaCentersResolved: areaCenters.size,
            keepDuplicateLeads: scrapeOptions.keepDuplicateLeads,
            openedLinks: 0,
            failedOpen: 0,
            failedOpenRetries: 0,
            finalFailedLinks: 0,
            saved: 0,
            duplicateSkipped: 0,
            outsideCitySkipped: 0,
            categorySkipped: 0,
            noNameSkipped: 0,
            includedNearby: 0
        };
        scrapeStats.checkpointSkipped = 0;
        scrapeStats.resumedFromSavedLinks = existingDetailLinkKeys.size;
        console.log(`[scrape] max coverage settings: mode=${scrapeOptions.mode}, center=${cityCenter ? `${cityCenter.lat},${cityCenter.lng}` : "missing"}, radiusKm=${scrapeOptions.areaCoverageRadiusKm}, stepKm=${scrapeOptions.areaCoverageStepKm}, areaCoverageCount=${scrapeOptions.areaCoverageCount}, maxSearchTargets=${scrapeOptions.maxSearchTargets}, maxLinks=${scrapeOptions.maxLinks}, areaTargets=${areaTargetCount}, totalTargets=${searchTargets.length}`);
        reportProgress({
            phase: "targets",
            message: streamPinCodeRange
                ? `Prepared Rajasthan streaming mode: verify one pincode, scrape it, save leads, then continue to the next candidate.`
                : !cityCenter && scrapeOptions.mode === "max"
                ? `Could not resolve ${city} map center, so only ${searchTargets.length} fallback searches were prepared. Try a more specific city name, for example "${city} Rajasthan".`
                : coveredPinCodes.length
                ? `Prepared ${searchTargets.length} searches across ${coveredPinCodeAreas.length} pincode areas (${coveredPinCodes.length} pincodes) plus ${areaTargetCount} Google Maps area searches.`
                : `Prepared ${searchTargets.length} searches from city centre outward across ${coveredCityAreas.length || areaTargetCount} city areas.`,
            searchTargetCount: searchTargets.length,
            areaTargetCount,
            cityAreaCount: coveredCityAreas.length,
            pinCodeCount: coveredPinCodes.length,
            pinCodeAreaCount: coveredPinCodeAreas.length,
            pinCodeTargetCount
        });

        if (!browser || !page) {
            const mapsBrowser = await openMapsSearchBrowser(scrapeOptions);
            browser = mapsBrowser.browser;
            page = mapsBrowser.page;
        }

        const pendingDbLeads = [];
        let lastSaveAt = Date.now();
        const flushProgress = (force = false) => {
            if (!force && !shouldFlushScrapeProgress(lastSaveAt, pendingDbLeads.length)) return;
            if (!pendingDbLeads.length && !force) return;

            if (pendingDbLeads.length) {
                const database = readDatabase();
                const saveResult = upsertLeadsInDatabase(database, pendingDbLeads, {
                    business,
                    city,
                    sourceFile: fileName,
                    allowDuplicates: scrapeOptions.keepDuplicateLeads
                });
                if (saveResult.changed) writeDatabase(database);
                pendingDbLeads.length = 0;
            }

            saveLeadProgress(results, filePath, { city });
            lastSaveAt = Date.now();
        };

        const launchDetailBrowser = async () => await puppeteer.launch(getBrowserLaunchOptions(scrapeOptions, {
            headless: true,
            defaultViewport: { width: 1366, height: 900 }
        }));
        const createDetailPage = async () => {
            if (!isBrowserConnected(detailBrowser)) {
                await closeBrowserQuietly(detailBrowser, "detail-browser");
                detailBrowser = await launchDetailBrowser();
            }

            try {
                return await createConfiguredMapsPage(detailBrowser, scrapeOptions);
            } catch (error) {
                if (!isRecoverablePuppeteerPageError(error)) throw error;

                console.warn(`[detail-browser] Restarting after browser connection error: ${error.message}`);
                await closeBrowserQuietly(detailBrowser, "detail-browser");
                detailBrowser = await launchDetailBrowser();
                return await createConfiguredMapsPage(detailBrowser, scrapeOptions);
            }
        };

        detailBrowser = await launchDetailBrowser();

        let processedLinks = 0;
        let totalDetailLinks = 0;
        const maxFailedLinkRetries = Math.max(0, Math.floor(parseNonNegativeNumber(scrapeOptions.failedLinkRetries, 0)));
        const retryLinkLater = task => {
            task.attempts++;
            scrapeStats.failedOpenRetries++;
            task.queue.push(task);
        };
        const completeLink = (message, context = {}) => {
            processedLinks++;
            reportProgress({
                phase: "detail",
                message,
                processedLinks,
                totalLinks: latestTotalLinks,
                currentPinCode: context.pinCode || "",
                currentAreaName: context.areaName || "",
                currentPinCodeIndex: context.pinCodeIndex || 0,
                currentPinCodeTotal: context.pinCodeTotal || 0,
                currentPinCodeLeads: context.pinCodeLeads || 0,
                failedOpenRetries: scrapeStats.failedOpenRetries,
                finalFailedLinks: scrapeStats.finalFailedLinks
            });
        };
        const processDetailBatch = async (links, context = {}) => {
            const linkTasks = links.map(link => ({ link, attempts: 0, queue: null }));
            linkTasks.forEach(task => {
                task.queue = linkTasks;
            });
            let nextLinkIndex = 0;
            let pinCodeLeads = 0;
            const batchProcessedStart = processedLinks;
            totalDetailLinks += links.length;

            if (!links.length) {
                reportProgress({
                    phase: "detail",
                    message: context.pinCode
                        ? `No new listing pages found for pincode ${context.pinCode}.`
                        : "No new listing pages found for this batch.",
                    currentPinCode: context.pinCode || "",
                    currentAreaName: context.areaName || "",
                    currentPinCodeIndex: context.pinCodeIndex || 0,
                    currentPinCodeTotal: context.pinCodeTotal || 0,
                    currentPinCodeLeads: 0,
                    processedLinks,
                    totalLinks: latestTotalLinks
                });
                return 0;
            }

            reportProgress({
                phase: "detail",
                message: context.pinCode
                    ? `Opening ${links.length} listings for pincode ${context.pinCode}.`
                    : `Opening ${links.length} listing pages to extract phone, website, and address.`,
                currentPinCode: context.pinCode || "",
                currentAreaName: context.areaName || "",
                currentPinCodeIndex: context.pinCodeIndex || 0,
                currentPinCodeTotal: context.pinCodeTotal || 0,
                currentPinCodeLeads: pinCodeLeads,
                processedLinks,
                totalLinks: latestTotalLinks
            });

            const processLink = async initialDetailPage => {
            let detailPage = initialDetailPage;
            while (nextLinkIndex < linkTasks.length) {
                const task = linkTasks[nextLinkIndex++];
                const link = task.link;
                if (!detailPage || detailPage.isClosed()) {
                    detailPage = await createDetailPage();
                    detailPages.push(detailPage);
                }
                const loaded = await openPageSafely(detailPage, link, scrapeOptions);
                if (!loaded) {
                    if (detailPage.isClosed()) {
                        detailPage = null;
                    }
                    if (task.attempts < maxFailedLinkRetries) {
                        retryLinkLater(task);
                        reportProgress({
                            phase: "detail",
                            message: `Retrying slow listing ${task.attempts}/${maxFailedLinkRetries}. Processed ${processedLinks}/${totalDetailLinks}.`,
                            processedLinks,
                            totalLinks: latestTotalLinks,
                            currentPinCode: context.pinCode || "",
                            currentAreaName: context.areaName || "",
                            currentPinCodeIndex: context.pinCodeIndex || 0,
                            currentPinCodeTotal: context.pinCodeTotal || 0,
                            currentPinCodeLeads: pinCodeLeads,
                            failedOpenRetries: scrapeStats.failedOpenRetries,
                            finalFailedLinks: scrapeStats.finalFailedLinks
                        });
                        await delay(scrapeOptions.failedLinkRetryDelayMs);
                        continue;
                    }

                    scrapeStats.failedOpen++;
                    scrapeStats.finalFailedLinks++;
                    completeLink(`Processed ${processedLinks + 1}/${totalDetailLinks} listing pages.`, { ...context, pinCodeLeads });
                    continue;
                }
                scrapeStats.openedLinks++;

                try {
                    await delay(scrapeOptions.detailDelayMs);
                    const data = await extractDataWithRetry(detailPage);
                    data.Email = data.Email || "";
                    if (scrapeOptions.fetchWebsiteEmails) {
                        await enrichLeadWithPublicWebsiteEmail(data, scrapeOptions);
                    }
                    data.City = data.City || city;
                    const businessKey = getBusinessKey(data);

                    if (!data.Name) {
                        scrapeStats.noNameSkipped++;
                        completeLink(`Processed ${processedLinks + 1}/${totalDetailLinks} listing pages.`, { ...context, pinCodeLeads });
                        continue;
                    }

                    if (scrapeOptions.strictCategoryFilter && !categoryMatchesRequestedCategory(data.Category, business)) {
                        scrapeStats.categorySkipped++;
                        console.log(`[scrape] skipped category mismatch for ${data.Name}: expected "${business}", got "${data.Category || "no category"}"`);
                        completeLink(`Processed ${processedLinks + 1}/${totalDetailLinks} listing pages.`, { ...context, pinCodeLeads });
                        continue;
                    }

                    if (!shouldKeepLeadForCity(data, city, scrapeOptions)) {
                        scrapeStats.outsideCitySkipped++;
                        rejectedCityCount++;
                        console.log(`[scrape] skipped outside ${city}: ${data.Name} (${data.Address || "no address"})`);
                        completeLink(`Processed ${processedLinks + 1}/${totalDetailLinks} listing pages.`, { ...context, pinCodeLeads });
                        continue;
                    }

                    if (!isLeadInRequestedCity(data, city)) {
                        scrapeStats.includedNearby++;
                    }

                    if (!scrapeOptions.keepDuplicateLeads && seenBusinessKeys.has(businessKey)) {
                        const index = resultIndexByBusinessKey.get(businessKey);
                        if (index !== undefined) {
                            const merge = mergeLeadFields(results[index], data);
                            if (merge.changed) {
                                results[index] = merge.merged;
                                pendingDbLeads.push(merge.merged);
                                flushProgress(true);
                            }
                        }

                        scrapeStats.duplicateSkipped++;
                        completeLink(`Processed ${processedLinks + 1}/${totalDetailLinks} listing pages.`, { ...context, pinCodeLeads });
                        continue;
                    }

                    if (context.pinCode && !data.PinCode) data.PinCode = getLeadPinCode(data) || context.pinCode;
                    if (businessKey) seenBusinessKeys.add(businessKey);
                    results.push(data);
                    if (businessKey) resultIndexByBusinessKey.set(businessKey, results.length - 1);
                    pendingDbLeads.push(data);
                    scrapeStats.saved++;
                    pinCodeLeads++;
                    flushProgress(true);
                    console.log(`[scrape] saved ${results.length} leads: ${data.Name}`);
                    completeLink(context.pinCode
                        ? `Pincode ${context.pinCode}: saved ${pinCodeLeads} leads so far.`
                        : `Saved ${results.length} leads. Processed ${processedLinks + 1}/${totalDetailLinks} listing pages.`,
                        { ...context, pinCodeLeads });
                } catch (error) {
                    if (isRecoverablePuppeteerPageError(error)) {
                        await detailPage?.close().catch(() => {});
                        detailPage = null;
                    }
                    if (task.attempts < maxFailedLinkRetries) {
                        retryLinkLater(task);
                        reportProgress({
                            phase: "detail",
                            message: `Retrying listing after extraction error ${task.attempts}/${maxFailedLinkRetries}. Processed ${processedLinks}/${totalDetailLinks}.`,
                            processedLinks,
                            totalLinks: latestTotalLinks,
                            currentPinCode: context.pinCode || "",
                            currentAreaName: context.areaName || "",
                            currentPinCodeIndex: context.pinCodeIndex || 0,
                            currentPinCodeTotal: context.pinCodeTotal || 0,
                            currentPinCodeLeads: pinCodeLeads,
                            failedOpenRetries: scrapeStats.failedOpenRetries,
                            finalFailedLinks: scrapeStats.finalFailedLinks
                        });
                        await delay(scrapeOptions.failedLinkRetryDelayMs);
                        continue;
                    }

                    scrapeStats.failedOpen++;
                    scrapeStats.finalFailedLinks++;
                    completeLink(`Processed ${processedLinks + 1}/${totalDetailLinks} listing pages.`, { ...context, pinCodeLeads });
                    await delay(700);
                }
            }
            };

            const detailWorkerCount = Math.max(1, Math.min(scrapeOptions.detailConcurrency, links.length || 1));
            const detailPages = [];
            try {
                for (let i = 0; i < detailWorkerCount; i++) {
                    const detailPage = await createDetailPage();
                    detailPages.push(detailPage);
                }

                await Promise.all(detailPages.map(detailPage => processLink(detailPage)));
            } catch (error) {
                if (!isRecoverablePuppeteerPageError(error)) throw error;

                const skippedLinks = Math.max(0, links.length - (processedLinks - batchProcessedStart));
                scrapeStats.failedOpen += skippedLinks;
                scrapeStats.finalFailedLinks += skippedLinks;
                console.warn(`[detail-browser] Skipping remaining detail links after browser disconnect: ${error.message}`);
                reportProgress({
                    phase: "detail",
                    message: `Chrome disconnected while opening listings; saved collected leads and skipped ${skippedLinks} remaining links.`,
                    processedLinks,
                    totalLinks: latestTotalLinks,
                    currentPinCode: context.pinCode || "",
                    currentAreaName: context.areaName || "",
                    currentPinCodeIndex: context.pinCodeIndex || 0,
                    currentPinCodeTotal: context.pinCodeTotal || 0,
                    currentPinCodeLeads: pinCodeLeads,
                    failedOpenRetries: scrapeStats.failedOpenRetries,
                    finalFailedLinks: scrapeStats.finalFailedLinks
                });
            } finally {
                await Promise.all([...new Set(detailPages)].map(detailPage => detailPage.close().catch(() => {})));
            }

            flushProgress(true);
            return pinCodeLeads;
        };

        let completedSearchTargets = 0;
        const seenDetailLinks = new Set(existingDetailLinkKeys);
        const getNewLinksFromBatch = batchMap => {
            const links = [];
            for (const [key, link] of batchMap) {
                if (!linkMap.has(key)) linkMap.set(key, link);
                if (seenDetailLinks.has(key)) {
                    if (existingDetailLinkKeys.has(key)) scrapeStats.checkpointSkipped++;
                    continue;
                }
                seenDetailLinks.add(key);
                links.push(link);
            }
            latestTotalLinks = linkMap.size;
            return links;
        };
        const collectAndProcessProductiveTargets = async (targets, context = {}) => {
            let productiveAreaSearches = 0;
            let emptyAreaSearches = 0;

            for (let targetIndex = 0; targetIndex < targets.length; targetIndex++) {
                if (linkLimitReached(linkMap, scrapeOptions)) break;

                const target = targets[targetIndex];
                const targetMap = new Map();
                const completedBefore = completedSearchTargets;
                await collectLinksFromSearchTargets(browser, page, [target], targetMap, scrapeOptions, {
                    onSuccess: (currentTarget, stats, completedCount) => {
                        searchedQueries.push(currentTarget.query);
                        searchStats.push(stats);
                        completedSearchTargets = completedBefore + completedCount;
                        latestTotalLinks = linkMap.size + targetMap.size;
                        if (stats.added > 0) {
                            productiveAreaSearches++;
                        } else {
                            emptyAreaSearches++;
                        }
                        console.log(`[scrape] ${currentTarget.mode}: ${currentTarget.query} -> ${stats.found} links, +${stats.added} new (${latestTotalLinks} total)`);
                        reportProgress({
                            phase: "maps-search",
                            message: stats.added > 0
                                ? `Productive area ${targetIndex + 1}/${targets.length}: found ${stats.found}, added ${stats.added}; scraping these leads now.`
                                : `Skipped empty area ${targetIndex + 1}/${targets.length}: no new leads found.`,
                            currentQuery: currentTarget.query,
                            completedSearchTargets,
                            searchTargetCount: searchTargets.length,
                            totalLinks: latestTotalLinks,
                            productiveAreaSearches,
                            emptyAreaSearches,
                            ...context
                        });
                    },
                    onFailure: (currentTarget, stats, completedCount) => {
                        searchStats.push(stats);
                        completedSearchTargets = completedBefore + completedCount;
                        emptyAreaSearches++;
                        reportProgress({
                            phase: "maps-search",
                            message: `Area search ${targetIndex + 1}/${targets.length} failed and was skipped.`,
                            currentQuery: currentTarget.query,
                            completedSearchTargets,
                            searchTargetCount: searchTargets.length,
                            productiveAreaSearches,
                            emptyAreaSearches,
                            ...context
                        });
                    }
                });

                const productiveLinks = getNewLinksFromBatch(targetMap);
                if (productiveLinks.length) {
                    await processDetailBatch(productiveLinks, {
                        ...context,
                        areaName: target.areaName || context.areaName || ""
                    });
                }
            }

            scrapeStats.productiveAreaSearches = (scrapeStats.productiveAreaSearches || 0) + productiveAreaSearches;
            scrapeStats.emptyAreaSearches = (scrapeStats.emptyAreaSearches || 0) + emptyAreaSearches;
        };

        const scrapePinCodeGroup = async (group, groupIndex, groupTotal, totalSearchTargetCount = searchTargets.length) => {
            let savedForPinCode = 0;
            reportProgress({
                phase: "maps-search",
                message: `${group.areaName} ${group.pinCode} (${groupIndex + 1}/${groupTotal}): collecting listings.`,
                currentPinCode: group.pinCode,
                currentAreaName: group.areaName,
                currentPinCodeIndex: groupIndex + 1,
                currentPinCodeTotal: groupTotal,
                completedSearchTargets,
                searchTargetCount: totalSearchTargetCount,
                pinCodeAreaCount: groupTotal
            });

            for (let targetIndex = 0; targetIndex < group.targets.length; targetIndex++) {
                const target = group.targets[targetIndex];
                const targetMap = new Map();
                const completedBefore = completedSearchTargets;

                await collectLinksFromSearchTargets(browser, page, [target], targetMap, {
                    ...scrapeOptions,
                    maxLinks: 0,
                    searchConcurrency: 1
                }, {
                    onSuccess: (currentTarget, stats, completedCount) => {
                        searchedQueries.push(currentTarget.query);
                        searchStats.push(stats);
                        completedSearchTargets = completedBefore + completedCount;
                        latestTotalLinks = linkMap.size + targetMap.size;
                        console.log(`[scrape] ${currentTarget.mode}: ${currentTarget.query} -> ${stats.found} links, +${stats.added} new (${latestTotalLinks} total)`);
                        reportProgress({
                            phase: "maps-search",
                            message: `${group.areaName} ${group.pinCode}: search ${targetIndex + 1}/${group.targets.length} found ${stats.found}, added ${stats.added}; saving these leads now.`,
                            currentQuery: currentTarget.query,
                            currentPinCode: group.pinCode,
                            currentAreaName: group.areaName,
                            currentPinCodeIndex: groupIndex + 1,
                            currentPinCodeTotal: groupTotal,
                            completedSearchTargets,
                            searchTargetCount: totalSearchTargetCount,
                            totalLinks: latestTotalLinks
                        });
                    },
                    onFailure: (currentTarget, stats, completedCount) => {
                        searchStats.push(stats);
                        completedSearchTargets = completedBefore + completedCount;
                        reportProgress({
                            phase: "maps-search",
                            message: `${group.areaName} ${group.pinCode}: search ${targetIndex + 1}/${group.targets.length} failed and was skipped.`,
                            currentQuery: currentTarget.query,
                            currentPinCode: group.pinCode,
                            currentAreaName: group.areaName,
                            currentPinCodeIndex: groupIndex + 1,
                            currentPinCodeTotal: groupTotal,
                            completedSearchTargets,
                            searchTargetCount: totalSearchTargetCount
                        });
                    }
                });

                const targetLinks = getNewLinksFromBatch(targetMap);
                savedForPinCode += await processDetailBatch(targetLinks, {
                    pinCode: group.pinCode,
                    areaName: group.areaName,
                    pinCodeIndex: groupIndex + 1,
                    pinCodeTotal: groupTotal
                });
                flushProgress(true);
            }

            flushProgress(true);
            reportProgress({
                phase: "pincodes",
                message: `Completed pincode ${group.pinCode}; saved ${savedForPinCode} new leads. Moving to the next pincode.`,
                currentPinCode: group.pinCode,
                currentAreaName: group.areaName,
                currentPinCodeIndex: groupIndex + 1,
                currentPinCodeTotal: groupTotal,
                currentPinCodeLeads: savedForPinCode,
                completedSearchTargets,
                searchTargetCount: totalSearchTargetCount,
                totalLinks: latestTotalLinks,
                pinCodeAreaCount: groupTotal
            });
        };

        const verifyAndScrapePinCodeRange = async () => {
            const scan = getStatePinCodeRangeScan(city);
            if (!scan) return;

            const stateKey = normalizeIdentity(city);
            const totalCandidates = scan.end - scan.start + 1;
            const verifiedAreas = [];
            const failedPins = [];
            let registeredCount = 0;

                reportProgress({
                    phase: "pincodes",
                    message: `Verifying Rajasthan pincodes one by one; registered pincodes will be scraped immediately.`,
                    checkedPinCodeCandidates: 0,
                    totalPinCodeCandidates: totalCandidates,
                    pinCodeCount: 0,
                    pinCodeAreaCount: 0
                });

            for (let code = scan.start; code <= scan.end; code++) {
                const pinCode = String(code).padStart(6, "0");
                const checked = code - scan.start + 1;
                let stateRows = [];

                try {
                    const rows = await requestPostalRowsForPinCode(pinCode, scrapeOptions);
                    stateRows = rows.filter(row => normalizeIdentity(row?.State) === stateKey);
                } catch (error) {
                    failedPins.push(`${pinCode}: ${error.message}`);
                    scrapeStats.failedPinCodeLookups = failedPins.length;
                    if (failedPins.length <= 10 || checked % 100 === 0) {
                        console.warn(`[pincodes] Could not verify ${pinCode}; continuing with remaining pincodes. ${error.message}`);
                    }
                    if (checked % 100 === 0 || code === scan.end) {
                        reportProgress({
                            phase: "pincodes",
                            message: `Could not verify ${failedPins.length} pincode candidates so far; continuing with remaining pincodes and scraping every verified pincode.`,
                            checkedPinCodeCandidates: checked,
                            totalPinCodeCandidates: totalCandidates,
                            failedPinCodeCount: failedPins.length,
                            pinCodeCount: registeredCount,
                            pinCodeAreaCount: registeredCount
                        });
                    }
                    if (scrapeOptions.pinCodeRangeLookupDelayMs > 0) await delay(scrapeOptions.pinCodeRangeLookupDelayMs);
                    continue;
                }

                if (!stateRows.length) {
                    if (checked % 500 === 0 || code === scan.end) {
                        reportProgress({
                            phase: "pincodes",
                            message: `Verified ${checked}/${totalCandidates} Rajasthan pincode candidates; found ${registeredCount} unique pincodes.`,
                            checkedPinCodeCandidates: checked,
                            totalPinCodeCandidates: totalCandidates,
                            pinCodeCount: registeredCount,
                            pinCodeAreaCount: registeredCount
                        });
                    }
                    if (scrapeOptions.pinCodeRangeLookupDelayMs > 0) await delay(scrapeOptions.pinCodeRangeLookupDelayMs);
                    continue;
                }

                const [area] = mergeAreasByPinCode(stateRows.map(row => postalPinCodeToArea(row, city)).filter(Boolean));
                if (!area) continue;

                registeredCount++;
                verifiedAreas.push(area);
                coveredPinCodes.push(area.pinCode);
                coveredPinCodeAreas.push(`${area.pinCode} ${area.areaName || ""}`);
                scrapeStats.pinCodeCount = uniqueValues(coveredPinCodes).length;
                scrapeStats.pinCodeAreaCount = uniqueValues(coveredPinCodeAreas).length;
                writeCachedPinCodeAreas(city, mergeAreasByPinCode(verifiedAreas));

                const targets = buildPinCodeSearchTargets(business, city, [area], scrapeOptions);
                scrapeStats.pinCodeTargetCount += targets.length;
                const group = {
                    pinCode: area.pinCode,
                    areaName: area.areaName || `Pincode ${area.pinCode}`,
                    targets
                };

                reportProgress({
                    phase: "pincodes",
                    message: `Registered pincode ${area.pinCode} found (${registeredCount}); scraping it before continuing verification.`,
                    checkedPinCodeCandidates: checked,
                    totalPinCodeCandidates: totalCandidates,
                    currentPinCode: area.pinCode,
                    currentAreaName: area.areaName,
                    pinCodeCount: registeredCount,
                    pinCodeAreaCount: registeredCount
                });

                await scrapePinCodeGroup(group, registeredCount - 1, registeredCount, completedSearchTargets + targets.length);

                if (scrapeOptions.pinCodeRangeLookupDelayMs > 0) await delay(scrapeOptions.pinCodeRangeLookupDelayMs);
            }

            if (failedPins.length) {
                scrapeStats.failedPinCodeLookups = failedPins.length;
                console.warn(`[pincodes] Finished with ${failedPins.length} failed pincode verifications; scraped ${registeredCount} verified pincodes.`);
                reportProgress({
                    phase: "pincodes",
                    message: `Finished pincode verification with ${failedPins.length} lookup failures; scraped ${registeredCount} verified pincodes.`,
                    checkedPinCodeCandidates: totalCandidates,
                    totalPinCodeCandidates: totalCandidates,
                    failedPinCodeCount: failedPins.length,
                    pinCodeCount: registeredCount,
                    pinCodeAreaCount: registeredCount
                });
            }
        };

        const pincodeTargets = searchTargets.filter(target => target.mode === "pincode" && target.pinCode);
        if (streamPinCodeRange) {
            await verifyAndScrapePinCodeRange();
        } else if (pincodeTargets.length) {
            const pinCodeGroups = [];
            const pinCodeGroupMap = new Map();
            for (const target of pincodeTargets) {
                const groupKey = target.pinCode;
                if (!pinCodeGroupMap.has(groupKey)) {
                    const group = {
                        pinCode: target.pinCode,
                        areaName: target.areaName || `Pincode ${target.pinCode}`,
                        targets: []
                    };
                    pinCodeGroupMap.set(groupKey, group);
                    pinCodeGroups.push(group);
                }
                pinCodeGroupMap.get(groupKey).targets.push(target);
            }

            reportProgress({
                phase: "maps-search",
                message: `Starting pincode scraping across ${pinCodeGroups.length} listed areas; ${areaTargetCount} extra Google Maps area searches are queued after pincodes.`,
                searchTargetCount: searchTargets.length,
                pinCodeAreaCount: pinCodeGroups.length,
                completedSearchTargets
            });

            for (let groupIndex = 0; groupIndex < pinCodeGroups.length; groupIndex++) {
                const group = pinCodeGroups[groupIndex];
                await scrapePinCodeGroup(group, groupIndex, pinCodeGroups.length);
            }

            const remainingTargets = searchTargets.filter(target => target.mode !== "pincode");
            if (remainingTargets.length && !linkLimitReached(linkMap, scrapeOptions)) {
                reportProgress({
                    phase: "maps-search",
                    message: `Checking ${remainingTargets.length} extra city-wide searches and scraping only productive areas.`,
                    completedSearchTargets,
                    searchTargetCount: searchTargets.length
                });
                await collectAndProcessProductiveTargets(remainingTargets);
            }
        } else {
            reportProgress({
                phase: "maps-search",
                message: `Checking ${searchTargets.length} Google Maps searches and scraping only areas that add leads.`,
                searchTargetCount: searchTargets.length,
                completedSearchTargets
            });
            await collectAndProcessProductiveTargets(searchTargets);
        }

        flushProgress(true);

        const durationMs = Date.now() - startTime;
        recordSearchInDatabase({
            business,
            city,
            fileName,
            totalLeads: results.length,
            totalLinks: latestTotalLinks,
            durationMs,
            startedAt: startedAt.toISOString(),
            finishedAt: new Date().toISOString(),
            scrapeMode: scrapeOptions.mode,
            searchTargetCount: Math.max(searchTargets.length, completedSearchTargets),
            cityAreas: uniqueValues(coveredCityAreas),
            pinCodes: uniqueValues(coveredPinCodes),
            pinCodeAreas: uniqueValues(coveredPinCodeAreas),
            areaTargetCount,
            pinCodeTargetCount: scrapeStats.pinCodeTargetCount,
            scrapeStats
        });

        return {
            fileName,
            results,
            totalLinks: latestTotalLinks,
            resumedLeads: resumedLeadCount,
            durationMs,
            durationLabel: formatDuration(durationMs),
            averageMsPerLead: results.length ? Math.round(durationMs / results.length) : 0,
            startedAt: startedAt.toISOString(),
            finishedAt: new Date().toISOString(),
            searchedQueries,
            searchStats,
            searchTargetCount: Math.max(searchTargets.length, completedSearchTargets),
            cityAreas: uniqueValues(coveredCityAreas),
            pinCodes: uniqueValues(coveredPinCodes),
            pinCodeAreas: uniqueValues(coveredPinCodeAreas),
            areaTargetCount,
            pinCodeTargetCount: scrapeStats.pinCodeTargetCount,
            scrapeMode: scrapeOptions.mode,
            cityCenter,
            rejectedCityCount,
            scrapeStats
        };
    } finally {
        flushActiveScrape();
        activeScrapeState = null;
        await closeBrowserQuietly(detailBrowser, "detail-browser");
        await closeBrowserQuietly(browser, "maps-browser");
    }
}

async function handleRequest(req, res) {
    const url = new URL(req.url, `http://${req.headers.host}`);

    if (url.pathname === "/" || url.pathname === "/index.html") {
        serveStaticFile(res, "/index.html");
        return;
    }

    if (url.pathname === "/dashboard" || url.pathname === "/dashboard.html") {
        serveStaticFile(res, "/dashboard.html");
        return;
    }

    if (url.pathname === "/leads" || url.pathname === "/leads.html") {
        serveStaticFile(res, "/leads.html");
        return;
    }

    if (url.pathname === "/profile" || url.pathname === "/profile.html") {
        serveStaticFile(res, "/profile.html");
        return;
    }

    if (url.pathname === "/settings" || url.pathname === "/settings.html") {
        serveStaticFile(res, "/settings.html");
        return;
    }

    if (url.pathname === "/saved-leads" || url.pathname === "/saved-leads.html") {
        serveStaticFile(res, "/saved-leads.html");
        return;
    }

    if (url.pathname === "/styles.css" || url.pathname === "/app.js" || url.pathname === "/dashboard.js") {
        serveStaticFile(res, url.pathname);
        return;
    }

    if (url.pathname === "/api/files") {
        sendJson(res, 200, { files: listLeadFiles(), database: getDatabaseSummary() });
        return;
    }

    if (url.pathname === "/api/database") {
        sendJson(res, 200, getDatabaseSummary());
        return;
    }

    if (url.pathname === "/api/database-backup") {
        const database = readDatabase();
        const body = JSON.stringify(database, null, 2);
        res.writeHead(200, {
            "Content-Type": "application/json; charset=utf-8",
            "Content-Length": Buffer.byteLength(body),
            "Content-Disposition": `attachment; filename="lead-scraper-backup-${Date.now()}.json"`
        });
        res.end(body);
        return;
    }

    if (url.pathname === "/api/database-restore") {
        if (req.method !== "POST") {
            sendJson(res, 405, { error: "POST is required." });
            return;
        }

        try {
            const body = await readRequestBody(req);
            const database = JSON.parse(body);
            if (!database || !Array.isArray(database.leads) || !Array.isArray(database.searches)) {
                sendJson(res, 400, { error: "Backup file must contain leads and searches arrays." });
                return;
            }
            writeDatabase({
                ...database,
                importedFiles: database.importedFiles && typeof database.importedFiles === "object" ? database.importedFiles : {}
            });
            sendJson(res, 200, { ok: true, summary: getDatabaseSummary() });
        } catch (error) {
            sendJson(res, 400, { error: error.message });
        }
        return;
    }

    if (url.pathname === "/api/database-leads") {
        if (req.method !== "DELETE") {
            sendJson(res, 405, { error: "DELETE is required." });
            return;
        }

        const database = readDatabase();
        database.leads = [];
        database.searches = [];
        writeDatabase(database);
        sendJson(res, 200, { ok: true, summary: getDatabaseSummary() });
        return;
    }

    if (url.pathname === "/api/searches") {
        sendJson(res, 200, { searches: getDatabaseSearches(url.searchParams.get("limit") || 50) });
        return;
    }

    if (url.pathname === "/api/stored-leads") {
        const business = (url.searchParams.get("business") || "").trim();
        const city = (url.searchParams.get("city") || "").trim();
        const query = (url.searchParams.get("q") || "").trim().toLowerCase();
        const scope = (url.searchParams.get("scope") || "").trim().toLowerCase();
        const requestedLimit = Number(url.searchParams.get("limit"));
        const limit = requestedLimit > 0 ? Math.max(1, Math.min(5000, requestedLimit)) : 0;
        const searchableColumns = ["Business", "Name", "Category"];
        const matchesText = (lead, value, columns = searchableColumns) => {
            if (!value) return true;
            return columns.some(column => String(lead[column] || "").toLowerCase().includes(value));
        };

        const matchingLeads = getDatabaseLeads({ business, city })
            .filter(lead => matchesText(lead, query))
            .filter(lead => matchesText(lead, scope, ["Business", "City"]));
        const leads = limit ? matchingLeads.slice(0, limit) : matchingLeads;

        sendJson(res, 200, {
            count: leads.length,
            total: matchingLeads.length,
            leads,
            filters: { business, city, q: query, scope }
        });
        return;
    }

    if (url.pathname === "/api/scrape-job") {
        cleanupScrapeJobs();
        const id = (url.searchParams.get("id") || "").trim();
        const job = scrapeJobs.get(id);

        if (!id || !job) {
            sendJson(res, 404, { error: "Scrape job was not found." });
            return;
        }

        sendJson(res, 200, serializeScrapeJob(job));
        return;
    }

    if (url.pathname === "/api/leads") {
        const business = (url.searchParams.get("business") || "").trim();
        const city = (url.searchParams.get("city") || "").trim();
        const loadTest = url.searchParams.get("loadTest") === "true";
        const asyncJob = url.searchParams.get("asyncJob") === "true";

        if (!business || !city) {
            sendJson(res, 400, { error: "Business type and city are required." });
            return;
        }

        try {
            if (loadTest) {
                const payload = getStoredLeadsForLoadTestResponse(business, city);
                if (!payload.data.results.length) {
                    sendJson(res, 404, {
                        error: `No stored leads found for ${business} in ${city}. Scrape leads once before running the load test.`
                    });
                    return;
                }

                sendJsonText(res, 200, payload.body);
                return;
            }

            const scrapeOptions = getScrapeOptionsFromSearchParams(url.searchParams);
            if (asyncJob) {
                const { job, error, runningJob } = startScrapeJob(business, city, scrapeOptions);
                if (error) {
                    sendJson(res, 409, { error, runningJob: serializeScrapeJob(runningJob) });
                    return;
                }

                sendJson(res, 202, serializeScrapeJob(job));
                return;
            }

            const data = await scrapeLeads(business, city, scrapeOptions);
            sendJson(res, 200, data);
        } catch (error) {
            sendJson(res, 500, { error: error.message });
        }

        return;
    }

    if (url.pathname === "/download") {
        const format = String(url.searchParams.get("format") || "").trim().toLowerCase();

        if (format) {
            if (!exportContentTypes[format]) {
                res.writeHead(400, { "Content-Type": "text/plain; charset=utf-8" });
                res.end("Unsupported export format");
                return;
            }

            try {
                const requestedFile = url.searchParams.get("file") || "";
                const fields = String(url.searchParams.get("fields") || "")
                    .split(",")
                    .map(field => field.trim())
                    .filter(Boolean);
                const filters = {
                    business: url.searchParams.get("business") || "",
                    city: url.searchParams.get("city") || "",
                    fields
                };
                const exportData = requestedFile
                    ? buildExportFromLeadFile(format, requestedFile, { fields })
                    : buildExport(format, filters);
                const { buffer, leads } = exportData;
                const scopeName = requestedFile
                    ? safeFileName(path.basename(requestedFile).replace(/\.(xlsx|csv)$/i, ""))
                    : filters.business && filters.city
                        ? `${safeFileName(filters.business)}_${safeFileName(filters.city)}`
                        : "all_leads";
                const fileName = `${scopeName}.${format}`;

                res.writeHead(200, {
                    "Content-Type": exportContentTypes[format],
                    "Content-Length": buffer.length,
                    "Content-Disposition": `attachment; filename="${fileName}"`,
                    "X-Lead-Count": String(leads.length)
                });
                res.end(buffer);
            } catch (error) {
                res.writeHead(error.statusCode || 500, { "Content-Type": "text/plain; charset=utf-8" });
                res.end(error.message);
            }

            return;
        }

        const fileName = path.basename(url.searchParams.get("file") || "");
        const filePath = getLeadFilePath(fileName);
        const lowerName = fileName.toLowerCase();

        if ((!lowerName.endsWith(".xlsx") && !lowerName.endsWith(".csv")) || !fs.existsSync(filePath)) {
            res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
            res.end("File not found");
            return;
        }

        const contentType = lowerName.endsWith(".csv")
            ? "text/csv; charset=utf-8"
            : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

        res.writeHead(200, {
            "Content-Type": contentType,
            "Content-Disposition": `attachment; filename="${fileName}"`
        });
        fs.createReadStream(filePath).pipe(res);
        return;
    }

    res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    res.end("Not found");
}

function createAppServer() {
    return http.createServer((req, res) => {
        handleRequest(req, res).catch(error => {
            sendJson(res, 500, { error: error.message });
        });
    });
}

function startServer(port, attemptsLeft = PORT_RETRY_COUNT) {
    const server = createAppServer();
    server.maxConnections = SERVER_MAX_CONNECTIONS;
    server.keepAliveTimeout = Number(process.env.SERVER_KEEP_ALIVE_MS) || 65 * 1000;
    server.headersTimeout = Number(process.env.SERVER_HEADERS_TIMEOUT_MS) || 70 * 1000;
    server.requestTimeout = Number(process.env.SERVER_REQUEST_TIMEOUT_MS) || 0;

    server.on("error", error => {
        if (error.code === "EADDRINUSE") {
            if (attemptsLeft > 1) {
                console.warn(`Port ${port} is already in use. Trying http://localhost:${port + 1} ...`);
                startServer(port + 1, attemptsLeft - 1);
                return;
            }

            console.error(`Ports ${PORT}-${port} are already in use. Stop an existing server before starting this app.`);
            process.exit(1);
            return;
        }

        console.error("Server error:", error.message);
        process.exit(1);
    });

    server.listen(port, SERVER_BACKLOG, () => {
        if (process.env.NO_PORT_FILE !== "1") {
            fs.writeFileSync(path.join(__dirname, ".server-port"), String(port));
        }
        console.log(`Lead Scraper UI running at http://localhost:${port}`);
    });
}

process.on("SIGINT", () => {
    flushActiveScrape();
    process.exit(0);
});

process.on("SIGTERM", () => {
    flushActiveScrape();
    process.exit(0);
});

process.on("uncaughtException", error => {
    console.error("Unexpected error:", error.message);
    flushActiveScrape();
    process.exit(1);
});

process.on("unhandledRejection", reason => {
    const message = reason instanceof Error ? reason.message : String(reason);
    console.error("Unhandled promise rejection:", message);
    flushActiveScrape();
    process.exit(1);
});

startServer(PORT);
