const fs = require("fs");
const path = require("path");
const readlineSync = require("readline-sync");

const DEFAULT_TIMEOUT_MS = 30 * 60 * 1000;
const DEFAULT_RETRIES = 10;
const DEFAULT_RETRY_DELAY_MS = 1000;
const DEFAULT_PROGRESS_EVERY = 500;
const DEFAULT_CONCURRENCY = 500;
const DEFAULT_MAX_SAFE_CONCURRENCY = 1000;
const REPORT_DIR = path.join(__dirname, "load-test-reports");
const delay = ms => new Promise(resolve => setTimeout(resolve, ms));

function readDefaultBaseUrl() {
    const portPath = path.join(__dirname, ".server-port");
    const port = fs.existsSync(portPath) ? fs.readFileSync(portPath, "utf8").trim() : "3000";
    return `http://localhost:${port}`;
}

function parseArgs(argv) {
    const args = {};

    for (let i = 0; i < argv.length; i++) {
        const item = argv[i];
        if (!item.startsWith("--")) continue;

        const key = item.slice(2);
        const next = argv[i + 1];
        if (!next || next.startsWith("--")) {
            args[key] = "true";
            continue;
        }

        args[key] = next;
        i++;
    }

    return args;
}

function toPositiveInt(value, fallback) {
    const number = Number(value);
    if (!Number.isFinite(number) || number <= 0) return fallback;
    return Math.floor(number);
}

function toNonNegativeInt(value, fallback) {
    const number = Number(value);
    if (!Number.isFinite(number) || number < 0) return fallback;
    return Math.floor(number);
}

function parseBoolean(value) {
    return String(value || "").trim().toLowerCase() === "true";
}

function askNumber(message, defaultValue) {
    const answer = readlineSync.question(`${message} (${defaultValue}): `).trim();
    const value = Number(answer || defaultValue);
    if (!Number.isFinite(value) || value <= 0) {
        throw new Error(`${message} must be a positive number.`);
    }
    return Math.floor(value);
}

function askText(message, defaultValue) {
    const answer = readlineSync.question(`${message} (${defaultValue}): `).trim();
    return answer || defaultValue;
}

function formatMs(ms) {
    if (!Number.isFinite(ms)) return "n/a";
    if (ms < 1000) return `${ms}ms`;
    const seconds = ms / 1000;
    if (seconds < 60) return `${seconds.toFixed(1)}s`;
    const minutes = Math.floor(seconds / 60);
    return `${minutes}m ${(seconds % 60).toFixed(1)}s`;
}

function getLeadKey(lead) {
    return [
        lead.Name,
        lead.Address,
        lead.Phone,
        lead.Website
    ].map(value => String(value || "").trim().toLowerCase()).join("|");
}

function cleanLead(lead) {
    return {
        Name: lead.Name || "",
        Address: lead.Address || "",
        Phone: lead.Phone || "",
        Website: lead.Website || "",
        Rating: lead.Rating || "",
        ReviewCount: lead.ReviewCount || "",
        Category: lead.Category || "",
        OpeningHours: lead.OpeningHours || "",
        GoogleMapsUrl: lead.GoogleMapsUrl || ""
    };
}

function getSafeReportName(config) {
    const stamp = new Date().toISOString().replace(/[:.]/g, "-");
    const scope = `${config.business}_${config.city}`.replace(/[<>:"/\\|?*\x00-\x1F]/g, "_").replace(/\s+/g, "_");
    return `load-test-${scope}-${config.users}-users-${stamp}.json`;
}

function percentile(values, ratio) {
    if (!values.length) return 0;
    const sorted = [...values].sort((a, b) => a - b);
    const index = Math.min(sorted.length - 1, Math.ceil(sorted.length * ratio) - 1);
    return sorted[index];
}

function describeError(error, config) {
    if (error.name === "AbortError") {
        return `Timed out after ${formatMs(config.timeoutMs)}`;
    }

    const details = [];
    if (error.message) details.push(error.message);
    if (error.cause && error.cause.code) details.push(error.cause.code);
    if (error.cause && error.cause.message && error.cause.message !== error.message) {
        details.push(error.cause.message);
    }

    return details.filter(Boolean).join(" | ") || String(error);
}

async function runUserAttempt(userId, config, attempt) {
    const startedAt = Date.now();
    const startedAtIso = new Date(startedAt).toISOString();
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), config.timeoutMs);
    const url = new URL("/api/leads", config.baseUrl);
    url.searchParams.set("business", config.business);
    url.searchParams.set("city", config.city);
    url.searchParams.set("loadTest", "true");

    try {
        const response = await fetch(url, {
            signal: controller.signal,
            headers: {
                Accept: "application/json"
            }
        });
        const text = await response.text();
        let body = {};

        try {
            body = text ? JSON.parse(text) : {};
        } catch {
            body = { raw: text };
        }

        const durationMs = Date.now() - startedAt;
        const rawLeads = Array.isArray(body.results) ? body.results : [];
        const leads = config.trackDuplicates ? rawLeads.map(cleanLead) : [];
        const ok = response.ok && Array.isArray(body.results);

        return {
            userId,
            attempt,
            ok,
            status: response.status,
            requestUrl: url.toString(),
            startedAt: startedAtIso,
            finishedAt: new Date().toISOString(),
            durationMs,
            durationLabel: formatMs(durationMs),
            leadCount: rawLeads.length,
            leads,
            duplicateKeys: new Set(leads.map(getLeadKey).filter(key => key.replace(/\|/g, ""))),
            error: ok ? "" : body.error || text || response.statusText || "Unexpected load-test response"
        };
    } catch (error) {
        const durationMs = Date.now() - startedAt;
        return {
            userId,
            attempt,
            ok: false,
            status: 0,
            requestUrl: url.toString(),
            startedAt: startedAtIso,
            finishedAt: new Date().toISOString(),
            durationMs,
            durationLabel: formatMs(durationMs),
            leadCount: 0,
            leads: [],
            duplicateKeys: new Set(),
            error: describeError(error, config)
        };
    } finally {
        clearTimeout(timeout);
    }
}

function isRetryableResult(result) {
    return !result.ok && (
        result.status === 0 ||
        result.status === 408 ||
        result.status === 429 ||
        result.status >= 500
    );
}

function isSocketPressureError(result) {
    return /(?:ETIMEDOUT|EADDRINUSE|ECONNRESET|ECONNREFUSED|EPIPE)/i.test(result.error || "");
}

function getRetryDelayMs(result, config, attempt) {
    const baseDelay = config.retryDelayMs * attempt;
    const pressureMultiplier = isSocketPressureError(result) ? 5 : 1;
    const jitter = Math.floor(Math.random() * Math.min(1000, Math.max(baseDelay, 1)));
    return (baseDelay * pressureMultiplier) + jitter;
}

async function runUser(userId, config) {
    const userStartedAt = Date.now();
    const userStartedAtIso = new Date(userStartedAt).toISOString();
    let lastResult = null;

    for (let attempt = 1; attempt <= config.retries + 1; attempt++) {
        lastResult = await runUserAttempt(userId, config, attempt);
        if (lastResult.ok || !isRetryableResult(lastResult) || attempt > config.retries) {
            const durationMs = Date.now() - userStartedAt;
            return {
                ...lastResult,
                attempts: attempt,
                startedAt: userStartedAtIso,
                finishedAt: new Date().toISOString(),
                durationMs,
                durationLabel: formatMs(durationMs)
            };
        }

        await delay(getRetryDelayMs(lastResult, config, attempt));
    }

    return lastResult;
}

function findSharedLeadCount(results) {
    const keyUsers = new Map();

    for (const result of results) {
        for (const key of result.duplicateKeys) {
            if (!keyUsers.has(key)) keyUsers.set(key, new Set());
            keyUsers.get(key).add(result.userId);
        }
    }

    return [...keyUsers.values()].filter(users => users.size > 1).length;
}

function getSharedLeadDetails(results) {
    const keyData = new Map();

    for (const result of results) {
        for (const lead of result.leads) {
            const key = getLeadKey(lead);
            if (!key.replace(/\|/g, "")) continue;

            if (!keyData.has(key)) {
                keyData.set(key, {
                    lead,
                    users: new Set()
                });
            }

            keyData.get(key).users.add(result.userId);
        }
    }

    return [...keyData.values()]
        .filter(item => item.users.size > 1)
        .map(item => ({
            lead: item.lead,
            users: [...item.users].sort((a, b) => a - b)
        }));
}

function buildLoadMetrics(results, totalDurationMs) {
    const success = results.filter(result => result.ok);
    const failed = results.filter(result => !result.ok);
    const durations = results.map(result => result.durationMs);
    const fastestMs = durations.length ? Math.min(...durations) : 0;
    const slowestMs = durations.length ? Math.max(...durations) : 0;
    const averageMs = durations.length
        ? Math.round(durations.reduce((sum, value) => sum + value, 0) / durations.length)
        : 0;
    const totalLeadsReturned = success.reduce((sum, result) => sum + result.leadCount, 0);

    return {
        totalUsers: results.length,
        successfulUsers: success.length,
        failedUsers: failed.length,
        retriedUsers: results.filter(result => result.attempts > 1).length,
        totalAttempts: results.reduce((sum, result) => sum + (result.attempts || 1), 0),
        successRatePercent: results.length ? Number(((success.length / results.length) * 100).toFixed(2)) : 0,
        totalDurationMs,
        totalDurationLabel: formatMs(totalDurationMs),
        fastestUserMs: fastestMs,
        fastestUserLabel: formatMs(fastestMs),
        averageUserMs: averageMs,
        averageUserLabel: formatMs(averageMs),
        p95UserMs: percentile(durations, 0.95),
        p95UserLabel: formatMs(percentile(durations, 0.95)),
        slowestUserMs: slowestMs,
        slowestUserLabel: formatMs(slowestMs),
        totalLeadsReturned,
        leadsPerSecond: totalDurationMs > 0 ? Number((totalLeadsReturned / (totalDurationMs / 1000)).toFixed(2)) : 0,
        sameLeadsReturnedToMultipleUsers: findSharedLeadCount(success),
        sameLeadScrapeFailed: failed.length > 0,
        sameLeadFailureCount: failed.length
    };
}

function summarizeFailures(results) {
    const counts = new Map();

    for (const result of results) {
        if (result.ok) continue;
        const reason = getResultReason(result);
        counts.set(reason, (counts.get(reason) || 0) + 1);
    }

    return [...counts.entries()]
        .map(([reason, count]) => ({ reason, count }))
        .sort((a, b) => b.count - a.count);
}

function buildTextReport(config, metrics, results) {
    const lines = [];
    const failures = summarizeFailures(results);

    lines.push("Simple Load Test Report");
    lines.push("=======================");
    lines.push(`Users requested: ${metrics.totalUsers}`);
    lines.push(`Concurrent users: ${config.concurrency}`);
    if (config.requestedConcurrency !== config.concurrency) {
        lines.push(`Requested concurrency: ${config.requestedConcurrency}`);
        lines.push(`Max safe concurrency: ${config.maxSafeConcurrency}`);
    }
    lines.push(`Retries per user: ${config.retries}`);
    lines.push(`Successful users: ${metrics.successfulUsers}`);
    lines.push(`Unsuccessful users: ${metrics.failedUsers}`);
    lines.push(`Success rate: ${metrics.successRatePercent}%`);
    lines.push(`Retried users: ${metrics.retriedUsers}`);
    lines.push(`Average response time: ${metrics.averageUserLabel}`);
    lines.push(`P95 response time: ${metrics.p95UserLabel}`);
    lines.push(`Total test time: ${metrics.totalDurationLabel}`);

    if (failures.length) {
        lines.push("");
        lines.push("Failure reasons");
        lines.push("---------------");
        for (const failure of failures) {
            lines.push(`${failure.count}: ${failure.reason}`);
        }
    }

    lines.push("");
    lines.push("Users");
    lines.push("-----");

    for (const result of results) {
        const retryText = result.attempts > 1 ? ` | Attempts: ${result.attempts}` : "";
        lines.push(`User ${result.userId}: ${result.ok ? "SUCCESSFUL" : "UNSUCCESSFUL"} | Time: ${result.durationLabel}${retryText} | Reason: ${getResultReason(result)}`);
    }

    return `${lines.join("\n")}\n`;
}

function getResultReason(result) {
    if (result.ok) {
        return `Returned ${result.leadCount} stored leads`;
    }

    if (result.error) {
        return result.error;
    }

    if (result.status) {
        return `HTTP ${result.status} response did not include a results array`;
    }

    return "Request failed before receiving a valid response";
}

function writeReport(config, results, totalDurationMs) {
    fs.mkdirSync(REPORT_DIR, { recursive: true });

    const reportPath = path.join(REPORT_DIR, getSafeReportName(config));
    const textReportPath = reportPath.replace(/\.json$/i, ".txt");
    const metrics = buildLoadMetrics(results, totalDurationMs);
    const report = {
        config: {
            users: config.users,
            concurrency: config.concurrency,
            requestedConcurrency: config.requestedConcurrency,
            maxSafeConcurrency: config.maxSafeConcurrency,
            allowUnsafeConcurrency: config.allowUnsafeConcurrency,
            retries: config.retries,
            retryDelayMs: config.retryDelayMs,
            business: config.business,
            city: config.city,
            baseUrl: config.baseUrl,
            timeoutMs: config.timeoutMs,
            staggerMs: config.staggerMs,
            trackDuplicates: config.trackDuplicates
        },
        summary: {
            successfulUsers: metrics.successfulUsers,
            unsuccessfulUsers: metrics.failedUsers,
            successRatePercent: metrics.successRatePercent,
            retriedUsers: metrics.retriedUsers,
            totalAttempts: metrics.totalAttempts,
            averageScrapeTimeMs: metrics.averageUserMs,
            averageScrapeTime: metrics.averageUserLabel,
            p95ScrapeTimeMs: metrics.p95UserMs,
            p95ScrapeTime: metrics.p95UserLabel,
            totalScrapeTimeMs: metrics.totalDurationMs,
            totalScrapeTime: metrics.totalDurationLabel
        },
        failureReasons: summarizeFailures(results),
        users: results.map(result => ({
            userId: result.userId,
            status: result.ok ? "successful" : "unsuccessful",
            attempts: result.attempts || 1,
            durationLabel: result.durationLabel,
            reason: getResultReason(result)
        }))
    };

    fs.writeFileSync(reportPath, JSON.stringify(report, null, 2));
    fs.writeFileSync(textReportPath, buildTextReport(config, metrics, results));
    return { reportPath, textReportPath, metrics };
}

function printSummary(config, results, totalDurationMs) {
    const reports = writeReport(config, results, totalDurationMs);
    const metrics = reports.metrics;

    console.log(`Load test complete: ${metrics.successfulUsers}/${metrics.totalUsers} successful (${metrics.successRatePercent}%).`);
    console.log(`Report saved: ${reports.textReportPath}`);
}

function resolveConcurrency(args, users) {
    const maxSafeConcurrency = toPositiveInt(args["max-concurrency"] || process.env.LOAD_TEST_MAX_CONCURRENCY, DEFAULT_MAX_SAFE_CONCURRENCY);
    const allowUnsafeConcurrency = parseBoolean(args["allow-unsafe-concurrency"]);
    const defaultConcurrency = Math.min(users, DEFAULT_CONCURRENCY);
    let requestedConcurrency = defaultConcurrency;

    if (args.concurrency) {
        if (String(args.concurrency).toLowerCase() === "all") {
            requestedConcurrency = users;
        } else {
            requestedConcurrency = toPositiveInt(args.concurrency, defaultConcurrency);
        }
    }

    const boundedRequested = Math.min(requestedConcurrency, users);
    const concurrency = allowUnsafeConcurrency
        ? boundedRequested
        : Math.min(boundedRequested, maxSafeConcurrency);

    return {
        concurrency,
        requestedConcurrency: boundedRequested,
        maxSafeConcurrency,
        allowUnsafeConcurrency
    };
}

function buildConfig(args) {
    const users = Number(args.users) || askNumber("Number of users to simulate", 2);
    const concurrencyConfig = resolveConcurrency(args, users);

    return {
        users,
        concurrency: concurrencyConfig.concurrency,
        requestedConcurrency: concurrencyConfig.requestedConcurrency,
        maxSafeConcurrency: concurrencyConfig.maxSafeConcurrency,
        allowUnsafeConcurrency: concurrencyConfig.allowUnsafeConcurrency,
        retries: toNonNegativeInt(args.retries, DEFAULT_RETRIES),
        retryDelayMs: toNonNegativeInt(args["retry-delay"], DEFAULT_RETRY_DELAY_MS),
        progressEvery: toPositiveInt(args["progress-every"], DEFAULT_PROGRESS_EVERY),
        trackDuplicates: parseBoolean(args["track-duplicates"]),
        business: args.business || askText("Business to scrape", "gym"),
        city: args.city || askText("City to scrape", "jaipur"),
        baseUrl: args.url || askText("Server URL", readDefaultBaseUrl()),
        timeoutMs: args.timeout ? toPositiveInt(args.timeout, DEFAULT_TIMEOUT_MS / 1000) * 1000 : askNumber("Timeout per user in seconds", DEFAULT_TIMEOUT_MS / 1000) * 1000,
        staggerMs: args.stagger ? toNonNegativeInt(args.stagger, 0) : 0
    };
}

async function takeNextUser(state, config) {
    const userId = state.nextUserId++;
    if (userId > config.users) return 0;

    const launchAt = state.nextLaunchAt;
    state.nextLaunchAt += config.staggerMs;
    const waitMs = launchAt - Date.now();
    if (waitMs > 0) await delay(waitMs);

    return userId;
}

function printProgress(config, state, results) {
    if (!config.progressEvery) return;
    if (state.completed < state.nextProgressAt && state.completed !== config.users) return;

    const finished = results.filter(Boolean);
    const successful = finished.filter(result => result.ok).length;
    const failed = finished.length - successful;
    console.log(`Progress: ${state.completed}/${config.users} users finished (${successful} successful, ${failed} failed).`);

    while (state.nextProgressAt <= state.completed) {
        state.nextProgressAt += config.progressEvery;
    }
}

async function runUsers(config) {
    const results = new Array(config.users);
    const workerCount = Math.min(config.concurrency, config.users);
    const state = {
        nextUserId: 1,
        nextLaunchAt: Date.now(),
        completed: 0,
        nextProgressAt: Math.min(config.progressEvery, config.users)
    };

    const workers = Array.from({ length: workerCount }, async () => {
        while (true) {
            const userId = await takeNextUser(state, config);
            if (!userId) return;

            const result = await runUser(userId, config);
            results[userId - 1] = result;
            state.completed++;
            printProgress(config, state, results);
        }
    });

    await Promise.all(workers);
    return results;
}

async function main() {
    const args = parseArgs(process.argv.slice(2));
    const config = buildConfig(args);

    console.log(`Starting load test with ${config.users} users, ${config.concurrency} concurrent, ${config.retries} retries.`);
    if (config.requestedConcurrency !== config.concurrency) {
        console.log(`Requested concurrency ${config.requestedConcurrency} was capped at ${config.concurrency} to avoid local socket exhaustion.`);
        console.log("Use --allow-unsafe-concurrency true only when the machine and OS limits are tuned for it.");
    }
    console.log("Details will be saved in the report.");

    const startedAt = Date.now();
    const results = await runUsers(config);
    printSummary(config, results, Date.now() - startedAt);
}

main().catch(error => {
    console.error(`Load test error: ${error.message}`);
    process.exit(1);
});
