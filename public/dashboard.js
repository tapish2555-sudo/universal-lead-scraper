function renderAnalyticsReport(target, history, database = {}) {
    if (!target) return;

    if (!history.length && !database.leadCount) {
        target.innerHTML = '<div class="empty slim">No analytics yet. Scrape leads once to build the report.</div>';
        return;
    }

    const byBusiness = new Map();
    const byCity = new Map();
    let bestSearch = null;
    let totalDuration = 0;
    let durationCount = 0;

    history.forEach(item => {
        const count = Number(item.count || 0);
        const business = item.business || "Unknown";
        const city = item.city || "Unknown";
        byBusiness.set(business, (byBusiness.get(business) || 0) + count);
        byCity.set(city, (byCity.get(city) || 0) + count);
        if (!bestSearch || count > Number(bestSearch.count || 0)) bestSearch = item;
        if (Number(item.durationMs || 0) > 0) {
            totalDuration += Number(item.durationMs);
            durationCount += 1;
        }
    });

    const topFromMap = map => {
        const top = [...map.entries()].sort((a, b) => b[1] - a[1])[0];
        return top ? { label: top[0], count: top[1] } : { label: "No data", count: 0 };
    };
    const topBusiness = topFromMap(byBusiness);
    const topCity = topFromMap(byCity);
    const averageLeads = history.length
        ? Math.round(history.reduce((sum, item) => sum + Number(item.count || 0), 0) / history.length)
        : Number(database.leadCount || 0);
    const averageDuration = durationCount ? Math.round(totalDuration / durationCount / 1000) + "s" : "No timing";
    const bestSearchLabel = bestSearch
        ? bestSearch.business + " in " + bestSearch.city
        : "No search";

    target.innerHTML = [
        ["Top business", topBusiness.label, topBusiness.count + " leads"],
        ["Top city", topCity.label, topCity.count + " leads"],
        ["Average leads", averageLeads, "per saved search"],
        ["Best search", bestSearchLabel, (bestSearch ? Number(bestSearch.count || 0) : 0) + " leads"],
        ["Average scrape time", averageDuration, "completed searches"],
        ["Database size", Number(database.leadCount || 0), "total saved leads"]
    ].map(([label, value, note]) => (
        '<article class="analytics-card">' +
            '<span>' + escapeHtml(label) + '</span>' +
            '<strong>' + escapeHtml(value) + '</strong>' +
            '<small>' + escapeHtml(note) + '</small>' +
        '</article>'
    )).join("");
}

async function setupDashboardPage() {
    const history = await loadSearchHistory();
    const filesData = await loadSavedFiles();
    const cities = new Set(history.map(item => String(item.city || "").toLowerCase()).filter(Boolean));

    document.getElementById("totalLeads").textContent = history.reduce((sum, item) => sum + Number(item.count || 0), 0);
    document.getElementById("excelFiles").textContent = filesData.files.length;
    document.getElementById("citiesSearched").textContent = cities.size;
    document.getElementById("recentSearches").textContent = history.length;

    if (filesData.database) {
        document.getElementById("totalLeads").textContent = filesData.database.leadCount || 0;
        document.getElementById("citiesSearched").textContent = filesData.database.cityCount || cities.size;
        document.getElementById("recentSearches").textContent = filesData.database.searchCount || history.length;
    }

    renderAnalyticsReport(document.getElementById("analyticsReport"), history, filesData.database || {});

    const historyTarget = document.getElementById("historyTable");
    if (historyTarget) renderHistoryTable(historyTarget, history.slice(0, 5));
}

setupDashboardPage();
