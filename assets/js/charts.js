/**
 * charts.js — Chart.js configurations for the dashboard
 */

// Read CSS custom properties at runtime so themes work
function getCss(varName) {
    return getComputedStyle(document.documentElement).getPropertyValue(varName).trim();
}

const PALETTE = {
    positive: () => getCss('--c-positive'),
    negative: () => getCss('--c-negative'),
    neutral:  () => getCss('--c-neutral'),
    lime:     () => getCss('--c-lime'),
    text:     () => getCss('--c-text-primary'),
    textSec:  () => getCss('--c-text-secondary'),
    border:   () => getCss('--c-border'),
    surface:  () => getCss('--c-surface'),
};

Chart.defaults.font.family = "'Inter', sans-serif";
Chart.defaults.font.size = 12;
Chart.defaults.color = PALETTE.textSec();
Chart.defaults.borderColor = PALETTE.border();

// Makes a chart clickable: pointer cursor on hover, handler on bar click.
// handler receives ({ datasetIndex, index, datasetLabel }).
function clickable(handler) {
    return {
        onHover: (e, els) => {
            if (e.native) e.native.target.style.cursor = els.length ? 'pointer' : 'default';
        },
        onClick: (e, els, chart) => {
            if (!els.length) return;
            const el = els[0];
            handler({
                datasetIndex: el.datasetIndex,
                index: el.index,
                datasetLabel: chart.data.datasets[el.datasetIndex].label,
            });
        },
    };
}

// Dataset order is Positive / Neutral / Negative in the stacked charts.
const SENT_BY_DATASET = ['positive', 'neutral', 'negative'];

// Common tooltip styling
const tooltipStyle = {
    backgroundColor: () => PALETTE.text(),
    titleColor: '#fff',
    bodyColor: '#fff',
    padding: 12,
    cornerRadius: 8,
    titleFont: { weight: '600', size: 12 },
    bodyFont: { size: 12 },
    displayColors: true,
    boxPadding: 4,
};

/* ============== SENTIMENT BY SOURCE (stacked horizontal bar) ============== */
window.renderSentimentBySource = function() {
    const ctx = document.getElementById('chart-sentiment-by-source');
    if (!ctx) return;

    const sources = [
        { label: 'Google Review',         pos: 29, neu: 2,   neg: 6   },
        { label: 'YouTube — Aeroplane',   pos: 4,  neu: 2,   neg: 2   },
        { label: 'E-commerce (Amazon+Flipkart)', pos: 88, neu: 24, neg: 45 },
        { label: 'YouTube — ACJK IPO',    pos: 69, neu: 198, neg: 29  },
        { label: 'Broker & Analyst',      pos: 14, neu: 13,  neg: 6   },
        { label: 'Trade & Regulatory',    pos: 6,  neu: 2,   neg: 3   },
        { label: 'Reddit r/IPO_India',    pos: 0,  neu: 6,   neg: 17  },
        { label: 'Quora',                 pos: 1,  neu: 1,   neg: 0   },
        { label: 'MoneyControl Forum',    pos: 83, neu: 52,  neg: 188 },
    ];

    // Convert to percentages
    const labels = sources.map(s => s.label);
    const pos = sources.map(s => +(s.pos / (s.pos + s.neu + s.neg) * 100).toFixed(1));
    const neu = sources.map(s => +(s.neu / (s.pos + s.neu + s.neg) * 100).toFixed(1));
    const neg = sources.map(s => +(s.neg / (s.pos + s.neu + s.neg) * 100).toFixed(1));

    new Chart(ctx, {
        type: 'bar',
        data: {
            labels,
            datasets: [
                { label: 'Positive', data: pos, backgroundColor: PALETTE.positive(), borderRadius: 4, stack: 's' },
                { label: 'Neutral',  data: neu, backgroundColor: PALETTE.neutral(),  borderRadius: 4, stack: 's' },
                { label: 'Negative', data: neg, backgroundColor: PALETTE.negative(), borderRadius: 4, stack: 's' },
            ],
        },
        options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            ...clickable(({ datasetIndex, index }) => {
                window.drillSourceSentiment(sources[index].label, SENT_BY_DATASET[datasetIndex]);
            }),
            plugins: {
                legend: { position: 'bottom', labels: { boxWidth: 10, boxHeight: 10, usePointStyle: true, padding: 16 } },
                tooltip: {
                    ...tooltipStyle,
                    callbacks: {
                        label: (ctx) => `${ctx.dataset.label}: ${ctx.parsed.x.toFixed(1)}%`,
                        footer: () => 'Click to read these records',
                    },
                },
            },
            scales: {
                x: { stacked: true, max: 100, grid: { color: PALETTE.border() }, ticks: { callback: v => v + '%' } },
                y: { stacked: true, grid: { display: false } },
            },
        },
    });
};

/* ============== MONEYCONTROL DAILY TREND ============== */
window.renderMoneyControlTrend = function() {
    const ctx = document.getElementById('chart-mc-daily-trend');
    if (!ctx) return;
    if (!window.DATA.moneycontrol?.trend) return;

    const trend = window.DATA.moneycontrol.trend;
    const labels = trend.map(t => t.Date);
    const bullish = trend.map(t => t.Bullish || 0);
    const bearish = trend.map(t => t.Bearish || 0);
    const neutral = trend.map(t => t.Neutral || 0);

    new Chart(ctx, {
        type: 'bar',
        data: {
            labels,
            datasets: [
                { label: 'Positive', data: bullish, backgroundColor: PALETTE.positive(), stack: 's', borderRadius: 2 },
                { label: 'Neutral', data: neutral, backgroundColor: PALETTE.neutral(),  stack: 's', borderRadius: 2 },
                { label: 'Negative', data: bearish, backgroundColor: PALETTE.negative(), stack: 's', borderRadius: 2 },
            ],
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            interaction: { mode: 'index', intersect: false },
            ...clickable(({ datasetIndex, index }) => {
                window.drillMCDay(trend[index].Date, SENT_BY_DATASET[datasetIndex]);
            }),
            plugins: {
                legend: { display: false },
                tooltip: {
                    ...tooltipStyle,
                    callbacks: { footer: () => 'Click a day to read those comments' },
                },
            },
            scales: {
                x: {
                    stacked: true,
                    grid: { display: false },
                    ticks: { maxRotation: 60, autoSkip: true, maxTicksLimit: 25 },
                },
                y: {
                    stacked: true,
                    grid: { color: PALETTE.border() },
                    title: { display: true, text: 'Comments per day', color: PALETTE.textSec() },
                },
            },
        },
    });
};

/* ============== THEMES (horizontal bar) ============== */
window.renderThemes = function() {
    const ctx = document.getElementById('chart-themes');
    if (!ctx) return;
    if (!window.DATA.moneycontrol?.themes) return;

    const themes = window.DATA.moneycontrol.themes;
    const entries = Object.entries(themes).sort((a, b) => b[1] - a[1]);
    const themeColors = {
        'Price Target':           PALETTE.neutral(),
        'Fundamentals/News':      '#06B6D4',
        'Fraud/Governance':       PALETTE.negative(),
        'Discussion':             '#6B7280',
        'Manipulation/Operators': PALETTE.negative(),
        'Insult/Junk':            PALETTE.negative(),
    };

    new Chart(ctx, {
        type: 'bar',
        data: {
            labels: entries.map(e => e[0]),
            datasets: [{
                data: entries.map(e => e[1]),
                backgroundColor: entries.map(e => themeColors[e[0]] || PALETTE.textSec()),
                borderRadius: 6,
                barThickness: 26,
            }],
        },
        options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            ...clickable(({ index }) => {
                window.drillMCTheme(entries[index][0]);
            }),
            plugins: {
                legend: { display: false },
                tooltip: {
                    ...tooltipStyle,
                    callbacks: {
                        label: (ctx) => `${ctx.parsed.x} comments`,
                        footer: () => 'Click to read these comments',
                    },
                },
            },
            scales: {
                x: { grid: { color: PALETTE.border() } },
                y: { grid: { display: false } },
            },
        },
    });
};

/* ============== TOP USERS (horizontal stacked bar) ============== */
window.renderUsers = function() {
    const ctx = document.getElementById('chart-users');
    if (!ctx) return;
    if (!window.DATA.moneycontrol?.users) return;

    const users = window.DATA.moneycontrol.users
        .filter(u => u.Username && u.Username !== 'TOTAL')
        .sort((a, b) => (b['Total Posts'] || 0) - (a['Total Posts'] || 0))
        .slice(0, 10);

    new Chart(ctx, {
        type: 'bar',
        data: {
            labels: users.map(u => u.Username),
            datasets: [
                { label: 'Positive', data: users.map(u => u.Bullish || 0), backgroundColor: PALETTE.positive(), stack: 's', borderRadius: 3 },
                { label: 'Neutral', data: users.map(u => u.Neutral || 0), backgroundColor: PALETTE.neutral(),  stack: 's', borderRadius: 3 },
                { label: 'Negative', data: users.map(u => u.Bearish || 0), backgroundColor: PALETTE.negative(), stack: 's', borderRadius: 3 },
            ],
        },
        options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            ...clickable(({ datasetIndex, index }) => {
                window.drillMCUser(users[index].Username, SENT_BY_DATASET[datasetIndex]);
            }),
            plugins: {
                legend: { position: 'bottom', labels: { boxWidth: 10, padding: 12 } },
                tooltip: {
                    ...tooltipStyle,
                    callbacks: {
                        afterTitle: (items) => {
                            const u = users[items[0].dataIndex];
                            return `${u['Total Posts']} posts · ${u['Dominant Stance']}`;
                        },
                        footer: () => 'Click to read this user’s posts',
                    },
                },
            },
            scales: {
                x: { stacked: true, grid: { color: PALETTE.border() } },
                y: { stacked: true, grid: { display: false } },
            },
        },
    });
};

/* ============== GOOGLE STARS DISTRIBUTION ============== */
window.renderGoogleStars = function() {
    const ctx = document.getElementById('chart-google-stars');
    if (!ctx) return;
    if (!window.DATA.google?.star_distribution) return;

    const dist = window.DATA.google.star_distribution;
    const stars = ['5', '4', '3', '2', '1'];
    const counts = stars.map(s => dist[s] || 0);

    const starColors = ['#22C55E', '#84CC16', '#F59E0B', '#F97316', '#EF4444'];

    new Chart(ctx, {
        type: 'bar',
        data: {
            labels: stars.map(s => `${s} ★`),
            datasets: [{
                data: counts,
                backgroundColor: starColors,
                borderRadius: 6,
                barThickness: 32,
            }],
        },
        options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            ...clickable(({ index }) => {
                window.drillGoogleStar(parseInt(stars[index], 10));
            }),
            plugins: {
                legend: { display: false },
                tooltip: {
                    ...tooltipStyle,
                    callbacks: {
                        label: (ctx) => {
                            const total = counts.reduce((a, b) => a + b, 0);
                            const pct = total ? (ctx.parsed.x / total * 100).toFixed(1) : 0;
                            return `${ctx.parsed.x} reviews (${pct}%)`;
                        },
                        footer: () => 'Click to read these reviews',
                    },
                },
            },
            scales: {
                x: { grid: { color: PALETTE.border() } },
                y: { grid: { display: false } },
            },
        },
    });
};

/* ============== E-COMMERCE COMPLAINT THEMES (horizontal bar) ============== */
window.renderComplaints = function() {
    const ctx = document.getElementById('chart-complaints');
    if (!ctx) return;
    if (!window.DATA.ecommerce?.complaint_themes) return;

    const themes = window.DATA.ecommerce.complaint_themes;
    // Extract numeric portion of count string (e.g. "12+" -> 12)
    const labels = themes.map(t => t.theme);
    const counts = themes.map(t => {
        const m = String(t.count).match(/(\d+)/);
        return m ? parseInt(m[1]) : 0;
    });

    new Chart(ctx, {
        type: 'bar',
        data: {
            labels,
            datasets: [{
                data: counts,
                backgroundColor: PALETTE.negative(),
                borderRadius: 6,
                barThickness: 22,
            }],
        },
        options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            ...clickable(({ index }) => {
                window.drillEcomComplaint(themes[index].theme, themes[index].detail);
            }),
            plugins: {
                legend: { display: false },
                tooltip: {
                    ...tooltipStyle,
                    callbacks: {
                        label: (ctx) => `${ctx.parsed.x}+ reviews`,
                        afterLabel: (ctx) => themes[ctx.dataIndex]?.detail || '',
                        footer: () => 'Click to read negative reviews',
                    },
                },
            },
            scales: {
                x: {
                    grid: { color: PALETTE.border() },
                    title: { display: true, text: 'Approximate count of negative reviews', color: PALETTE.textSec() },
                },
                y: { grid: { display: false } },
            },
        },
    });
};

/* ============== E-COMMERCE STAR DISTRIBUTION ============== */
window.renderEcomStars = function() {
    const ctx = document.getElementById('chart-ecom-stars');
    if (!ctx) return;
    if (!window.DATA.ecommerce?.star_distribution) return;

    const dist = window.DATA.ecommerce.star_distribution;
    const stars = ['5', '4', '3', '2', '1'];
    const counts = stars.map(s => dist[s] || 0);
    const colors = ['#22C55E', '#84CC16', '#F59E0B', '#F97316', '#EF4444'];

    new Chart(ctx, {
        type: 'bar',
        data: {
            labels: stars.map(s => `${s} ★`),
            datasets: [{
                data: counts,
                backgroundColor: colors,
                borderRadius: 6,
                barThickness: 30,
            }],
        },
        options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            ...clickable(({ index }) => {
                window.drillEcomStar(parseInt(stars[index], 10));
            }),
            plugins: {
                legend: { display: false },
                tooltip: {
                    ...tooltipStyle,
                    callbacks: {
                        label: (ctx) => {
                            const total = counts.reduce((a, b) => a + b, 0);
                            const pct = total ? (ctx.parsed.x / total * 100).toFixed(1) : 0;
                            return `${ctx.parsed.x} reviews (${pct}%)`;
                        },
                        footer: () => 'Click to read these reviews',
                    },
                },
            },
            scales: {
                x: { grid: { color: PALETTE.border() } },
                y: { grid: { display: false } },
            },
        },
    });
};

// Re-render all charts (used by theme toggle)
window.rerenderAllCharts = function() {
    document.querySelectorAll('canvas').forEach(c => {
        const inst = Chart.getChart(c);
        if (inst) inst.destroy();
    });
    Chart.defaults.color = PALETTE.textSec();
    Chart.defaults.borderColor = PALETTE.border();
    renderSentimentBySource();
    renderMoneyControlTrend();
    renderThemes();
    renderUsers();
    renderGoogleStars();
    renderComplaints();
    renderEcomStars();
};
