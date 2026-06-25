/**
 * main.js — Main dashboard application logic
 * Injects KPI tiles, narrative panel, Reddit panel, platform cards,
 * sets up the comment explorer table, and wires up theme toggle.
 */

(async function init() {
    // Wait for all data to load
    await window.dataReady;
    const D = window.DATA;

    // --- 1. Header meta ---
    if (D.meta) {
        document.getElementById('meta-date-range').textContent = D.meta.date_range || '—';
        document.getElementById('meta-platforms').textContent = D.meta.platforms?.length || 7;
    }
    document.getElementById('meta-last-updated').textContent = new Date().toLocaleDateString('en-IN', {
        day: 'numeric', month: 'short', year: 'numeric'
    });

    // --- 2. KPI tiles ---
    injectKPIs(D);

    // --- 3. Narrative panel ---
    injectNarrativePanel(D);

    // --- 4. Reddit panel ---
    injectRedditPanel(D);

    // --- 5. Platform grid ---
    injectPlatformGrid(D);

    // --- 6. Render charts ---
    renderSentimentBySource();
    renderMoneyControlTrend();
    renderThemes();
    renderUsers();
    renderGoogleStars();
    renderComplaints();
    renderEcomStars();

    // --- 7. Explorer ---
    initExplorer(D);

    // --- 8. Theme toggle ---
    initThemeToggle();
})();

/* ============== KPI tiles ============== */
function injectKPIs(D) {
    const kpis = [
        {
            label: 'Total Data Points',
            value: '895',
            caption: 'Across 10 platforms — Apr 2018 to Jun 2026',
            accent: 'var(--c-text-primary)',
        },
        {
            label: 'E-commerce Negative',
            value: '28.7%',
            caption: '45 of 157 Amazon + Flipkart reviews are negative; quality concerns recurring',
            accent: 'var(--c-negative)',
        },
        {
            label: 'Post-listing IPO Negative',
            value: '59.2%',
            caption: 'Negative share on MoneyControl + Reddit (Apr–Jun 2026, n=346)',
            accent: 'var(--c-negative)',
        },
        {
            label: 'Brand Health (Google)',
            value: '4.1★',
            caption: '37 reviews on Google business profile — 78% positive sentiment',
            accent: 'var(--c-lime-dark)',
        },
    ];

    const grid = document.getElementById('kpi-grid');
    grid.innerHTML = kpis.map(k => `
        <div class="kpi-card" style="--accent: ${k.accent};">
            <div class="kpi-label">${k.label}</div>
            <div class="kpi-value" style="color: ${k.accent};">${k.value}</div>
            <div class="kpi-caption">${k.caption}</div>
        </div>
    `).join('');
}

/* ============== Narrative panel ============== */
function injectNarrativePanel(D) {
    const n = D.meta?.narrative;
    if (!n) return;

    const panel = document.getElementById('narrative-panel');
    panel.innerHTML = `
        <div class="narrative-grid">
            <div class="narrative-col narrative-col-positive">
                <div class="narrative-header">▲ PRE-LISTING (Mar 2026)</div>
                <div class="narrative-row">
                    <span class="narrative-label">Tone</span>
                    <span class="narrative-text">${n.pre_listing.tone}</span>
                </div>
                <div class="narrative-row">
                    <span class="narrative-label">Channels</span>
                    <span class="narrative-text">${n.pre_listing.channels}</span>
                </div>
                <div class="narrative-row">
                    <span class="narrative-label">Themes</span>
                    <span class="narrative-text">${n.pre_listing.themes}</span>
                </div>
                <div class="narrative-row">
                    <span class="narrative-label">Data points</span>
                    <span class="narrative-text">${n.pre_listing.data_points}</span>
                </div>
            </div>
            <div class="narrative-col narrative-col-negative">
                <div class="narrative-header">▼ POST-LISTING (Apr–Jun 2026)</div>
                <div class="narrative-row">
                    <span class="narrative-label">Tone</span>
                    <span class="narrative-text">${n.post_listing.tone}</span>
                </div>
                <div class="narrative-row">
                    <span class="narrative-label">Channels</span>
                    <span class="narrative-text">${n.post_listing.channels}</span>
                </div>
                <div class="narrative-row">
                    <span class="narrative-label">Themes</span>
                    <span class="narrative-text">${n.post_listing.themes}</span>
                </div>
                <div class="narrative-row">
                    <span class="narrative-label">Data points</span>
                    <span class="narrative-text">${n.post_listing.data_points}</span>
                </div>
            </div>
        </div>
    `;
}

/* ============== Reddit panel ============== */
function injectRedditPanel(D) {
    if (!D.reddit) return;
    const r = D.reddit;
    const total = r.total_comments;
    const pos = r.sentiment_breakdown.positive;
    const neu = r.sentiment_breakdown.neutral;
    const neg = r.sentiment_breakdown.negative;

    const panel = document.getElementById('reddit-panel');
    panel.innerHTML = `
        <div class="reddit-stats">
            <div class="reddit-stat">
                <div class="reddit-stat-value">${total}</div>
                <div class="reddit-stat-label">Comments</div>
            </div>
            <div class="reddit-stat">
                <div class="reddit-stat-value" style="color: var(--c-negative);">${r.op_loss_pct}%</div>
                <div class="reddit-stat-label">OP loss vs issue</div>
            </div>
            <div class="reddit-stat">
                <div class="reddit-stat-value">₹${r.current_price}</div>
                <div class="reddit-stat-label">CMP vs ₹${r.op_avg_price}</div>
            </div>
        </div>
        <div class="reddit-bars">
            ${redditBar('Positive', pos, total, 'var(--c-positive)')}
            ${redditBar('Neutral', neu, total, 'var(--c-neutral)')}
            ${redditBar('Negative', neg, total, 'var(--c-negative)')}
        </div>
    `;

    panel.querySelectorAll('.reddit-bar-row').forEach(row => {
        row.addEventListener('click', () => {
            const s = row.getAttribute('data-sentiment');
            if (window.drillReddit) window.drillReddit(s);
        });
    });
}

function redditBar(label, count, total, color) {
    const pct = total ? (count / total * 100).toFixed(0) : 0;
    return `
        <div class="reddit-bar-row reddit-bar-clickable" data-sentiment="${label.toLowerCase()}" title="Click to read ${label.toLowerCase()} comments">
            <div class="reddit-bar-label">${label}</div>
            <div class="reddit-bar-track">
                <div class="reddit-bar-fill" style="width: ${pct}%; background: ${color};"></div>
            </div>
            <div class="reddit-bar-count">${count}</div>
        </div>
    `;
}

/* ============== Platform grid ============== */
function injectPlatformGrid(D) {
    if (!D.meta?.platforms) return;

    // Per-platform sentiment breakdown
    const breakdowns = {
        ambitionbox:      { pos: null, neu: null, neg: null },
        google:           { pos: 29, neu: 2,   neg: 6,  caption: '4.1★ avg · 78% positive' },
        youtube_aeroplane:{ pos: 4,  neu: 2,   neg: 2,  caption: 'Brand-channel only · n=8' },
        youtube_acjk:     { pos: 69, neu: 198, neg: 29, caption: 'Pre-listing positive' },
        reddit:           { pos: 0,  neu: 6,   neg: 17, caption: 'Post-listing reality' },
        quora:            { pos: 1,  neu: 1,   neg: 0,  caption: 'Affiliate/SEO posts' },
        moneycontrol:     { pos: 83, neu: 52,  neg: 188,caption: 'Negative; bias from 1 user (44%)' },
        ecommerce:        { pos: 88, neu: 24,  neg: 45, caption: '28.7% negative · quality concerns' },
        broker_analyst:   { pos: 14, neu: 13,  neg: 6,  caption: 'Apply pre-listing; weak post-list' },
        trade_regulatory: { pos: 6,  neu: 2,   neg: 3,  caption: 'B2B distributors + RHP risks' },
    };

    const grid = document.getElementById('platform-grid');
    grid.innerHTML = D.meta.platforms.map(p => {
        const b = breakdowns[p.id] || {};
        const total = (b.pos || 0) + (b.neu || 0) + (b.neg || 0);
        const segments = total > 0 ? `
            <div class="platform-bar">
                <div class="platform-bar-seg" style="width: ${b.pos/total*100}%; background: var(--c-positive);"></div>
                <div class="platform-bar-seg" style="width: ${b.neu/total*100}%; background: var(--c-neutral);"></div>
                <div class="platform-bar-seg" style="width: ${b.neg/total*100}%; background: var(--c-negative);"></div>
            </div>
            <div class="platform-stats">
                <span>+${b.pos}</span>
                <span>~${b.neu}</span>
                <span>-${b.neg}</span>
            </div>
        ` : '<div class="platform-stats" style="margin-top:1rem;color:var(--c-text-tertiary);">(not sentiment-classified)</div>';

        return `
            <div class="platform-card platform-card-clickable" style="--platform-color: ${p.color};"
                 data-platform-id="${p.id}" data-platform-label="${escapeHtml(p.label)}" tabindex="0" role="button">
                <div class="platform-header">
                    <div class="platform-icon"></div>
                    <div class="platform-label">${p.label}</div>
                </div>
                <div class="platform-type">${p.type}</div>
                <div class="platform-records">${p.records}</div>
                ${segments}
                ${b.caption ? `<div style="margin-top:0.6rem;font-size:0.75rem;color:var(--c-text-secondary);">${b.caption}</div>` : ''}
                <div class="platform-readmore">Click to read records →</div>
            </div>
        `;
    }).join('');

    // Open the drill-down modal for a clicked platform card
    function openCard(card) {
        const id = card.getAttribute('data-platform-id');
        const label = card.getAttribute('data-platform-label');
        if (window.drillPlatform) window.drillPlatform(id, label);
    }
    grid.querySelectorAll('.platform-card-clickable').forEach(card => {
        card.addEventListener('click', () => openCard(card));
        card.addEventListener('keydown', e => {
            if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); openCard(card); }
        });
    });
}

/* ============== Comment explorer ============== */
let EXPLORER_DATA = [];
let EXPLORER_FILTERED = [];
let EXPLORER_PAGE = 0;
const PAGE_SIZE = 25;

function initExplorer(D) {
    // Flatten all comments across sources into a single dataset
    const all = [];

    if (D.google?.reviews) {
        D.google.reviews.forEach(r => {
            if (!r.text || r.text.startsWith('(no text')) return;
            all.push({
                source: 'Google Review',
                date: r.age || '',
                author: r.name,
                text: r.text,
                sentiment: r.sentiment?.toLowerCase() || 'neutral',
            });
        });
    }
    if (D.youtube_aeroplane?.comments) {
        D.youtube_aeroplane.comments.forEach(c => all.push({
            source: 'YouTube — Aeroplane',
            date: c.date,
            author: c.author,
            text: c.text,
            sentiment: c.sentiment.toLowerCase(),
        }));
    }
    if (D.youtube_acjk?.comments) {
        D.youtube_acjk.comments.forEach(c => all.push({
            source: 'YouTube — ACJK IPO',
            date: c.published_date || '',
            author: c.author_name || '',
            text: c.comment_text || '',
            sentiment: 'neutral',  // ACJK YouTube wasn't comment-by-comment classified in extract
        }));
    }
    if (D.reddit?.comments) {
        D.reddit.comments.forEach(c => all.push({
            source: 'Reddit',
            date: '',
            author: c.user,
            text: c.text,
            sentiment: c.sentiment.toLowerCase(),
        }));
    }
    if (D.quora?.entries) {
        D.quora.entries.forEach(e => all.push({
            source: 'Quora',
            date: e.date,
            author: e.author,
            text: e.content,
            sentiment: e.sentiment.toLowerCase(),
        }));
    }
    if (D.moneycontrol?.comments) {
        D.moneycontrol.comments.forEach(c => all.push({
            source: 'MoneyControl',
            date: `${c.Date} ${c.Time || ''}`.trim(),
            author: c.Username,
            text: c.Comment,
            sentiment: (c.Sentiment === 'Bullish') ? 'positive'
                     : (c.Sentiment === 'Bearish') ? 'negative'
                     : 'neutral',
        }));
    }
    if (D.ecommerce?.reviews) {
        D.ecommerce.reviews.forEach(r => all.push({
            source: r.sub === 'Flipkart' ? 'Flipkart' : 'Amazon',
            date: r.date || '',
            author: r.reviewer || '',
            text: `${r.title ? '[' + r.title + '] ' : ''}${r.text || ''}`.trim(),
            sentiment: (r.sentiment || 'neutral').toLowerCase() === 'mixed'
                       ? 'neutral'
                       : (r.sentiment || 'neutral').toLowerCase(),
            stars: r.stars,
        }));
    }
    if (D.broker_analyst?.entries) {
        D.broker_analyst.entries.forEach(e => all.push({
            source: 'Broker / Analyst',
            date: e.date || '',
            author: e.author || e.sub || '',
            text: `${e.title ? '[' + e.title + '] ' : ''}${e.text || ''}`.trim(),
            sentiment: (e.sentiment || 'neutral').toLowerCase() === 'mixed'
                       ? 'neutral'
                       : (e.sentiment || 'neutral').toLowerCase(),
        }));
    }
    if (D.trade_regulatory?.entries) {
        D.trade_regulatory.entries.forEach(e => all.push({
            source: 'Trade / Regulatory',
            date: e.date || '',
            author: e.reviewer || e.sub || '',
            text: `${e.title ? '[' + e.title + '] ' : ''}${e.text || ''}`.trim(),
            sentiment: (e.sentiment || 'neutral').toLowerCase() === 'mixed'
                       ? 'neutral'
                       : (e.sentiment || 'neutral').toLowerCase(),
        }));
    }

    EXPLORER_DATA = all;
    EXPLORER_FILTERED = all;

    // Populate source dropdown
    const sources = [...new Set(all.map(x => x.source))].sort();
    const sel = document.getElementById('explorer-source');
    sources.forEach(s => {
        const opt = document.createElement('option');
        opt.value = s; opt.textContent = s;
        sel.appendChild(opt);
    });

    // Wire up filters
    document.getElementById('explorer-search').addEventListener('input', applyExplorerFilter);
    document.getElementById('explorer-source').addEventListener('change', applyExplorerFilter);
    document.getElementById('explorer-sentiment').addEventListener('change', applyExplorerFilter);
    document.getElementById('explorer-prev').addEventListener('click', () => {
        if (EXPLORER_PAGE > 0) { EXPLORER_PAGE--; renderExplorerTable(); }
    });
    document.getElementById('explorer-next').addEventListener('click', () => {
        const maxPage = Math.ceil(EXPLORER_FILTERED.length / PAGE_SIZE) - 1;
        if (EXPLORER_PAGE < maxPage) { EXPLORER_PAGE++; renderExplorerTable(); }
    });

    renderExplorerTable();
}

function applyExplorerFilter() {
    const q = document.getElementById('explorer-search').value.toLowerCase();
    const source = document.getElementById('explorer-source').value;
    const sent = document.getElementById('explorer-sentiment').value;

    EXPLORER_FILTERED = EXPLORER_DATA.filter(r => {
        if (source && r.source !== source) return false;
        if (sent && r.sentiment !== sent) return false;
        if (q && !(r.text || '').toLowerCase().includes(q) && !(r.author || '').toLowerCase().includes(q)) return false;
        return true;
    });
    EXPLORER_PAGE = 0;
    renderExplorerTable();
}

function renderExplorerTable() {
    const start = EXPLORER_PAGE * PAGE_SIZE;
    const slice = EXPLORER_FILTERED.slice(start, start + PAGE_SIZE);
    const tbody = document.getElementById('explorer-tbody');

    tbody.innerHTML = slice.map((r, i) => {
        const sentClass = `sentiment-${r.sentiment || 'neutral'}`;
        const sentLabel = (r.sentiment || 'neutral').charAt(0).toUpperCase() + (r.sentiment || 'neutral').slice(1);
        const long = r.text && r.text.length > 280;
        return `
            <tr class="explorer-row" data-row="${start + i}" title="Click to read the full record">
                <td><span class="source-pill">${escapeHtml(r.source)}</span></td>
                <td style="white-space: nowrap; color: var(--c-text-secondary);">${escapeHtml(r.date || '—')}</td>
                <td style="white-space: nowrap; font-weight: 500;">${escapeHtml((r.author || '').slice(0, 24))}</td>
                <td>${escapeHtml((r.text || '').slice(0, 280))}${long ? '…' : ''}</td>
                <td><span class="sentiment-pill ${sentClass}">${sentLabel}</span></td>
            </tr>
        `;
    }).join('');

    tbody.querySelectorAll('.explorer-row').forEach(row => {
        row.addEventListener('click', () => {
            const r = EXPLORER_FILTERED[parseInt(row.getAttribute('data-row'), 10)];
            if (r && window.openDrill) {
                window.openDrill(r.source, `${r.author || '—'}${r.date ? ' · ' + r.date : ''}`, [r]);
            }
        });
    });

    const total = EXPLORER_FILTERED.length;
    const showingTo = Math.min(start + PAGE_SIZE, total);
    document.getElementById('explorer-count').textContent =
        total === 0 ? 'No comments match your filters' : `Showing ${start + 1}–${showingTo} of ${total}`;
    document.getElementById('explorer-page').textContent = `Page ${EXPLORER_PAGE + 1} / ${Math.max(1, Math.ceil(total / PAGE_SIZE))}`;
    document.getElementById('explorer-prev').disabled = EXPLORER_PAGE === 0;
    document.getElementById('explorer-next').disabled = showingTo >= total;
}

function escapeHtml(s) {
    if (s == null) return '';
    return String(s).replace(/[&<>"']/g, c => ({
        '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'
    })[c]);
}

/* ============== Theme toggle ============== */
function initThemeToggle() {
    const btn = document.getElementById('theme-toggle');
    const stored = localStorage.getItem('theme');
    if (stored === 'dark') {
        document.documentElement.setAttribute('data-theme', 'dark');
    }
    btn.addEventListener('click', () => {
        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        if (isDark) {
            document.documentElement.removeAttribute('data-theme');
            localStorage.setItem('theme', 'light');
        } else {
            document.documentElement.setAttribute('data-theme', 'dark');
            localStorage.setItem('theme', 'dark');
        }
        // Re-render charts to pick up new theme colors
        setTimeout(() => window.rerenderAllCharts && window.rerenderAllCharts(), 50);
    });
}
