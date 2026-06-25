/**
 * drilldown.js — Click-to-read detail layer.
 *
 * Every chart bar/segment, platform card and side panel becomes clickable.
 * Clicking opens a modal that lists the underlying records (full text,
 * author, date, sentiment, stars, theme…) pulled live from window.DATA.
 *
 * Public API:
 *   openDrill(title, subtitle, records)   — show a list of normalized records
 *   drill*(...)                            — builders used by charts.js / main.js
 *
 * A "record" is a plain object: { source, date, author, text, sentiment, stars?, meta? }
 */

/* ---------- helpers ---------- */
function dEsc(s) {
    if (s == null) return '';
    return String(s).replace(/[&<>"']/g, c => ({
        '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    })[c]);
}

function mcSentiment(s) {
    return s === 'Bullish' ? 'positive' : s === 'Bearish' ? 'negative' : 'neutral';
}

function normSent(s) {
    s = (s || 'neutral').toLowerCase();
    if (s === 'mixed') return 'neutral';
    if (s === 'bullish') return 'positive';
    if (s === 'bearish') return 'negative';
    return (s === 'positive' || s === 'negative') ? s : 'neutral';
}

/* ---------- record builders (live from window.DATA) ---------- */

function recMoneyControl() {
    const D = window.DATA;
    if (!D.moneycontrol?.comments) return [];
    return D.moneycontrol.comments.map(c => ({
        source: 'MoneyControl',
        date: `${c.Date || ''} ${c.Time || ''}`.trim(),
        rawDate: c.Date || '',
        author: c.Username || '',
        text: c.Comment || '',
        sentiment: mcSentiment(c.Sentiment),
        meta: [c.Theme, c['Member Tier'] && `${c['Member Tier']} tier`].filter(Boolean),
    }));
}

function recGoogle() {
    const D = window.DATA;
    if (!D.google?.reviews) return [];
    return D.google.reviews.map(r => ({
        source: 'Google Review',
        date: r.age || '',
        author: r.name || '',
        text: r.text || '(no text)',
        sentiment: normSent(r.sentiment),
        stars: r.stars,
    }));
}

function recEcom() {
    const D = window.DATA;
    if (!D.ecommerce?.reviews) return [];
    return D.ecommerce.reviews.map(r => ({
        source: r.sub === 'Flipkart' ? 'Flipkart' : 'Amazon',
        date: r.date || '',
        author: r.reviewer || '',
        text: `${r.title ? '[' + r.title + '] ' : ''}${r.text || ''}`.trim(),
        sentiment: normSent(r.sentiment),
        stars: r.stars,
        meta: [r.product].filter(Boolean),
    }));
}

function recReddit() {
    const D = window.DATA;
    if (!D.reddit?.comments) return [];
    return D.reddit.comments.map(c => ({
        source: 'Reddit',
        date: '',
        author: c.user || '',
        text: c.text || '',
        sentiment: normSent(c.sentiment),
        meta: [c.is_op ? 'OP' : null, c.theme].filter(Boolean),
    }));
}

function recYoutubeAcjk() {
    const D = window.DATA;
    if (!D.youtube_acjk?.comments) return [];
    return D.youtube_acjk.comments.map(c => ({
        source: 'YouTube — ACJK IPO',
        date: c.published_date || '',
        author: c.author_name || '',
        text: c.comment_text || '',
        sentiment: 'neutral',
    }));
}

function recYoutubeAero() {
    const D = window.DATA;
    if (!D.youtube_aeroplane?.comments) return [];
    return D.youtube_aeroplane.comments.map(c => ({
        source: 'YouTube — Aeroplane',
        date: c.date || '',
        author: c.author || '',
        text: c.text || '',
        sentiment: normSent(c.sentiment),
    }));
}

function recQuora() {
    const D = window.DATA;
    if (!D.quora?.entries) return [];
    return D.quora.entries.map(e => ({
        source: 'Quora',
        date: e.date || '',
        author: e.author || '',
        text: e.content || '',
        sentiment: normSent(e.sentiment),
    }));
}

function recBroker() {
    const D = window.DATA;
    if (!D.broker_analyst?.entries) return [];
    return D.broker_analyst.entries.map(e => ({
        source: 'Broker / Analyst',
        date: e.date || '',
        author: e.author || e.sub || '',
        text: `${e.title ? '[' + e.title + '] ' : ''}${e.text || ''}`.trim(),
        sentiment: normSent(e.sentiment),
    }));
}

function recTrade() {
    const D = window.DATA;
    if (!D.trade_regulatory?.entries) return [];
    return D.trade_regulatory.entries.map(e => ({
        source: 'Trade / Regulatory',
        date: e.date || '',
        author: e.reviewer || e.sub || '',
        text: `${e.title ? '[' + e.title + '] ' : ''}${e.text || ''}`.trim(),
        sentiment: normSent(e.sentiment),
    }));
}

// Maps a "Sentiment by source" chart label -> builder fn
const SOURCE_BUILDERS = {
    'Google Review':                    recGoogle,
    'YouTube — Aeroplane':              recYoutubeAero,
    'E-commerce (Amazon+Flipkart)':     recEcom,
    'YouTube — ACJK IPO':               recYoutubeAcjk,
    'Broker & Analyst':                 recBroker,
    'Trade & Regulatory':               recTrade,
    'Reddit r/IPO_India':               recReddit,
    'Quora':                            recQuora,
    'MoneyControl Forum':               recMoneyControl,
};

// Maps a platform-card id -> builder fn
const PLATFORM_BUILDERS = {
    google:            recGoogle,
    youtube_aeroplane: recYoutubeAero,
    youtube_acjk:      recYoutubeAcjk,
    reddit:            recReddit,
    quora:             recQuora,
    moneycontrol:      recMoneyControl,
    ecommerce:         recEcom,
    broker_analyst:    recBroker,
    trade_regulatory:  recTrade,
};

/* ---------- drill builders called by charts / cards ---------- */

window.drillSourceSentiment = function (chartLabel, sentiment) {
    const build = SOURCE_BUILDERS[chartLabel];
    if (!build) return;
    let recs = build();
    if (sentiment) recs = recs.filter(r => r.sentiment === sentiment);
    const sLabel = sentiment ? cap(sentiment) + ' ' : '';
    openDrill(`${chartLabel}`, `${sLabel}records — ${recs.length} item${recs.length === 1 ? '' : 's'}`, recs);
};

window.drillMCDay = function (date, sentiment) {
    let recs = recMoneyControl().filter(r => r.rawDate === date);
    if (sentiment) recs = recs.filter(r => r.sentiment === sentiment);
    openDrill('MoneyControl — ' + date, `${sentiment ? cap(sentiment) + ' ' : ''}comments on this day — ${recs.length}`, recs);
};

window.drillMCTheme = function (theme) {
    const recs = recMoneyControl().filter(r => (r.meta[0] || '') === theme);
    openDrill('Theme: ' + theme, `MoneyControl comments tagged "${theme}" — ${recs.length}`, recs);
};

window.drillMCUser = function (username, sentiment) {
    let recs = recMoneyControl().filter(r => r.author === username);
    if (sentiment) recs = recs.filter(r => r.sentiment === sentiment);
    openDrill('User: ' + username, `${sentiment ? cap(sentiment) + ' ' : ''}posts by ${username} — ${recs.length}`, recs);
};

window.drillGoogleStar = function (star) {
    const recs = recGoogle().filter(r => Math.round(r.stars) === star);
    openDrill(`Google Reviews — ${star}★`, `${recs.length} review${recs.length === 1 ? '' : 's'} at ${star} star`, recs);
};

window.drillEcomStar = function (star) {
    const recs = recEcom().filter(r => Math.round(r.stars) === star);
    openDrill(`E-commerce — ${star}★`, `${recs.length} review${recs.length === 1 ? '' : 's'} at ${star} star`, recs);
};

window.drillEcomComplaint = function (theme, detail) {
    // No per-record link in data; show negative e-commerce reviews + the theme note.
    const recs = recEcom().filter(r => r.sentiment === 'negative');
    openDrill('Complaint: ' + theme, detail || `Negative e-commerce reviews — ${recs.length}`, recs);
};

window.drillReddit = function (sentiment) {
    let recs = recReddit();
    if (sentiment) recs = recs.filter(r => r.sentiment === sentiment);
    openDrill('Reddit r/IPO_India', `${sentiment ? cap(sentiment) + ' ' : ''}comments — ${recs.length}`, recs);
};

window.drillPlatform = function (platformId, label) {
    const build = PLATFORM_BUILDERS[platformId];
    if (!build) {
        openDrill(label || platformId, 'No per-record data available for this platform.', []);
        return;
    }
    const recs = build();
    openDrill(label || platformId, `All records — ${recs.length} item${recs.length === 1 ? '' : 's'}`, recs);
};

function cap(s) { return s.charAt(0).toUpperCase() + s.slice(1); }

/* ---------- modal rendering ---------- */
let DRILL_RECORDS = [];

window.openDrill = function (title, subtitle, records) {
    DRILL_RECORDS = records || [];
    document.getElementById('drill-title').textContent = title;
    document.getElementById('drill-subtitle').textContent = subtitle || '';
    const search = document.getElementById('drill-search');
    search.value = '';
    search.style.display = DRILL_RECORDS.length > 6 ? '' : 'none';
    renderDrillList('');
    const overlay = document.getElementById('drill-overlay');
    overlay.hidden = false;
    document.body.style.overflow = 'hidden';
    requestAnimationFrame(() => overlay.classList.add('open'));
};

function closeDrill() {
    const overlay = document.getElementById('drill-overlay');
    overlay.classList.remove('open');
    document.body.style.overflow = '';
    setTimeout(() => { overlay.hidden = true; }, 180);
}

function renderDrillList(query) {
    const q = (query || '').toLowerCase();
    const body = document.getElementById('drill-body');
    const list = q
        ? DRILL_RECORDS.filter(r =>
            (r.text || '').toLowerCase().includes(q) ||
            (r.author || '').toLowerCase().includes(q))
        : DRILL_RECORDS;

    document.getElementById('drill-count').textContent =
        `${list.length} of ${DRILL_RECORDS.length} shown`;

    if (!list.length) {
        body.innerHTML = `<div class="drill-empty">No records to show.</div>`;
        return;
    }

    body.innerHTML = list.map(r => {
        const sent = r.sentiment || 'neutral';
        const stars = (r.stars != null && !isNaN(r.stars))
            ? `<span class="drill-stars">${'★'.repeat(Math.round(r.stars))}${'☆'.repeat(Math.max(0, 5 - Math.round(r.stars)))}</span>` : '';
        const meta = (r.meta && r.meta.length)
            ? r.meta.map(m => `<span class="drill-tag">${dEsc(m)}</span>`).join('') : '';
        return `
            <div class="drill-record">
                <div class="drill-record-top">
                    <span class="source-pill">${dEsc(r.source)}</span>
                    ${r.author ? `<span class="drill-author">${dEsc(r.author)}</span>` : ''}
                    ${r.date ? `<span class="drill-date">${dEsc(r.date)}</span>` : ''}
                    ${stars}
                    <span class="sentiment-pill sentiment-${sent}">${cap(sent)}</span>
                </div>
                <div class="drill-record-text">${dEsc(r.text) || '<em>(no text)</em>'}</div>
                ${meta ? `<div class="drill-record-meta">${meta}</div>` : ''}
            </div>
        `;
    }).join('');
}

/* ---------- wire modal controls (runs immediately; elements exist in DOM) ---------- */
(function wireDrillControls() {
    function attach() {
        const overlay = document.getElementById('drill-overlay');
        if (!overlay) { return; }
        document.getElementById('drill-close').addEventListener('click', closeDrill);
        overlay.addEventListener('click', e => { if (e.target === overlay) closeDrill(); });
        document.addEventListener('keydown', e => {
            if (e.key === 'Escape' && !overlay.hidden) closeDrill();
        });
        document.getElementById('drill-search').addEventListener('input', e => renderDrillList(e.target.value));
    }
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', attach);
    } else {
        attach();
    }
})();
