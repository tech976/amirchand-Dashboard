/**
 * data-loader.js — Loads all dashboard data files in parallel.
 * Exposes window.DATA after loading.
 */

window.DATA = {
    meta: null,
    ambitionbox: null,
    google: null,
    youtube_aeroplane: null,
    youtube_acjk: null,
    reddit: null,
    quora: null,
    moneycontrol: null,
    ecommerce: null,
    broker_analyst: null,
    trade_regulatory: null,
};

window.dataReady = (async function loadAll() {
    const sources = [
        ['meta', 'data/dashboard_meta.json'],
        ['ambitionbox', 'data/ambitionbox.json'],
        ['google', 'data/google_reviews.json'],
        ['youtube_aeroplane', 'data/youtube_aeroplane.json'],
        ['youtube_acjk', 'data/youtube_acjk_ipo.json'],
        ['reddit', 'data/reddit.json'],
        ['quora', 'data/quora.json'],
        ['moneycontrol', 'data/moneycontrol.json'],
        ['ecommerce', 'data/ecommerce.json'],
        ['broker_analyst', 'data/broker_analyst.json'],
        ['trade_regulatory', 'data/trade_regulatory.json'],
    ];

    await Promise.all(sources.map(async ([key, path]) => {
        try {
            const res = await fetch(path);
            if (!res.ok) throw new Error(`HTTP ${res.status}`);
            window.DATA[key] = await res.json();
        } catch (e) {
            console.error(`Failed to load ${path}:`, e);
            window.DATA[key] = null;
        }
    }));

    console.log('All data loaded:', window.DATA);
    return window.DATA;
})();
