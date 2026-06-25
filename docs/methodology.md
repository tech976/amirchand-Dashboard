# Sentiment classification methodology

How comments were classified across the 7 data sources.

---

## Overview

Sentiment was assigned using a **rule-based classifier** combining English and Hinglish lexicons, with custom IPO-specific signals layered on top. Hand-review was applied for sources with smaller samples (Ambitionbox, YouTube Aeroplane Rice, Quora) where rules would be over-engineering.

Three categories:

- **Positive** — clear approval, praise, recommendation, or bullish view
- **Negative** — clear disapproval, complaint, allegation, or bearish view
- **Neutral** — informational, question, clarification, or sentiment-ambiguous text

For MoneyControl forum data, the source dataset used a finance-native naming: **Bullish / Bearish / Neutral**. These map 1:1 to Positive / Negative / Neutral when aggregated cross-platform.

---

## Lexicons

### English positive terms
`best, good, great, excellent, love, nice, amazing, perfect, quality, recommend, satisfied, fast, easy, beautiful, awesome, superb, fantastic, helpful`

### English negative terms
`bad, worst, fraud, cheat, fake, scam, terrible, awful, hate, useless, bogus, slow, broken, defective, disappointed, regret`

### Hinglish positive terms
`acha, achha, badhiya, mast, jhakaas, behatreen, sahi, kamaal, zabardast, top, badiya`

### Hinglish negative terms
`bekar, ganda, fraud, chor, lootera, faltu, bakwaas, ghatiya, dukhi, paisa duba (sank money), garib bana diya (made me poor)`

### IPO-specific bullish signals
`apply, subscribe, buy, accumulate, long, hold, bull, target, GMP positive, oversubscribed, demand, rocket, multibagger`

### IPO-specific bearish signals
`avoid, sell, exit, dump, dud, overpriced, weak, fakir chand (IPO meme), pump and dump, paid review, SEBI should, listing flop`

---

## Negation handling

The classifier reverses sentiment polarity when a negation token precedes a sentiment token within a 4-word window:

`not bad` → positive (negation of negative)
`nahi acha` → negative (negation of positive)
`won't recommend` → negative

Negation tokens: `not, no, never, nahi, nai, mat, na, don't, doesn't, won't, can't`

---

## Per-source approach

### Ambitionbox (6 reviews)
- Hand-reviewed. Sample too small for rules.
- Parameter ratings (overall, salary, culture, etc.) supplement the text-based sentiment.

### Google Reviews (37 reviews)
- Combination of star rating + review text.
- Star-only reviews (no text) classified by rating: 4-5★ → Positive, 3★ → Neutral, 1-2★ → Negative.
- One mixed case flagged: `Suman Kumar Roy` — text says "Super best" but rated 2★. Classified as Negative based on rating.

### YouTube — Aeroplane Rice brand channel (8 comments)
- Hand-reviewed. Includes Hinglish slang (`khila khila`, `badhiya`, `lootera`) which is in the lexicon.
- Two negative comments flagged:
  - `@patakha2693` (Sep 2023): fraud allegation about pricing
  - `@dannydilbag7565` (Apr 2026): IPO-spillover comment

### YouTube — ACJK IPO (296 comments)
- Rule-based classification with IPO-specific signals.
- Counts: 69 positive, 198 neutral, 29 negative.
- The high neutral share reflects that most IPO-discussion comments are informational ("GMP today?", "Subscribed?") rather than opinionated.

### Reddit r/IPO_India thread (23 comments)
- Hand-reviewed. Thread is concentrated and high-signal.
- One thread, post-listing. OP is at -43.5% loss; most replies commiserate or recommend exit.

### Quora (2 entries)
- Hand-reviewed. Both are pre-listing affiliate-style posts. One is neutral (informational), one is bullish.

### MoneyControl Forum (323 comments)
- Pre-classified in the source dataset using Bullish / Bearish / Neutral + 6 themes (Price Target, Fundamentals/News, Fraud/Governance, Discussion, Manipulation/Operators, Insult/Junk).

---

## Known limitations

1. **Sarcasm** — rule-based classifiers struggle with sarcastic positive phrasing (e.g., "Welcome to the long-term investor club" — meant negatively). These were hand-corrected for Reddit.

2. **Sample sizes** — Quora (n=2) and YouTube Aeroplane Rice (n=8) are too small for headline statistics. They're directional only.

3. **User concentration on MoneyControl** — a single user (`rajbha73`) posted 44% of all MoneyControl comments. The raw "58% bearish" headline overstates community consensus; adjusted for this skew, sentiment is closer to 42% bearish vs 40% bullish.

4. **Pre/post listing aggregation** — the dashboard's "Pre-listing IPO Sentiment 23.5%" combines YouTube ACJK IPO + Quora (n=298). The "Post-listing IPO Bearish 59.2%" combines MoneyControl + Reddit (n=346). These windows don't perfectly map to the listing date (Apr 2, 2026) — they reflect when commentary clustered.

5. **No per-comment classification for ACJK IPO YouTube** — the Excel report had aggregate counts only (69/198/29). The Explorer table shows those comments as "neutral" placeholder. To get per-comment sentiment, run a classifier over `data/youtube_acjk_ipo.json`.

---

## Cross-source narrative (for context)

The data tells a two-act story:

**Act 1 — Pre-listing (Mar 2026):** YouTube influencer ecosystem + Quora affiliate posts pushed the issue. Themes were `apply`, `subscribe`, `HNI 4.61x`, `GMP positive`.

**Act 2 — Post-listing (Apr-Jun 2026):** Reddit + MoneyControl flipped sharply negative. Themes became `fakir chand` (meme renaming the company), `pump and dump`, `paid YouTube reviews`, `SEBI should not allow`.

The brand-channel YouTube data (8 comments) sits across both acts: 6 historical comments are positive product affection, 2 recent comments (Sep 2023 fraud allegation, Apr 2026 IPO spillover) point to issues now leaking onto the brand's own owned media.

---

*DigiVeritaz · Internal methodology documentation*
