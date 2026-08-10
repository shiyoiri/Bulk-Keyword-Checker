// content.js — injected into the target page, performs the actual search

let synonymMap = null;
let synonymLoading = null;

// ── Load synonym map (lazy, cached) ──────────────────────────
async function loadSynonyms() {
  if (synonymMap) return synonymMap;
  if (synonymLoading) return synonymLoading;

  synonymLoading = (async () => {
    try {
      const url = chrome.runtime.getURL('synonyms.json');
      const resp = await fetch(url);
      if (resp.ok) {
        const raw = await resp.json();
        // Convert all keys to lowercase for case-insensitive lookup
        synonymMap = {};
        for (const [key, aliases] of Object.entries(raw)) {
          synonymMap[key.toLowerCase()] = aliases;
        }
        console.log(`[BKC] Synonym map loaded: ${Object.keys(synonymMap).length} entries`);
      } else {
        synonymMap = {};
      }
    } catch (e) {
      console.warn('[BKC] Failed to load synonym map:', e.message);
      synonymMap = {};
    }
    return synonymMap;
  })();

  return synonymLoading;
}

// ── Split keyword into sub-tokens by brackets/parentheses ──
function splitTokens(kw) {
  const parts = kw.split(/[\[\]()（）【】{}\/]+/).filter(Boolean);
  const tokens = new Set();
  tokens.add(kw);
  for (const p of parts) {
    const t = p.trim();
    if (t) tokens.add(t);
  }
  if (parts.length > 1) {
    const merged = parts.map(p => p.trim()).join('');
    if (merged) tokens.add(merged);
  }
  return [...tokens];
}

// ── Check if any token appears in page text ──────────────────
function anyTokenInPage(tokens, lowerText) {
  for (const t of tokens) {
    if (lowerText.includes(t.toLowerCase())) return true;
  }
  return false;
}

// ── Smart match with synonym expansion ───────────────────────
async function smartSearch(keywords, lowerText) {
  await loadSynonyms();
  const found = [];

  for (const kw of keywords) {
    const kwLower = kw.toLowerCase();

    // 1. Check if keyword or its tokens are in the synonym map
    const tokens = splitTokens(kw);
    const allSearchTerms = new Set(tokens);

    for (const token of tokens) {
      const group = synonymMap[token.toLowerCase()];
      if (group) {
        // Add all synonyms from this group
        for (const syn of group) {
          allSearchTerms.add(syn);
          // Also add bracket-split tokens of each synonym
          for (const st of splitTokens(syn)) {
            allSearchTerms.add(st);
          }
        }
      }
    }

    // 2. Check if ANY search term appears in the page
    const matched = anyTokenInPage([...allSearchTerms], lowerText);
    if (matched) found.push(kw);
  }

  return found;
}

// ── Message handler ─────────────────────────────────────────
chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message.type !== 'search') return false;

  const { keywords, smartMatch } = message;
  const start = performance.now();

  (async () => {
    try {
      const pageText = document.body.innerText || '';
      const lowerText = pageText.toLowerCase();

      let found;
      if (smartMatch) {
        found = await smartSearch(keywords, lowerText);
      } else {
        // Exact matching (no synonym, no token split)
        found = [];
        for (const kw of keywords) {
          if (lowerText.includes(kw.toLowerCase())) {
            found.push(kw);
          }
        }
      }

      const timeMs = Math.round(performance.now() - start);
      sendResponse({ found, timeMs });
    } catch (err) {
      sendResponse({ found: [], timeMs: 0, error: err.message });
    }
  })();

  return true; // async response
});
