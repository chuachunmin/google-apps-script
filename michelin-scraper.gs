function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Michelin Scraper')
    .addItem('Scrape Michelin Restaurants', 'scrapeMichelinFinal')
    .addToUi();
}

function scrapeMichelinFinal() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt(
    'Enter a Michelin listing URL (with or without /selection/)',
    'e.g. https://guide.michelin.com/sg/en/tokyo-region/restaurants',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const input = (resp.getResponseText() || '').trim().replace(/\/+$/, '');
  if (!/^https?:\/\/guide\.michelin\.com\//i.test(input)) {
    ui.alert('Please enter a valid Michelin Guide URL starting with https://guide.michelin.com/');
    return;
  }

  const sh = SpreadsheetApp.getActiveSheet();
  const tabName = makeTabName_(input);
  sh.setName(tabName);
  sh.clear();
  sh.appendRow(['Name', 'URL', 'Distinction', 'Address']);

  const origin = getOrigin_(input);
  const bases = dedupe_([input, insertSelection_(input)]);
  const categories = [
    { path: '3-stars-michelin', label: '3 Stars' },
    { path: '2-stars-michelin', label: '2 Stars' },
    { path: '1-star-michelin', label: '1 Star' },
    { path: 'bib-gourmand', label: 'Bib Gourmand' },
    { path: 'the-plate-michelin', label: 'Selected' },
  ];

  const infoByUrl = new Map();

  try {
    for (const base of bases) {
      for (const cat of categories) {
        const catBase = `${base}/${cat.path}`;
        const first = fetchHtml_(catBase);
        if (first.status !== 200 || !first.html) continue;

        const lastPage = getLastPageFromHtml_(first.html) || 1;
        for (let p = 1; p <= lastPage; p++) {
          const pageUrl = p === 1 ? catBase : `${catBase}/page/${p}`;
          const res = p === 1 ? first : fetchHtml_(pageUrl);
          if (res.status !== 200 || !res.html) break;

          const items = extractRestaurantsFromListing_(res.html, origin);
          for (const r of items) {
            if (!infoByUrl.has(r.url)) {
              const address = scrapeAddress_(r.url);
              infoByUrl.set(r.url, { name: r.name, url: r.url, distinction: cat.label, address });
              sh.appendRow([r.name, r.url, cat.label, address]);
              SpreadsheetApp.flush();
              Utilities.sleep(120);
            }
          }
        }
      }
    }

    ui.alert(`✅ Done! Scraped ${infoByUrl.size} restaurants.`);
  } catch (e) {
    ui.alert('❌ Error: ' + e.message);
  }
}

/* ----------------- Helpers ----------------- */

function fetchHtml_(url) {
  try {
    const resp = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (AppsScript Michelin Scraper)' },
    });
    return { status: resp.getResponseCode(), html: resp.getContentText() };
  } catch (e) {
    return { status: 0, html: '' };
  }
}

function extractRestaurantsFromListing_(html, origin) {
  const out = [];
  const re = /<a[^>]+href="([^"]*\/restaurant\/[^"]+)"[^>]*>([\s\S]*?)<\/a>/gi;
  let m;
  while ((m = re.exec(html)) !== null) {
    const abs = toAbsolute_(m[1], origin);
    if (!/^https?:\/\/guide\.michelin\.com\//i.test(abs)) continue;
    const block = m[2].replace(/\n+/g, ' ');
    if (/Reserve|Book|Map/i.test(block)) continue;

    const name =
      (block.match(/<h3[^>]*>([\s\S]*?)<\/h3>/i) || [])[1] ||
      (block.match(/card__menu-content--title[^>]*>([\s\S]*?)<\/div>/i) || [])[1] ||
      block.replace(/<[^>]+>/g, '');
    const clean = decodeEntities_(name).replace(/\s+/g, ' ').trim();
    if (clean) out.push({ name: clean, url: abs });
  }
  return out;
}

function scrapeAddress_(url) {
  const res = fetchHtml_(url);
  if (res.status !== 200 || !res.html) return '';
  const html = res.html;

  // JSON-LD (preferred)
  const ldAll = html.match(/<script[^>]*application\/ld\+json[^>]*>([\s\S]*?)<\/script>/gi) || [];
  for (const s of ldAll) {
    const m = s.match(/<script[^>]*>([\s\S]*?)<\/script>/i);
    if (!m) continue;
    try {
      const obj = JSON.parse(m[1]);
      const addr = findAddressInJSONLD_(obj);
      if (addr) return addr;
    } catch (_) {}
  }

  // fallback visible
  const m2 = html.match(/<div[^>]*class="[^"]*(address|street|poi-address)[^"]*"[^>]*>([\s\S]*?)<\/div>/i);
  return m2 ? stripTags_(m2[2]).trim() : '';
}

function findAddressInJSONLD_(obj) {
  const stack = [obj];
  while (stack.length) {
    const cur = stack.pop();
    if (!cur) continue;
    if (Array.isArray(cur)) { for (const x of cur) stack.push(x); continue; }
    if (typeof cur === 'object') {
      if (cur.address && typeof cur.address === 'object') {
        const a = cur.address;
        const parts = [a.streetAddress, a.postalCode, a.addressLocality, a.addressRegion, a.addressCountry].filter(Boolean);
        if (parts.length) return parts.join(', ');
      }
      if (cur['@graph']) stack.push(cur['@graph']);
      for (const k in cur) if (typeof cur[k] === 'object') stack.push(cur[k]);
    }
  }
  return '';
}

/* ------------ Utilities ------------ */

function makeTabName_(url) {
  const m = url.match(/\/([^\/?#]+)\/restaurants?$/i);
  const name = m ? m[1].replace(/-/g, ' ') : 'Michelin';
  const clean = name.charAt(0).toUpperCase() + name.slice(1);
  return `Michelin - ${clean}`;
}

function insertSelection_(url) {
  if (/\/selection\//i.test(url)) return url;
  const m = url.match(/^(https?:\/\/[^/]+)\/(.*)$/i);
  if (!m) return url;
  const origin = m[1];
  const parts = (m[2] || '').split('/').filter(Boolean);
  let idx = 0;
  if (parts.length >= 2 && parts[0].length <= 5 && parts[1].length <= 5) idx = 2;
  parts.splice(idx, 0, 'selection');
  return origin + '/' + parts.join('/');
}

function getOrigin_(url) {
  const m = url.match(/^(https?:\/\/[^/]+)/i);
  return m ? m[1] : 'https://guide.michelin.com';
}

function getLastPageFromHtml_(html) {
  let max = 1;
  const re = /href="[^"]*\/page\/(\d+)"/gi;
  let m;
  while ((m = re.exec(html)) !== null) {
    const n = parseInt(m[1], 10);
    if (!isNaN(n) && n > max) max = n;
  }
  return max;
}

function toAbsolute_(href, origin) {
  if (/^https?:\/\//i.test(href)) return href;
  if (href.startsWith('//')) return 'https:' + href;
  if (href.startsWith('/')) return origin + href;
  return origin.replace(/\/+$/, '') + '/' + href.replace(/^\/+/, '');
}

function stripTags_(s) {
  return s
    ? s.replace(/<script[\s\S]*?<\/script>/gi, '')
        .replace(/<style[\s\S]*?<\/style>/gi, '')
        .replace(/<[^>]+>/g, ' ')
        .replace(/\s+/g, ' ')
    : '';
}

function decodeEntities_(s) {
  return s
    ? s
        .replace(/&amp;/g, '&')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&#39;/g, "'")
    : '';
}

function dedupe_(arr) {
  const seen = new Set();
  const out = [];
  for (const x of arr) if (!seen.has(x)) (seen.add(x), out.push(x));
  return out;
}
