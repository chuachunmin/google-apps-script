function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Michelin Scraper')
    .addItem('Scrape by Category Paths', 'scrapeMichelinByCategoryFlexible')
    .addToUi();
}

function scrapeMichelinByCategoryFlexible() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt(
    'Enter a Michelin listing URL (with or without /selection/)',
    'e.g. https://guide.michelin.com/sg/en/pulau-pinang/restaurants',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const inputBase = (resp.getResponseText() || '').trim().replace(/\/+$/, '');
  if (!/^https?:\/\/guide\.michelin\.com\//i.test(inputBase)) {
    ui.alert('Please enter a Michelin Guide URL starting with https://guide.michelin.com/');
    return;
  }

  const sh = SpreadsheetApp.getActiveSheet();
  sh.clear();
  sh.appendRow(['Name', 'URL', 'Distinction', 'Address']);

  // Categories to try in priority order
  const categories = [
    { path: '3-stars-michelin', label: '3 Stars', priority: 3 },
    { path: '2-stars-michelin', label: '2 Stars', priority: 2 },
    { path: '1-star-michelin', label: '1 Star',  priority: 1 },
    { path: 'bib-gourmand',    label: 'Bib Gourmand', priority: 0 },
    { path: 'the-plate-michelin', label: 'Selected', priority: -1 }
  ];

  // Candidate bases: original + version with /selection/ inserted
  const bases = dedupe_([inputBase, insertSelection_(inputBase)]);
  const origin = getOrigin_(inputBase);

  // Scope derived from the base URL
  const areaSlug = getAreaSlug_(inputBase); // e.g. "pulau-pinang"
  const areaHints = buildAreaHints_(areaSlug); // e.g. ["pulau pinang","penang","george town"]

  const infoByUrl = new Map(); // url -> {name,url,distinction,priority}

  try {
    toast_('Scanning categories…', 3);

    let pagesScanned = 0;
    for (const base of bases) {
      for (const cat of categories) {
        const catBase = `${base}/${cat.path}`;
        const first = fetchHtml_(catBase);
        if (first.status !== 200 || !first.html) continue;

        const lastPage = getLastPageFromHtml_(first.html) || 1;

        for (let p = 1; p <= lastPage; p++) {
          const pageUrl = (p === 1) ? catBase : `${catBase}/page/${p}`;
          const res = (p === 1) ? first : fetchHtml_(pageUrl);
          if (res.status !== 200 || !res.html) break;

          // PRIMARY: keep only links whose path contains the areaSlug BEFORE /restaurant/
          const items = extractRestaurantsFromListing_(res.html, origin, areaSlug);
          for (const r of items) {
            const prev = infoByUrl.get(r.url);
            if (!prev || cat.priority > prev.priority) {
              infoByUrl.set(r.url, { name: r.name, url: r.url, distinction: cat.label, priority: cat.priority });
            }
          }

          pagesScanned++;
          if (pagesScanned % 3 === 0) Utilities.sleep(500);
        }
      }
    }

    // If we ended up with 0 (structure variance), do a RELAXED pass (no area filter on listing)
    if (infoByUrl.size === 0) {
      toast_('No items via strict filter — retrying with relaxed listing filter…', 4);
      for (const base of bases) {
        for (const cat of categories) {
          const catBase = `${base}/${cat.path}`;
          const first = fetchHtml_(catBase);
          if (first.status !== 200 || !first.html) continue;

          const lastPage = getLastPageFromHtml_(first.html) || 1;
          for (let p = 1; p <= lastPage; p++) {
            const pageUrl = (p === 1) ? catBase : `${catBase}/page/${p}`;
            const res = (p === 1) ? first : fetchHtml_(pageUrl);
            if (res.status !== 200 || !res.html) break;

            const items = extractRestaurantsFromListing_(res.html, origin, ''); // no area filter
            for (const r of items) {
              const prev = infoByUrl.get(r.url);
              if (!prev || cat.priority > prev.priority) {
                infoByUrl.set(r.url, { name: r.name, url: r.url, distinction: cat.label, priority: cat.priority });
              }
            }
            Utilities.sleep(300);
          }
        }
      }
    }

    // Enrich + HARD FILTER by country/region hints to remove Singapore
    const ordered = Array.from(infoByUrl.values())
      .sort((a, b) => (b.priority - a.priority) || a.name.localeCompare(b.name));

    let kept = 0;
    for (const rec of ordered) {
      const meta = scrapeMeta_(rec.url); // {address,country,region,locality}
      if (!passesAreaCheck_(meta, areaHints)) continue; // drop non-Penang / non-Malaysia
      sh.appendRow([rec.name, rec.url, rec.distinction, meta.address || '']);
      SpreadsheetApp.flush();
      Utilities.sleep(80);
      kept++;
    }

    toast_(`✅ Done! Kept ${kept} restaurants for ${areaSlug || 'target area'}.`, 5);
    SpreadsheetApp.getUi().alert(`✅ Done! Kept ${kept} restaurants for ${areaSlug || 'target area'}.`);
  } catch (e) {
    SpreadsheetApp.getUi().alert('❌ Error: ' + (e && e.message ? e.message : e));
  }
}

/* ---------------- Scope helpers ---------------- */

function getAreaSlug_(baseUrl) {
  try {
    const u = new URL(baseUrl);
    // Expect: /{loc1}/{loc2}/{area}/restaurants
    const parts = u.pathname.replace(/^\/+|\/+$/g, '').split('/');
    return parts[2] || ''; // area segment after locale pair
  } catch (_) { return ''; }
}

function buildAreaHints_(areaSlug) {
  const base = (areaSlug || '').replace(/-/g, ' ').trim();
  const hints = new Set();
  if (base) hints.add(base);
  // Common alternates for Penang
  if (/pulau pinang/i.test(base) || /penang/i.test(base)) {
    hints.add('penang');
    hints.add('pulau pinang');
    hints.add('george town'); // major locality used in many addresses
  }
  // Always include country hint
  hints.add('malaysia');
  hints.add('my');
  return Array.from(hints);
}

/* ---------------- Listing extraction ---------------- */

function extractRestaurantsFromListing_(html, origin, areaSlug) {
  const out = [];
  const re = /<a[^>]+href="([^"]*\/restaurant\/[^"]+)"[^>]*>([\s\S]*?)<\/a>/gi;
  let m;
  while ((m = re.exec(html)) !== null) {
    const abs = toAbsolute_(m[1], origin);
    if (!/^https?:\/\/guide\.michelin\.com\//i.test(abs)) continue;

    // If an area slug is provided, require it to appear BEFORE "/restaurant/"
    if (areaSlug) {
      try {
        const p = new URL(abs).pathname; // e.g. /sg/en/pulau-pinang/restaurant/...
        const slugIdx = p.toLowerCase().indexOf('/' + areaSlug.toLowerCase() + '/');
        const restIdx = p.toLowerCase().indexOf('/restaurant/');
        if (slugIdx === -1 || (restIdx !== -1 && slugIdx > restIdx)) continue;
      } catch (_) { continue; }
    }

    const block = m[2].replace(/\n+/g, ' ');
    if (/Reserve a table|Book|Map/i.test(block)) continue;

    const name =
      (block.match(/<h3[^>]*>([\s\S]*?)<\/h3>/i) || [])[1] ||
      (block.match(/card__menu-content--title[^>]*>([\s\S]*?)<\/div>/i) || [])[1] ||
      (block.match(/class="[^"]*(poi-card|card__title)[^"]*"[^>]*>([\s\S]*?)<\/(?:h\d|div)>/i) || [])[2] ||
      block.replace(/<[^>]+>/g, '');
    const cleanName = decodeEntities_(name).replace(/\s+/g, ' ').trim();
    if (!cleanName) continue;

    out.push({ name: cleanName, url: abs });
  }
  return out;
}

/* ---------------- Detail enrichment + area check ---------------- */

function scrapeMeta_(url) {
  const res = fetchHtml_(url);
  if (res.status !== 200 || !res.html) return { address: '', country: '', region: '', locality: '' };
  const html = res.html;

  // Prefer JSON-LD
  const ldAll = html.match(/<script[^>]*application\/ld\+json[^>]*>([\s\S]*?)<\/script>/gi) || [];
  for (const s of ldAll) {
    const m = s.match(/<script[^>]*>([\s\S]*?)<\/script>/i);
    if (!m) continue;
    try {
      const obj = JSON.parse(m[1]);
      const meta = extractAddressFromJSONLD_(obj);
      if (meta.address || meta.country || meta.region || meta.locality) return meta;
    } catch (_) {}
  }

  // Fallback visible block
  const vis = html.match(/<div[^>]*class="[^"]*(address|street|poi-address)[^"]*"[^>]*>([\s\S]*?)<\/div>/i);
  return { address: vis ? stripTags_(vis[2]).trim() : '', country: '', region: '', locality: '' };
}

function extractAddressFromJSONLD_(obj) {
  const res = { address: '', country: '', region: '', locality: '' };
  const stack = [obj];
  while (stack.length) {
    const cur = stack.pop();
    if (!cur) continue;
    if (Array.isArray(cur)) { for (const x of cur) stack.push(x); continue; }
    if (typeof cur === 'object') {
      if (cur.address && typeof cur.address === 'object') {
        const a = cur.address;
        const country = typeof a.addressCountry === 'object'
          ? (a.addressCountry.name || a.addressCountry.identifier || '')
          : (a.addressCountry || '');
        const region = a.addressRegion || '';
        const locality = a.addressLocality || '';
        const parts = [a.streetAddress, a.addressLocality, a.addressRegion, a.postalCode, country].filter(Boolean);
        res.address = res.address || (parts.length ? parts.join(', ') : '');
        res.country = res.country || country;
        res.region = res.region || region;
        res.locality = res.locality || locality;
      }
      if (cur['@graph']) stack.push(cur['@graph']);
      for (const k in cur) if (cur.hasOwnProperty(k) && typeof cur[k] === 'object') stack.push(cur[k]);
    }
  }
  return res;
}

// Accept if JSON-LD/visible address clearly points to Malaysia / Penang
function passesAreaCheck_(meta, areaHints) {
  const hay = [meta.country, meta.region, meta.locality, meta.address]
    .filter(Boolean)
    .join(' | ')
    .toLowerCase();
  // Must include at least one strong hint
  return areaHints.some(h => h && hay.includes(String(h).toLowerCase()));
}

/* ---------------- Utilities ---------------- */

function insertSelection_(url) {
  if (/\/selection\//i.test(url)) return url; // already has selection
  try {
    const u = new URL(url);
    const parts = u.pathname.replace(/^\/+|\/+$/g, '').split('/');
    const idx = (parts.length >= 2) ? 2 : parts.length;
    parts.splice(idx, 0, 'selection');
    u.pathname = '/' + parts.join('/');
    return u.toString().replace(/\/+$/, '');
  } catch (_) {
    return url.replace(/(guide\.michelin\.com\/[^/]+\/[^/]+)\//i, '$1/selection/');
  }
}

function getOrigin_(url) {
  const m = url.match(/^(https?:\/\/[^/]+)/i);
  return m ? m[1] : 'https://guide.michelin.com';
}

function fetchHtml_(url) {
  try {
    const resp = UrlFetchApp.fetch(url, {
      method: 'get',
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (AppsScript Michelin Category Scraper)' }
    });
    return { status: resp.getResponseCode(), html: resp.getContentText() };
  } catch (e) { return { status: 0, html: '' }; }
}

function getLastPageFromHtml_(html) {
  let max = 1;
  const re = /href="[^"]*\/page\/(\d+)"/gi;
  let m; while ((m = re.exec(html)) !== null) {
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
  return s ? s.replace(/<script[\s\S]*?<\/script>/gi, '')
           .replace(/<style[\s\S]*?<\/style>/gi, '')
           .replace(/<[^>]+>/g, ' ')
           .replace(/\s+/g, ' ')
           : '';
}

function decodeEntities_(str) {
  if (!str) return '';
  return str
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'");
}

function dedupe_(arr) {
  const seen = new Set(); const out = [];
  for (const x of arr) { const k = String(x); if (!seen.has(k)) { seen.add(k); out.push(x); } }
  return out;
}

function toast_(msg, seconds) {
  SpreadsheetApp.getActive().toast(msg, 'Michelin Scraper', seconds || 3);
}
