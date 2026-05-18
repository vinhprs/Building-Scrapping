import { chromium } from "playwright";
import * as cheerio from "cheerio";
import fs from "node:fs/promises";
import path from "node:path";

const CITIES = {
  hcm: {
    key: "hcm",
    label: "TP.HCM",
    url: "https://maisonoffice.vn/cho-thue-van-phong-tphcm/",
    listingBase: "https://maisonoffice.vn/cho-thue-van-phong-tphcm/",
  },
  hanoi: {
    key: "hanoi",
    label: "Ha Noi",
    url: "https://maisonoffice.vn/cho-thue-van-phong-ha-noi/",
    listingBase: "https://maisonoffice.vn/cho-thue-van-phong-ha-noi/",
  },
};

const USER_AGENT =
  "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 " +
  "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36";

function parseArgs(argv) {
  const opts = {
    city: null,
    maxDistricts: Infinity,
    maxBuildings: Infinity,
    concurrency: 3,
    out: "./data",
  };
  for (const arg of argv.slice(2)) {
    const m = arg.match(/^--([^=]+)=(.*)$/);
    if (!m) continue;
    const [, k, v] = m;
    if (k === "city") opts.city = v.toLowerCase();
    else if (k === "max-districts") opts.maxDistricts = parseInt(v, 10);
    else if (k === "max-buildings") opts.maxBuildings = parseInt(v, 10);
    else if (k === "concurrency") opts.concurrency = parseInt(v, 10);
    else if (k === "out") opts.out = v;
  }
  return opts;
}

async function fetchHtml(request, url, { retries = 3 } = {}) {
  let lastErr;
  for (let i = 0; i < retries; i++) {
    try {
      const res = await request.get(url, {
        timeout: 30000,
        headers: { "user-agent": USER_AGENT },
      });
      if (res.status() >= 400) {
        throw new Error(`HTTP ${res.status()} for ${url}`);
      }
      return await res.text();
    } catch (err) {
      lastErr = err;
      const wait = 800 * (i + 1);
      console.warn(
        `  retry ${i + 1}/${retries} after ${wait}ms — ${url} — ${err.message}`,
      );
      await new Promise((r) => setTimeout(r, wait));
    }
  }
  throw lastErr;
}

// Normalize a district name so the filter dropdown ("Quận 1", "Thủ Đức",
// "Quận Bình Thạnh") matches the link-rail ("Quận 1", "TP. Thủ Đức",
// "Bình Thạnh").
function normalizeDistrictName(s) {
  return s
    .toLowerCase()
    .replace(/^(quận|huyện|tp\.?|thành phố)\s+/i, "")
    .replace(/\s+/g, " ")
    .trim();
}

function extractDistricts(html, city) {
  const $ = cheerio.load(html);

  const idByNormName = new Map();
  $(".district-list .district-item .district-name").each((_, el) => {
    const id = $(el).attr("data-value");
    const name = $(el).find("strong").text().trim();
    if (!id || !name) return;
    idByNormName.set(normalizeDistrictName(name), { id, filterName: name });
  });

  const baseEscaped = city.listingBase.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const slugRe = new RegExp(`^${baseEscaped}([a-z0-9-]+)/?$`);

  const districts = [];
  const seenSlug = new Set();
  const seenId = new Set();

  $(".js-list-price-filter a[href]").each((_, a) => {
    const href = $(a).attr("href");
    const name = $(a).text().trim();
    if (!href || !name) return;
    const m = href.match(slugRe);
    if (!m) return;
    const slug = m[1];
    if (seenSlug.has(slug)) return;
    seenSlug.add(slug);

    const match = idByNormName.get(normalizeDistrictName(name));
    if (match) seenId.add(match.id);

    districts.push({
      slug,
      name,
      url: city.listingBase + slug + "/",
      filterId: match ? match.id : null,
    });
  });

  for (const [norm, { id, filterName }] of idByNormName) {
    if (seenId.has(id)) continue;
    const slug = norm.replace(/\s+/g, "-");
    districts.push({
      slug,
      name: filterName,
      url: city.listingBase,
      filterId: id,
    });
  }

  return districts;
}

function extractBuildingLinksFromPage(html, city) {
  const $ = cheerio.load(html);
  const links = new Set();
  const baseEscaped = city.listingBase.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re = new RegExp(`^${baseEscaped}[a-z0-9-]+/[a-z0-9-]+/?$`);
  $(".building-item a.name[href], .building-item h3 a[href]").each((_, a) => {
    const href = ($(a).attr("href") || "").split("?")[0].split("#")[0];
    if (!href) return;
    if (!re.test(href)) return;
    links.add(href.endsWith("/") ? href : href + "/");
  });
  return [...links];
}

function buildSearchUrl(city, district, page = 1) {
  const params = new URLSearchParams();
  params.set("type", "search");
  params.append("quan_filter[]", district.filterId);
  const path =
    page === 1 ? city.listingBase : `${city.listingBase}page/${page}/`;
  return `${path}?${params.toString()}`;
}

function extractAdvertisedCount(html) {
  const $ = cheerio.load(html);
  let count = null;
  $("h2").each((_, h) => {
    const t = $(h).text().trim();
    const m = t.match(/Có\s+(\d+)\s+tòa nhà/i);
    if (m) count = parseInt(m[1], 10);
  });
  return count;
}

function extractLastPageNumber(html) {
  const $ = cheerio.load(html);
  let max = 1;
  $(".pagination a.page-numbers, .pagination span.page-numbers").each(
    (_, el) => {
      const txt = $(el).text().trim();
      const n = parseInt(txt, 10);
      if (!Number.isNaN(n) && n > max) max = n;
      const href = $(el).attr("href");
      if (href) {
        const m = href.match(/\/page\/(\d+)\//);
        if (m) {
          const n2 = parseInt(m[1], 10);
          if (n2 > max) max = n2;
        }
      }
    },
  );
  return max;
}

function extractBuildingDetail(html, url) {
  const $ = cheerio.load(html);

  const name =
    $(".building-detail-head h1").first().text().trim() ||
    $("h1").first().text().trim();
  const address = $(".building-detail-head .building-meta p")
    .first()
    .text()
    .trim();

  const priceText =
    $(".building-detail-head").find(".price").first().text().trim() ||
    $(".price").first().text().trim();

  const descParts = [];
  $("#thong_tin_them p").each((_, p) => {
    const t = $(p).text().trim();
    if (t) descParts.push(t);
  });
  const description = descParts.slice(0, 5).join("\n\n");

  const fields = {};
  $(".info").each((_, info) => {
    const label = $(info)
      .find("strong")
      .first()
      .text()
      .trim()
      .replace(/\s+/g, " ");
    const value = $(info)
      .find("span")
      .first()
      .text()
      .trim()
      .replace(/\s+/g, " ");
    if (!label) return;
    if (fields[label]) return;
    fields[label] = value;
  });

  return {
    url,
    name,
    address,
    price: priceText,
    description,
    fields,
  };
}

async function pLimit(concurrency, items, fn) {
  const results = new Array(items.length);
  let next = 0;
  async function worker() {
    while (true) {
      const i = next++;
      if (i >= items.length) return;
      try {
        results[i] = await fn(items[i], i);
      } catch (err) {
        results[i] = { __error: err.message, item: items[i] };
      }
    }
  }
  const workers = Array.from(
    { length: Math.min(concurrency, items.length) },
    worker,
  );
  await Promise.all(workers);
  return results;
}

async function scrapeCity(request, city, opts) {
  console.log(`\n=== ${city.label} — ${city.url} ===`);
  const homeHtml = await fetchHtml(request, city.url);
  const districts = extractDistricts(homeHtml, city).slice(
    0,
    opts.maxDistricts,
  );
  console.log(`  found ${districts.length} districts`);

  const cityData = {
    city: city.label,
    cityKey: city.key,
    url: city.url,
    scrapedAt: new Date().toISOString(),
    districts: [],
  };

  for (const district of districts) {
    console.log(
      `\n  -- ${district.name} (${district.slug}, id=${district.filterId ?? "n/a"}) --`,
    );

    const useFilter = district.filterId != null;
    const firstUrl = useFilter
      ? buildSearchUrl(city, district, 1)
      : district.url;

    const firstHtml = await fetchHtml(request, firstUrl);
    const lastPage = extractLastPageNumber(firstHtml);
    const advertisedCount = useFilter
      ? extractAdvertisedCount(firstHtml)
      : null;
    const buildingUrls = new Set(extractBuildingLinksFromPage(firstHtml, city));

    for (let p = 2; p <= lastPage; p++) {
      const pageUrl = useFilter
        ? buildSearchUrl(city, district, p)
        : `${district.url}page/${p}/`;
      try {
        const html = await fetchHtml(request, pageUrl);
        for (const u of extractBuildingLinksFromPage(html, city)) {
          buildingUrls.add(u);
        }
      } catch (err) {
        console.warn(`     page ${p} failed — ${err.message}`);
      }
    }

    let urls = [...buildingUrls];
    if (urls.length > opts.maxBuildings)
      urls = urls.slice(0, opts.maxBuildings);
    const advertisedNote =
      advertisedCount != null && advertisedCount !== urls.length
        ? `  (site advertises ${advertisedCount}; gap is due to duplicated cards across paginated pages)`
        : "";
    console.log(
      `     ${urls.length} unique buildings across ${lastPage} page(s) ` +
        `[${useFilter ? "filter" : "category"}]${advertisedNote}`,
    );

    const buildings = await pLimit(opts.concurrency, urls, async (u, i) => {
      const html = await fetchHtml(request, u);
      const detail = extractBuildingDetail(html, u);
      process.stdout.write(`     [${i + 1}/${urls.length}] ${detail.name}\n`);
      return detail;
    });

    cityData.districts.push({
      slug: district.slug,
      name: district.name,
      url: district.url,
      filterId: district.filterId,
      advertisedCount,
      buildingCount: buildings.length,
      buildings,
    });
  }

  return cityData;
}

async function main() {
  const opts = parseArgs(process.argv);
  const outDir = path.resolve(opts.out);
  await fs.mkdir(outDir, { recursive: true });

  const browser = await chromium.launch({ headless: true });
  const context = await browser.newContext({ userAgent: USER_AGENT });
  const request = context.request;

  try {
    const citiesToScrape = opts.city
      ? [CITIES[opts.city]].filter(Boolean)
      : Object.values(CITIES);
    if (citiesToScrape.length === 0) {
      throw new Error(`Unknown city "${opts.city}". Use "hcm" or "hanoi".`);
    }

    for (const city of citiesToScrape) {
      const data = await scrapeCity(request, city, opts);
      const file = path.join(outDir, `${city.key}.json`);
      await fs.writeFile(file, JSON.stringify(data, null, 2), "utf8");
      console.log(`\n  wrote ${file}`);
    }
  } finally {
    await context.close();
    await browser.close();
  }
}

main().catch((err) => {
  console.error("Fatal:", err);
  process.exit(1);
});
