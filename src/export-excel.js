import ExcelJS from "exceljs";
import fs from "node:fs";
import path from "node:path";

const CITY_FILES = [
  { key: "hcm", file: "hcm.json" },
  { key: "hanoi", file: "hanoi.json" },
];

// Fixed columns that come from the JSON structure (not from `fields`).
const BASE_COLUMNS = [
  { header: "STT", key: "stt", width: 6 },
  { header: "City", key: "city", width: 10 },
  { header: "Quận", key: "quan", width: 18 },
  { header: "Phường", key: "phuong", width: 20 },
  { header: "Tên tòa nhà", key: "name", width: 32 },
  { header: "Địa chỉ", key: "address", width: 50 },
  { header: "Giá (chip)", key: "priceChip", width: 18 },
  { header: "URL", key: "url", width: 60 },
];

// `fields` keys in the order they typically appear on the site, so the Excel
// columns read naturally for a Vietnamese reader.
const FIELD_COLUMN_ORDER = [
  "Chủ đầu tư",
  "Hạng tòa nhà",
  "Quy mô",
  "Năm hoàn thành",
  "Tầng điển hình",
  "Giờ làm việc",
  "Điều hòa",
  "Điện dự phòng",
  "Thang máy",
  "Đỗ xe",
  "Hướng tòa nhà",
  "Chứng nhận",
  "Giá thuê",
  "Giá thuê gộp (gồm VAT)",
  "Phí dịch vụ",
  "Thuế VAT",
  "Đỗ ô tô",
  "Đỗ xe máy",
  "Tiền điện lạnh",
  "Phí ngoài giờ",
  "Thời hạn thuê",
  "Đặt cọc & Thanh toán",
];

const DESCRIPTION_COLUMN = { header: "Mô tả", key: "description", width: 80 };

function parseArgs() {
  const opts = { in: "./data", out: "./data/maisonoffice.xlsx" };
  for (const a of process.argv.slice(2)) {
    const m = a.match(/^--([^=]+)=(.*)$/);
    if (!m) continue;
    if (m[1] === "in") opts.in = m[2];
    else if (m[1] === "out") opts.out = m[2];
  }
  return opts;
}

function loadCity(inDir, file) {
  const p = path.resolve(inDir, file);
  if (!fs.existsSync(p)) return null;
  return JSON.parse(fs.readFileSync(p, "utf8"));
}

// Pull "Phường ..." out of an address like
// "02 Tôn Đức Thắng, Phường Sài Gòn, (Quận 1) TP.HCM".
function parsePhuong(address) {
  if (!address) return "";
  const m = address.match(/Phường\s+([^,()]+)/i);
  return m ? m[1].trim() : "";
}

function fieldKey(name) {
  // Map a Vietnamese field name to a stable ExcelJS column key.
  return "f_" + name.replace(/\s+/g, "_").replace(/[^\p{L}\p{N}_]/gu, "");
}

async function main() {
  const opts = parseArgs();
  const inDir = path.resolve(opts.in);
  const outFile = path.resolve(opts.out);

  // Collect every `fields` key that actually appears in either JSON file, so
  // unfamiliar keys also get a column (appended after the known order).
  const knownKeys = new Set(FIELD_COLUMN_ORDER);
  const extraKeys = new Set();
  const cities = [];
  for (const { key, file } of CITY_FILES) {
    const data = loadCity(inDir, file);
    if (!data) {
      console.warn(`skip ${file} — not found`);
      continue;
    }
    cities.push({ key, data });
    for (const dist of data.districts || []) {
      for (const b of dist.buildings || []) {
        for (const k of Object.keys(b.fields || {})) {
          if (!knownKeys.has(k)) extraKeys.add(k);
        }
      }
    }
  }
  if (cities.length === 0) {
    throw new Error(`no input JSON files found in ${inDir}`);
  }

  const fieldKeys = [...FIELD_COLUMN_ORDER, ...extraKeys];
  const fieldColumns = fieldKeys.map((k) => ({
    header: k,
    key: fieldKey(k),
    width: Math.max(18, Math.min(50, k.length + 8)),
  }));

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "maisonoffice-scraper";
  workbook.created = new Date();

  // ---- Sheet 1: Buildings -------------------------------------------------
  const sheet = workbook.addWorksheet("Buildings", {
    views: [{ state: "frozen", xSplit: 0, ySplit: 1 }],
  });
  sheet.columns = [...BASE_COLUMNS, ...fieldColumns, DESCRIPTION_COLUMN];

  // Header style
  sheet.getRow(1).eachCell((cell) => {
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF305496" },
    };
    cell.alignment = {
      vertical: "middle",
      horizontal: "center",
      wrapText: true,
    };
    cell.border = {
      top: { style: "thin" },
      bottom: { style: "thin" },
      left: { style: "thin" },
      right: { style: "thin" },
    };
  });

  let stt = 0;
  for (const { data } of cities) {
    for (const dist of data.districts || []) {
      for (const b of dist.buildings || []) {
        stt += 1;
        const row = {
          stt,
          city: data.city,
          quan: dist.name,
          phuong: parsePhuong(b.address),
          name: b.name || "",
          address: b.address || "",
          priceChip: b.price || "",
          url: b.url || "",
          description: b.description || "",
        };
        for (const k of fieldKeys) {
          row[fieldKey(k)] = (b.fields && b.fields[k]) || "";
        }
        const r = sheet.addRow(row);
        // Make URL clickable
        const urlCell = r.getCell("url");
        if (b.url) {
          urlCell.value = { text: b.url, hyperlink: b.url };
          urlCell.font = { color: { argb: "FF0563C1" }, underline: true };
        }
        r.alignment = { vertical: "top", wrapText: true };
      }
    }
  }

  // Auto-filter on the header row
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: sheet.columnCount },
  };

  // ---- Sheet 2: Districts -------------------------------------------------
  const distSheet = workbook.addWorksheet("Districts", {
    views: [{ state: "frozen", xSplit: 0, ySplit: 1 }],
  });
  distSheet.columns = [
    { header: "STT", key: "stt", width: 6 },
    { header: "City", key: "city", width: 10 },
    { header: "Quận", key: "quan", width: 22 },
    { header: "Slug", key: "slug", width: 20 },
    { header: "Filter ID", key: "filterId", width: 10 },
    { header: "Advertised (site)", key: "advertisedCount", width: 16 },
    { header: "Card slots", key: "cardSlotCount", width: 12 },
    { header: "Unique buildings", key: "buildingCount", width: 18 },
    { header: "URL", key: "url", width: 60 },
  ];
  distSheet.getRow(1).eachCell((cell) => {
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF305496" },
    };
    cell.alignment = {
      vertical: "middle",
      horizontal: "center",
      wrapText: true,
    };
  });

  let dstt = 0;
  for (const { data } of cities) {
    for (const dist of data.districts || []) {
      dstt += 1;
      const r = distSheet.addRow({
        stt: dstt,
        city: data.city,
        quan: dist.name,
        slug: dist.slug,
        filterId: dist.filterId || "",
        advertisedCount: dist.advertisedCount ?? "",
        cardSlotCount: dist.cardSlotCount ?? "",
        buildingCount:
          dist.buildingCount ?? (dist.buildings ? dist.buildings.length : 0),
        url: dist.url,
      });
      const urlCell = r.getCell("url");
      if (dist.url) {
        urlCell.value = { text: dist.url, hyperlink: dist.url };
        urlCell.font = { color: { argb: "FF0563C1" }, underline: true };
      }
    }
  }
  distSheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: distSheet.columnCount },
  };

  // Make sure the output dir exists, then write.
  fs.mkdirSync(path.dirname(outFile), { recursive: true });
  await workbook.xlsx.writeFile(outFile);

  console.log(`Wrote ${outFile}`);
  console.log(`  Buildings sheet: ${stt} rows`);
  console.log(`  Districts sheet: ${dstt} rows`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
