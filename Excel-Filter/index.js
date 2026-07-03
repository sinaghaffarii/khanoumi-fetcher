const ExcelJS = require('exceljs');
const path = require('path');
const os = require('os');
const fs = require('fs');

// ================== تنظیمات ==================
const desktop = path.join(os.homedir(), 'Desktop');

const esiFilePath = path.join(desktop, 'esi edited.xlsx');
const productsFilePath = path.join(desktop, 'products-2026-06-26T18-41-03.xlsx');

const outputFilePath = path.join(desktop, 'filtered-output.xlsx');
const outputImagesDir = path.join(desktop, 'filtered-images');

// مسیر عکس‌های سورس
const sourceImagesDir = 'C:\\Users\\Sina\\Desktop\\khanoumi-fetcher\\exports\\images';

// ستون Q در فایل esi (شماره 17)
const ESI_FILTER_COL = 17;
const MIN_Q = 1;
const MAX_Q = 100;

// URL الگوی وردپرس
const WP_IMAGE_BASE = 'http://faranbeauty.ir/wp-content/uploads/2026/06';

// نام ستون شناسه در دو فایل (اولویت‌ها)
const ID_CANDIDATES = ['id', 'sku', 'شناسه', 'product id', 'product_id'];

// ================== helpers ==================
function normalizeHeader(h) {
  return String(h || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function getCellText(cell) {
  if (!cell || cell.value == null) return '';
  const v = cell.value;
  if (typeof v === 'string') return v.trim();
  if (typeof v === 'number' || typeof v === 'boolean') return String(v).trim();
  if (typeof v === 'object') {
    if (v.result != null) return String(v.result).trim();
    if (v.text != null) return String(v.text).trim();
    if (Array.isArray(v.richText)) return v.richText.map(x => x.text || '').join('').trim();
  }
  return String(v).trim();
}

function extractNumber(value) {
  if (value == null || value === '') return null;
  if (typeof value === 'number') return value;
  if (typeof value === 'string') {
    const n = Number(value.trim());
    return Number.isNaN(n) ? null : n;
  }
  if (typeof value === 'object') {
    if (value.result != null) return extractNumber(value.result);
    if (value.text != null) return extractNumber(value.text);
    if (Array.isArray(value.richText)) {
      const t = value.richText.map(x => x.text || '').join('');
      return extractNumber(t);
    }
  }
  return null;
}

function ensureDir(dir) {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
}

function findHeaderIndexes(ws) {
  const map = new Map();
  ws.getRow(1).eachCell((cell, col) => {
    map.set(normalizeHeader(cell.value), col);
  });
  return map;
}

function findFirstHeaderCol(headerMap, candidates) {
  for (const c of candidates) {
    const col = headerMap.get(normalizeHeader(c));
    if (col) return col;
  }
  return null;
}

// ================== main ==================
async function run() {
  ensureDir(outputImagesDir);

  // ---------- 1) read esi ----------
  const wbEsi = new ExcelJS.Workbook();
  await wbEsi.xlsx.readFile(esiFilePath);
  const wsEsi = wbEsi.worksheets[0];
  if (!wsEsi) throw new Error('شیت فایل esi پیدا نشد.');

  const esiHeaderMap = findHeaderIndexes(wsEsi);
  const esiIdCol = findFirstHeaderCol(esiHeaderMap, ID_CANDIDATES);
  if (!esiIdCol) throw new Error('ستون شناسه (ID/SKU) در esi پیدا نشد.');

  // 100 مورد براساس ستون Q = 1..100
  const selectedFromEsi = []; // { id, esiRow }
  wsEsi.eachRow({ includeEmpty: false }, (row, rowNum) => {
    if (rowNum === 1) return;
    const q = extractNumber(row.getCell(ESI_FILTER_COL).value);
    if (q != null && q >= MIN_Q && q <= MAX_Q) {
      const id = getCellText(row.getCell(esiIdCol));
      if (id) selectedFromEsi.push({ id, q, row });
    }
  });

  // اگر بیشتر از 100 شد، بر اساس q مرتب و 100 تای اول
  selectedFromEsi.sort((a, b) => a.q - b.q);
  const selected100 = selectedFromEsi.slice(0, 100);

  if (selected100.length === 0) {
    throw new Error('هیچ ردیفی با Q بین 1 تا 100 در esi پیدا نشد.');
  }

  const idsSet = new Set(selected100.map(x => x.id));

  // ---------- 2) read products ----------
  const wbProducts = new ExcelJS.Workbook();
  await wbProducts.xlsx.readFile(productsFilePath);
  const wsProducts = wbProducts.worksheets[0];
  if (!wsProducts) throw new Error('شیت فایل products پیدا نشد.');

  const pHeaderMap = findHeaderIndexes(wsProducts);
  const pIdCol = findFirstHeaderCol(pHeaderMap, ID_CANDIDATES);
  const pNameCol = findFirstHeaderCol(pHeaderMap, ['name', 'product name', 'title']);
  const pBrandCol = findFirstHeaderCol(pHeaderMap, ['brand', 'برند']);
  const pRegularCol = findFirstHeaderCol(pHeaderMap, ['regular price', 'regular_price']);
  const pSaleCol = findFirstHeaderCol(pHeaderMap, ['sale price', 'sale_price']);
  const pStockCol = findFirstHeaderCol(pHeaderMap, ['in stock', 'stock', 'stock status']);
  const pLocalImageCol = findFirstHeaderCol(pHeaderMap, ['local image path']);
  const pCategoryCol = findFirstHeaderCol(pHeaderMap, ['categories', 'category', 'tax:product_cat']);

  if (!pIdCol) throw new Error('ستون شناسه در products پیدا نشد.');
  if (!pLocalImageCol) throw new Error('ستون Local Image Path در products پیدا نشد.');

  // map products by ID
  const productById = new Map();
  wsProducts.eachRow({ includeEmpty: false }, (row, rowNum) => {
    if (rowNum === 1) return;
    const id = getCellText(row.getCell(pIdCol));
    if (id && idsSet.has(id)) {
      productById.set(id, {
        id,
        name: pNameCol ? getCellText(row.getCell(pNameCol)) : '',
        brand: pBrandCol ? getCellText(row.getCell(pBrandCol)) : '',
        regularPrice: pRegularCol ? getCellText(row.getCell(pRegularCol)) : '',
        salePrice: pSaleCol ? getCellText(row.getCell(pSaleCol)) : '',
        stockRaw: pStockCol ? getCellText(row.getCell(pStockCol)) : '',
        category: pCategoryCol ? getCellText(row.getCell(pCategoryCol)) : '',
        localImagePath: getCellText(row.getCell(pLocalImageCol)),
      });
    }
  });

  // ---------- 3) build output ----------
  const outWb = new ExcelJS.Workbook();
  const outWs = outWb.addWorksheet('Products');

  outWs.columns = [
    { header: 'sku', key: 'sku', width: 16 },
    { header: 'tax:product_type', key: 'productType', width: 18 },
    { header: 'شناسه محصول', key: 'productId', width: 16 },
    { header: 'post_name', key: 'postName', width: 50 },
    { header: 'post_status', key: 'postStatus', width: 16 },
    { header: 'ویژه است؟', key: 'featured', width: 12 },
    { header: 'visibility', key: 'visibility', width: 12 },
    { header: 'توضیح کوتاه', key: 'shortDesc', width: 20 },
    { header: 'توضیحات', key: 'desc', width: 20 },
    { header: 'stock_status', key: 'stockStatus', width: 14 },
    { header: 'sale_price', key: 'salePrice', width: 14 },
    { header: 'regular_price', key: 'regularPrice', width: 14 },
    { header: 'tax:product_cat', key: 'category', width: 20 },
    { header: 'images', key: 'images', width: 72 },
    { header: 'tax:product_brand', key: 'brand', width: 22 },
    { header: 'post_author', key: 'author', width: 12 },
    { header: 'nameEn', key: 'nameEn', width: 52 },
    { header: 'Local Image Path', key: 'localImagePath', width: 70 },
    { header: 'Q', key: 'q', width: 8 },
  ];
  outWs.getRow(1).font = { bold: true };

  let copiedImages = 0;
  const missing = [];

  for (const item of selected100) {
    const p = productById.get(item.id);

    // اگر در products نبود، باز هم ردیف بزنیم تا کمبودها مشخص باشند
    if (!p) {
      outWs.addRow({
        sku: item.id,
        productType: 'simple',
        productId: item.id,
        postStatus: 'publish',
        visibility: 'visible',
        stockStatus: 'outofstock',
        author: 1,
        q: item.q,
      });
      missing.push({ id: item.id, reason: 'ID در products پیدا نشد' });
      continue;
    }

    const localPath = p.localImagePath || '';
    const fileName = localPath ? path.basename(localPath) : '';
    const nameEn = fileName ? path.parse(fileName).name : '';
    const imageUrl = nameEn ? `${WP_IMAGE_BASE}/${nameEn}.jpg` : '';
    const stockStatus = ['1', 'true', 'instock', 'in stock', 'yes'].includes((p.stockRaw || '').toLowerCase())
      ? 'instock'
      : 'outofstock';

    // copy image
    if (nameEn) {
      const candidates = [
        localPath,
        path.join(sourceImagesDir, fileName),
        path.join(sourceImagesDir, `${nameEn}.jpg`),
        path.join(sourceImagesDir, `${nameEn}.jpeg`),
        path.join(sourceImagesDir, `${nameEn}.png`),
        path.join(sourceImagesDir, `${nameEn}.webp`),
      ].filter(Boolean);

      const src = candidates.find(f => fs.existsSync(f));
      if (src) {
        const dest = path.join(outputImagesDir, `${nameEn}.jpg`);
        try {
          fs.copyFileSync(src, dest);
          copiedImages++;
        } catch (e) {
          missing.push({ id: item.id, reason: `خطا در کپی عکس: ${e.message}` });
        }
      } else {
        missing.push({ id: item.id, reason: 'فایل عکس پیدا نشد', expected: fileName || `${nameEn}.*` });
      }
    } else {
      missing.push({ id: item.id, reason: 'Local Image Path خالی/نامعتبر' });
    }

    outWs.addRow({
      sku: p.id,
      productType: 'simple',
      productId: p.id,
      postName: p.name,
      postStatus: 'publish',
      featured: 0,
      visibility: 'visible',
      shortDesc: '',
      desc: '',
      stockStatus,
      salePrice: p.salePrice || '',
      regularPrice: p.regularPrice || '',
      category: p.category || '',
      images: imageUrl,
      brand: p.brand || '',
      author: 1,
      nameEn,
      localImagePath: localPath,
      q: item.q,
    });
  }

  await outWb.xlsx.writeFile(outputFilePath);

  if (missing.length) {
    const missingPath = path.join(desktop, 'missing-images.json');
    fs.writeFileSync(missingPath, JSON.stringify(missing, null, 2), 'utf8');
    console.log(`missing log: ${missingPath}`);
  }

  console.log('✅ Done');
  console.log(`Filtered rows from ESI: ${selected100.length}`);
  console.log(`Output Excel: ${outputFilePath}`);
  console.log(`Copied images: ${copiedImages}`);
  console.log(`Images folder: ${outputImagesDir}`);
}

run().catch(err => {
  console.error('❌ Error:', err.message);
});
