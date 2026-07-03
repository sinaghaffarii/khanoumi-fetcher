const ExcelJS = require('exceljs');
const path = require('path');
const os = require('os');

// نام فایل اکسل ورودی روی دسکتاپ
const inputFileName = 'esi edited.xlsx';

// نام فایل خروجی که ساخته می‌شود
const outputFileName = 'filtered-output.xlsx';

// مسیر دسکتاپ
const desktopPath = path.join(os.homedir(), 'Desktop');

const inputFilePath = path.join(desktopPath, inputFileName);
const outputFilePath = path.join(desktopPath, outputFileName);

// ستون Q برابر ستون شماره 17 است
const TARGET_COLUMN = 17;

async function copyRowsWithNumberInColumnQ() {
  const inputWorkbook = new ExcelJS.Workbook();

  console.log('در حال خواندن فایل...');
  await inputWorkbook.xlsx.readFile(inputFilePath);

  const inputWorksheet = inputWorkbook.worksheets[0];

  if (!inputWorksheet) {
    throw new Error('هیچ شیتی داخل فایل اکسل پیدا نشد.');
  }

  const outputWorkbook = new ExcelJS.Workbook();

  // ساخت شیت جدید با همان نام شیت اصلی
  const outputWorksheet = outputWorkbook.addWorksheet(inputWorksheet.name);

  // کپی تنظیمات کلی شیت
  outputWorksheet.properties = { ...inputWorksheet.properties };
  outputWorksheet.pageSetup = { ...inputWorksheet.pageSetup };
  outputWorksheet.views = inputWorksheet.views ? [...inputWorksheet.views] : [];

  // کپی عرض ستون‌ها
  inputWorksheet.columns.forEach((column, index) => {
    const outputColumn = outputWorksheet.getColumn(index + 1);

    outputColumn.width = column.width;

    if (column.style) {
      outputColumn.style = JSON.parse(JSON.stringify(column.style));
    }

    outputColumn.hidden = column.hidden;
    outputColumn.outlineLevel = column.outlineLevel;
  });

  // کپی مرج سل‌ها اگر وجود داشته باشد
  // توجه: اگر ردیف‌های مرج‌شده حذف شوند، ممکن است بعضی مرج‌ها مناسب خروجی نباشند
  const merges = inputWorksheet.model.merges || [];

  // کپی ردیف هدر
  const headerRow = inputWorksheet.getRow(1);
  const outputHeaderRow = outputWorksheet.getRow(1);

  headerRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
    const newCell = outputHeaderRow.getCell(colNumber);
    copyCell(cell, newCell);
  });

  outputHeaderRow.height = headerRow.height;
  outputHeaderRow.commit && outputHeaderRow.commit();

  let outputRowNumber = 2;
  let copiedCount = 0;

  // از ردیف دوم به بعد بررسی می‌کنیم
  inputWorksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1) return;

    const qCellValue = row.getCell(TARGET_COLUMN).value;

    if (isNumberLike(qCellValue)) {
      const outputRow = outputWorksheet.getRow(outputRowNumber);

      // کپی کل ردیف با تمام ستون‌ها
      for (let colNumber = 1; colNumber <= inputWorksheet.columnCount; colNumber++) {
        const oldCell = row.getCell(colNumber);
        const newCell = outputRow.getCell(colNumber);

        copyCell(oldCell, newCell);
      }

      outputRow.height = row.height;
      outputRow.hidden = row.hidden;
      outputRow.outlineLevel = row.outlineLevel;

      outputRowNumber++;
      copiedCount++;
    }
  });

  // فقط مرج‌هایی را کپی می‌کنیم که مربوط به هدر هستند
  // برای جلوگیری از خطا، مرج‌های ردیف‌های حذف‌شده را کپی نمی‌کنیم
  merges.forEach((mergeRange) => {
    if (String(mergeRange).match(/^([A-Z]+)1:/)) {
      try {
        outputWorksheet.mergeCells(mergeRange);
      } catch (e) {
        // اگر مرج تکراری یا نامعتبر بود رد شود
      }
    }
  });

  await outputWorkbook.xlsx.writeFile(outputFilePath);

  console.log('-----------------------------');
  console.log(`انجام شد.`);
  console.log(`تعداد ردیف‌های کپی‌شده: ${copiedCount}`);
  console.log(`فایل خروجی ساخته شد:`);
  console.log(outputFilePath);
}

function copyCell(sourceCell, targetCell) {
  targetCell.value = cloneValue(sourceCell.value);

  if (sourceCell.style) {
    targetCell.style = JSON.parse(JSON.stringify(sourceCell.style));
  }

  if (sourceCell.numFmt) {
    targetCell.numFmt = sourceCell.numFmt;
  }

  if (sourceCell.font) {
    targetCell.font = JSON.parse(JSON.stringify(sourceCell.font));
  }

  if (sourceCell.alignment) {
    targetCell.alignment = JSON.parse(JSON.stringify(sourceCell.alignment));
  }

  if (sourceCell.border) {
    targetCell.border = JSON.parse(JSON.stringify(sourceCell.border));
  }

  if (sourceCell.fill) {
    targetCell.fill = JSON.parse(JSON.stringify(sourceCell.fill));
  }

  if (sourceCell.protection) {
    targetCell.protection = JSON.parse(JSON.stringify(sourceCell.protection));
  }

  if (sourceCell.note) {
    targetCell.note = sourceCell.note;
  }

  if (sourceCell.hyperlink) {
    targetCell.hyperlink = sourceCell.hyperlink;
  }
}

function cloneValue(value) {
  if (value === null || value === undefined) return value;

  // برای فرمول، لینک، richText و آبجکت‌های اکسل
  if (typeof value === 'object') {
    return JSON.parse(JSON.stringify(value));
  }

  return value;
}

function isNumberLike(value) {
  if (value === null || value === undefined || value === '') {
    return false;
  }

  // اگر خود مقدار عددی باشد
  if (typeof value === 'number') {
    return true;
  }

  // اگر سلول فرمول داشته باشد و نتیجه‌اش عدد باشد
  if (typeof value === 'object') {
    if (value.result !== undefined && value.result !== null && value.result !== '') {
      return isNumberLike(value.result);
    }

    if (value.text !== undefined) {
      return isNumberLike(value.text);
    }

    if (value.richText) {
      const text = value.richText.map(item => item.text).join('');
      return isNumberLike(text);
    }

    return false;
  }

  // اگر به صورت متن نوشته شده باشد: "1" یا "100"
  const str = String(value).trim();

  // فقط عدد صحیح یا اعشاری
  return /^-?\d+(\.\d+)?$/.test(str);
}

copyRowsWithNumberInColumnQ().catch((error) => {
  console.error('خطا رخ داد:');
  console.error(error.message);
});
