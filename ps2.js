require('dotenv').config();
const ExcelJS = require('exceljs');
const axios = require('axios');
const fs = require('fs').promises;

// Configuration - CRITICAL FIX: Remove trailing spaces in URL!
const INPUT_FILE = 'input.xlsx';
const OUTPUT_FILE = 'pagespeed_metrics.xlsx';
const API_KEY = process.env.PSI_API_KEY;
const PSI_BASE_URL = 'https://www.googleapis.com/pagespeedonline/v5/runPagespeed'; // ✅ NO TRAILING SPACES
const CATEGORIES = ['performance', 'accessibility', 'best-practices', 'seo'];
const RATE_LIMIT_DELAY = 350;
const BORDER_ALL = {
  top: { style: 'thin' },
  left: { style: 'thin' },
  bottom: { style: 'thin' },
  right: { style: 'thin' }
};
const TIMEOUT = 30000;
const CURRENT_DATE = new Date("1/31/2026").toLocaleDateString('en-US', { 
  month: 'numeric', 
  day: 'numeric', 
  year: 'numeric' 
});

// Validate environment
if (!API_KEY) {
  console.error('❌ ERROR: PSI_API_KEY not found in .env file!');
  console.error('Create a .env file with: PSI_API_KEY=your_api_key_here');
  process.exit(1);
}

// Build PageSpeed API URL
function buildPsiUrl(strategy, url) {
  const categoryParams = CATEGORIES.map(cat => `&category=${encodeURIComponent(cat)}`).join('');
  return `${PSI_BASE_URL}?url=${encodeURIComponent(url.trim())}&key=${API_KEY}&strategy=${strategy}${categoryParams}`;
}

// Get HTTP status without following redirects
async function getStatusCode(url) {
  try {
    const response = await axios.get(url.trim(), {
      maxRedirects: 0,
      validateStatus: () => true
    });
    return response.status.toString();
  } catch (error) {
    if (error.code === 'ECONNABORTED') return 'TIMEOUT';
    if (error.response) return error.response.status.toString();
    return `ERROR: ${error.message.split('\n')[0]}`;
  }
}

// Fetch PageSpeed data
async function fetchPageSpeedData(strategy, url) {
  const apiUrl = buildPsiUrl(strategy, url);
  
  try {
    const response = await axios.get(apiUrl);
    const lhr = response.data.lighthouseResult;
    
    if (!lhr) {
      throw new Error('Missing lighthouseResult');
    }

    const audits = lhr.audits;
    const cats = lhr.categories;
    
    return {
      score: Math.round((cats.performance?.score ?? 0) * 100),
      firstContentfulPaint: audits['first-contentful-paint']?.displayValue?.trim() || 'N/A',
      speedIndex: audits['speed-index']?.displayValue?.trim() || 'N/A',
      timeToInteractive: audits.interactive?.displayValue?.trim() || 'N/A',
      totalBlockingTime: audits['total-blocking-time']?.displayValue?.trim() || 'N/A',
      largestContentfulPaint: audits['largest-contentful-paint']?.displayValue?.trim() || 'N/A',
      cumulativeLayoutShift: audits['cumulative-layout-shift']?.displayValue?.trim() || 'N/A',
      firstInputDelay: audits['max-potential-fid']?.displayValue?.trim() || 'N/A',
      performanceScore: Math.round((cats.performance?.score ?? 0) * 100),
      accessibilityScore: Math.round((cats.accessibility?.score ?? 0) * 100),
      bestPracticesScore: Math.round((cats['best-practices']?.score ?? 0) * 100),
      seoScore: Math.round((cats.seo?.score ?? 0) * 100)
    };
  } catch (error) {
    const msg = error.response 
      ? `HTTP ${error.response.status}` 
      : error.message.split('\n')[0];
    throw new Error(`${msg}`);
  }
}

function delay(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

// Convert column number to Excel letter (handles AA, AB, etc.)
function getColumnLetter(colNumber) {
  let dividend = colNumber;
  let columnName = '';
  while (dividend > 0) {
    const modulo = (dividend - 1) % 26;
    columnName = String.fromCharCode(65 + modulo) + columnName;
    dividend = Math.floor((dividend - modulo) / 26);
  }
  return columnName;
}

// Parse date string to comparable value (handles "1/29/2026" format)
function parseDate(dateStr) {
  const [month, day, year] = dateStr.split('/').map(Number);
  return new Date(year, month - 1, day);
}

function extractHistoricalData(sheet) {
  const historicalData = new Map(); // Map<url, Map<date, metricData>>
  const allDates = new Set();

  function readCell(cell) {
    if (!cell || cell.value == null) return null;

    if (typeof cell.value === 'string') return cell.value.trim();
    if (cell.value instanceof Date) return formatDate(cell.value);
    if (typeof cell.value === 'number') return formatDate(excelSerialToDate(cell.value));
    if (cell.value.text) return cell.value.text.trim();

    return null;
  }

  let rowIdx = 1;

  while (rowIdx <= sheet.rowCount) {
    const urlCell = sheet.getCell(rowIdx, 1);
    const url = readCell(urlCell);

    if (!url || !/^https?:\/\//i.test(url)) {
      rowIdx++;
      continue;
    }

    const categoryRow = rowIdx + 1;
    const metricsStartRow = rowIdx + 2;

    // ---- Read dates from category row (horizontal) ----
    // const dates = [];
    // const categoryCells = sheet.getRow(categoryRow).values || [];

    // for (let col = 1; col < categoryCells.length; col++) {
    //   const raw = categoryCells[col];
    //   if (!raw) continue;

    //   let dateStr = null;

    //   if (raw instanceof Date) dateStr = formatDate(raw);
    //   else if (typeof raw === 'number') dateStr = formatDate(excelSerialToDate(raw));
    //   else if (typeof raw === 'string') dateStr = raw.trim();

    //   if (dateStr) {
    //     dates.push(dateStr);
    //     allDates.add(dateStr);
    //   }
    // }

    const dates = [];
    const categoryCells = sheet.getRow(categoryRow).values || [];

    for (let col = 2; col < categoryCells.length; col++) {
    const raw = categoryCells[col];
    if (!raw) continue;

    let dateObj = null;

    if (raw instanceof Date) {
        dateObj = raw;
    } else if (typeof raw === 'number') {
        dateObj = excelSerialToDate(raw);
    } else if (typeof raw === 'string' && /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(raw)) {
        dateObj = new Date(raw);
    }

    if (!dateObj || isNaN(dateObj.getTime())) continue;

    const dateStr = formatDate(dateObj);
    dates.push(dateStr);
    allDates.add(dateStr);
    }

    // ---- Metrics order ----
    const metrics = [
      'score',
      'firstContentfulPaint',
      'speedIndex',
      'timeToInteractive',
      'totalBlockingTime',
      'largestContentfulPaint',
      'cumulativeLayoutShift',
      'firstInputDelay',
      'performanceScore',
      'accessibilityScore',
      'bestPracticesScore',
      'seoScore'
    ];

    if (!historicalData.has(url)) {
      historicalData.set(url, new Map());
    }

    // ---- Read metric values ----
    metrics.forEach((metricKey, metricIdx) => {
        const metricRow = metricsStartRow + metricIdx;

        dates.forEach((date, dateIdx) => {
            const colIndex = 2 + dateIdx; // ✅ FIXED (was 1 + dateIdx)
            const value = readCell(sheet.getCell(metricRow, colIndex));

            if (!historicalData.get(url).has(date)) {
            historicalData.get(url).set(date, {
                score: 'N/A',
                firstContentfulPaint: 'N/A',
                speedIndex: 'N/A',
                timeToInteractive: 'N/A',
                totalBlockingTime: 'N/A',
                largestContentfulPaint: 'N/A',
                cumulativeLayoutShift: 'N/A',
                firstInputDelay: 'N/A',
                performanceScore: 'N/A',
                accessibilityScore: 'N/A',
                bestPracticesScore: 'N/A',
                seoScore: 'N/A'
            });
            }

            historicalData.get(url).get(date)[metricKey] =
            value !== null ? value : 'N/A';
        });
    });

    // move to next URL block
    rowIdx = metricsStartRow + metrics.length + 1;
  }

  const sortedDates = Array.from(allDates).sort(
    (a, b) => parseDate(a) - parseDate(b)
  );

  return { historicalData, sortedDates };
}
function excelSerialToDate(serial) {
  const utcDays = Math.floor(serial - 25569);
  const utcValue = utcDays * 86400;
  return new Date(utcValue * 1000);
}

function formatDate(date) {
  const d = new Date(date);
  return `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`;
}
// // Extract historical data from existing sheet
// function extractHistoricalData(sheet) {
//   const historicalData = new Map(); // Map<url, Map<date, metricData>>
//   const allDates = new Set();
  
//   let rowIdx = 1;
//   while (rowIdx <= sheet.rowCount) {
//     const cell = sheet.getCell(rowIdx, 2);
//     // console.log('Cell value at row', rowIdx, ':', cell.value);
//     if (!cell.value || String(cell.value.hyperlink).trim() === '') {
//       rowIdx++;
//       continue;
//     }
    
//     const url = String(cell.value.hyperlink).trim();
    
//     // Detect URL header (non-empty string starting with http/https/www)
//     if (url && (url.startsWith('http://') || url.startsWith('https://') || url.includes('www.'))) {
//       // Next row should be "Category" row with dates
//       const categoryRow = rowIdx + 1;
//       const metricsStartRow = rowIdx + 2;
      
//       // Extract dates from category row
//       const dates = [];
//       const categoryCells = sheet.getRow(categoryRow).values || [];
//       for (let col = 2; col < categoryCells.length; col++) {
//         const dateVal = categoryCells[col];
//         if (dateVal && typeof dateVal === 'string' && dateVal.includes('/')) {
//           dates.push(dateVal);
//           allDates.add(dateVal);
//         }
//       }
      
//       // Extract metrics for each date
//       const metrics = [
//         'score', 'firstContentfulPaint', 'speedIndex', 'timeToInteractive',
//         'totalBlockingTime', 'largestContentfulPaint', 'cumulativeLayoutShift',
//         'firstInputDelay', 'performanceScore', 'accessibilityScore',
//         'bestPracticesScore', 'seoScore'
//       ];
      
//       // Initialize URL data structure
//       if (!historicalData.has(url)) {
//         historicalData.set(url, new Map());
//       }
      
//       // Read metric values for each date
//       metrics.forEach((metricKey, metricIdx) => {
//         const metricRow = metricsStartRow + metricIdx;
//         dates.forEach((date, dateIdx) => {
//           const colIndex = 2 + dateIdx; // B=2, C=3, etc.
//           const cellValue = sheet.getCell(metricRow, colIndex).value;
          
//           // Initialize date entry if doesn't exist
//           if (!historicalData.get(url).has(date)) {
//             historicalData.get(url).set(date, {
//               score: 'N/A',
//               firstContentfulPaint: 'N/A',
//               speedIndex: 'N/A',
//               timeToInteractive: 'N/A',
//               totalBlockingTime: 'N/A',
//               largestContentfulPaint: 'N/A',
//               cumulativeLayoutShift: 'N/A',
//               firstInputDelay: 'N/A',
//               performanceScore: 'N/A',
//               accessibilityScore: 'N/A',
//               bestPracticesScore: 'N/A',
//               seoScore: 'N/A'
//             });
//           }
          
//           // Set metric value
//           historicalData.get(url).get(date)[metricKey] = cellValue !== null && cellValue !== undefined ? cellValue : 'N/A';
//         });
//       });
      
//       // Skip to next URL section (12 metrics + 1 blank row)
//       rowIdx = metricsStartRow + 12 + 1;
//     } else {
//       rowIdx++;
//     }
//   }
  
//   // Convert Set to sorted array
//   const sortedDates = Array.from(allDates).sort((a, b) => parseDate(a) - parseDate(b));
  
//   return { historicalData, sortedDates };
// }

function mergeHistoricalAndNewData(historicalData, newData, today) {
  const merged = new Map();

  const allUrls = new Set([
    ...historicalData.keys(),
    ...newData.keys()
  ]);

  allUrls.forEach(url => {
    const dateMap = new Map();

    // Preserve historical
    if (historicalData.has(url)) {
      for (const [date, metrics] of historicalData.get(url).entries()) {
        dateMap.set(date, { ...metrics });
      }
    }

    // Insert / overwrite today's data ONLY
    if (newData.has(url)) {
      dateMap.set(today, { ...newData.get(url) });
    }

    merged.set(url, dateMap);
  });

  return merged;
}

// Build sheet from scratch with all data (historical + new)
function buildSheetFromScratch(sheet, urlDataMap, allDates, currentDate) {
  // Sort dates chronologically including new date
  const dates = [...new Set([...allDates, currentDate])]
    .sort((a, b) => parseDate(a) - parseDate(b));

  let currentRow = 1;
  const sortedUrls = Array.from(urlDataMap.keys()).sort();

  sortedUrls.forEach(url => {
    const dateMap = urlDataMap.get(url);

    const endCol = getColumnLetter(1 + dates.length);

    // 🔹 URL HEADER
    const urlCell = sheet.getCell(`A${currentRow}`);
    urlCell.value = url;
    urlCell.font = { bold: true, color: { argb: 'FF0563C1' } };
    urlCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE9F3FF' } };
    sheet.mergeCells(`A${currentRow}:${endCol}${currentRow}`);
    currentRow++;

    // 🔹 CATEGORY ROW
    sheet.getCell(`A${currentRow}`).value = 'Category';
    sheet.getCell(`A${currentRow}`).font = { bold: true };
    sheet.getCell(`A${currentRow}`).border = BORDER_ALL;

    dates.forEach((date, idx) => {
      const col = getColumnLetter(2 + idx);
      const cell = sheet.getCell(`${col}${currentRow}`);

      cell.value = date;
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } };
      cell.border = BORDER_ALL;
    });
    currentRow++;

    const metrics = [
      { label: 'Score', key: 'score', highlight: true },
      { label: 'First Contentful Paint', key: 'firstContentfulPaint' },
      { label: 'Speed Index', key: 'speedIndex' },
      { label: 'Time to Interactive', key: 'timeToInteractive' },
      { label: 'Total Blocking Time', key: 'totalBlockingTime' },
      { label: 'Largest Contentful Paint', key: 'largestContentfulPaint' },
      { label: 'Cumulative Layout Shift', key: 'cumulativeLayoutShift' },
      { label: 'First Input Delay', key: 'firstInputDelay' },
      { label: 'Performance Score', key: 'performanceScore', highlight: true },
      { label: 'Accessibility Score', key: 'accessibilityScore', highlight: true },
      { label: 'Best Practices Score', key: 'bestPracticesScore', highlight: true  },
      { label: 'SEO Score', key: 'seoScore', highlight: true }
    ];

    metrics.forEach(metric => {
      const labelCell = sheet.getCell(`A${currentRow}`);
      labelCell.value = metric.label;
      labelCell.font = { bold: true };
      labelCell.border = BORDER_ALL;

      dates.forEach((date, idx) => {
        const col = getColumnLetter(2 + idx);
        let value = dateMap.get(date)?.[metric.key] ?? 'N/A';

        // ✅ PREVENT GOOGLE SHEETS DATE AUTO-CONVERSION
        if (typeof value === 'number') {
            value = String(value);
        }

        const cell = sheet.getCell(`${col}${currentRow}`);
        cell.value = value;
        cell.alignment = { horizontal: 'center' };
        cell.border = BORDER_ALL;

        if (metric.highlight) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFFCE4D6' }
          };
        }

    });

      currentRow++;
    });

    currentRow++;
  });
  
  // Freeze panes for easy scrolling
//   sheet.views = [{ state: 'frozen', ySplit: 2, xSplit: 1 }];
  
  return sheet;
}

// Main processing function
async function generatePageSpeedReport() {
  console.log('🚀 Starting PageSpeed analysis...');
  console.log(`📅 Today's date: ${CURRENT_DATE}\n`);
  
  // Validate/create input file
  try {
    await fs.access(INPUT_FILE);
  } catch {
    console.log(`⚠️ Creating sample ${INPUT_FILE}...`);
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('InputSheet');
    ws.getCell('A1').value = 'URLs';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('A2').value = 'https://www.google.com';
    ws.getCell('A3').value = 'https://www.github.com';
    await wb.xlsx.writeFile(INPUT_FILE);
    console.log(`✅ Created sample file. Add your URLs to column A and run again.`);
    process.exit(0);
  }

  // Read input workbook
  const inputWorkbook = new ExcelJS.Workbook();
  await inputWorkbook.xlsx.readFile(INPUT_FILE);
  const inputSheet = inputWorkbook.getWorksheet('InputSheet');
  
  if (!inputSheet) {
    throw new Error('InputSheet not found! Create sheet named "InputSheet" with URLs in column A');
  }

  // Prepare status column
  if (!inputSheet.getCell('B1').value) {
    inputSheet.getCell('B1').value = 'Status';
    inputSheet.getCell('B1').font = { bold: true };
  }

  // Validate URLs
  const validUrls = [];
  let rowIdx = 2;
  
  console.log('🔍 Validating URLs...\n');
  
  while (true) {
    const cell = inputSheet.getCell(`A${rowIdx}`);
    if (!cell.value || String(cell.value.hyperlink).trim() === '') break;
    
    const url = String(cell.value.hyperlink).trim();
    if (!url) { rowIdx++; continue; }
    
    const status = await getStatusCode(url);
    const statusCell = inputSheet.getCell(`B${rowIdx}`);
    statusCell.value = status;
    
    if (status === '200' || status === '301') {
      validUrls.push({ url, inputRow: rowIdx });
      statusCell.font = { color: { argb: 'FF008000' } };
      console.log(`✅ ${url.substring(0, 40)} - Status: ${status}`);
    } else {
      statusCell.font = { color: { argb: 'FFFF0000' } };
      console.log(`❌ ${url.substring(0, 40)} - Status: ${status}`);
    }
    
    rowIdx++;
    await delay(100);
  }

  console.log(`\n✅ Found ${validUrls.length} valid URLs\n`);
  if (validUrls.length === 0) {
    await inputWorkbook.xlsx.writeFile(OUTPUT_FILE);
    console.log(`✅ Saved status updates to ${OUTPUT_FILE}`);
    return;
  }

  // Fetch PageSpeed data
  const mobileDataMap = new Map();
  const desktopDataMap = new Map();
  
  console.log('📡 Fetching PageSpeed metrics...\n');
  
  for (const { url, inputRow } of validUrls) {
    console.log(`\nProcessing: ${url.substring(0, 50)}`);
    
    // Mobile
    try {
      const data = await fetchPageSpeedData('mobile', url);
    
      mobileDataMap.set(url, data);
      console.log(`  📱 Mobile Score: ${data.score}`);
    } catch (err) {
      console.error(`  ❌ Mobile failed: ${err.message}`);
      inputSheet.getCell(`A${inputRow}`).font = { color: { argb: 'FFFF9900' }, bold: true };
    }
    await delay(RATE_LIMIT_DELAY);
    
    // Desktop
    try {
      const data = await fetchPageSpeedData('desktop', url);
      desktopDataMap.set(url, data);
      console.log(`  💻 Desktop Score: ${data.score}`);
    } catch (err) {
      console.error(`  ❌ Desktop failed: ${err.message}`);
      inputSheet.getCell(`A${inputRow}`).font = { color: { argb: 'FFFF9900' }, bold: true };
    }
    await delay(RATE_LIMIT_DELAY);
  }

  // Create output workbook
  const outputWorkbook = new ExcelJS.Workbook();
  
  // 1. InputSheet (always refresh from input file)
  const outputInputSheet = outputWorkbook.addWorksheet('InputSheet');
  inputSheet.eachRow((row, rowNumber) => {
    row.eachCell((cell, colNumber) => {
      const newCell = outputInputSheet.getCell(rowNumber, colNumber);
      if (!cell.value || String(cell.value.hyperlink).trim() === ''){
        newCell.value = cell.value.hyperlink;
        if (cell.font) newCell.font = { ...cell.font };
        if (cell.fill) newCell.fill = { ...cell.fill };
        if (cell.alignment) newCell.alignment = { ...cell.alignment };
      }
    });
  });
  
  // 2. Load historical data if output file exists
  let historicalMobileData = new Map();
  let historicalDesktopData = new Map();
  let allMobileDates = [];
  let allDesktopDates = [];
  
  try {
    const existingWorkbook = new ExcelJS.Workbook();
    await existingWorkbook.xlsx.readFile(OUTPUT_FILE);
    
    // Extract Mobile historical data
    const existingMobileSheet = existingWorkbook.getWorksheet('Mobile');
    if (existingMobileSheet) {
      const { historicalData, sortedDates } = extractHistoricalData(existingMobileSheet);
      historicalMobileData = historicalData;
      allMobileDates = sortedDates;
      console.log(`📂 Loaded ${sortedDates.length} historical dates from Mobile sheet`);
    }
    
    // Extract Desktop historical data
    const existingDesktopSheet = existingWorkbook.getWorksheet('Desktop');
    if (existingDesktopSheet) {
      const { historicalData, sortedDates } = extractHistoricalData(existingDesktopSheet);
      historicalDesktopData = historicalData;
      allDesktopDates = sortedDates;
      console.log(`📂 Loaded ${sortedDates.length} historical dates from Desktop sheet`);
    }
  } catch (e) {
    console.log(`🆕 No existing ${OUTPUT_FILE} found - starting fresh`);
  }
  
  // 3. Merge historical data with new data
  const mergedMobileData = mergeHistoricalAndNewData(
    historicalMobileData,
    mobileDataMap,
    CURRENT_DATE
    );

    const mergedDesktopData = mergeHistoricalAndNewData(
    historicalDesktopData,
    desktopDataMap,
    CURRENT_DATE
    );
//   const mergedMobileData = new Map();
//   const mergedDesktopData = new Map();
  
  // Process all URLs (union of historical + new URLs)
//   const allUrls = new Set([
//     ...Array.from(historicalMobileData.keys()),
//     ...Array.from(mobileDataMap.keys())
//   ]);
  
//   allUrls.forEach(url => {
//     // Mobile data
//     const historicalMobile = historicalMobileData.get(url) || new Map();
//     const newMobile = mobileDataMap.get(url);
    
//     if (newMobile) {
//       // Use new data for today's date, historical for others
//       mergedMobileData.set(url, newMobile);
      
//       // Preserve historical values for other dates (we'll handle this in buildSheetFromScratch)
//       // We only need today's data in the map - historical dates come from allMobileDates array
//     } else if (historicalMobile.size > 0) {
//       // URL exists historically but not in new data - use first historical entry as placeholder
//       const firstDate = Array.from(historicalMobile.keys())[0];
//       mergedMobileData.set(url, historicalMobile.get(firstDate));
//     }
    
//     // Desktop data (same logic)
//     const historicalDesktop = historicalDesktopData.get(url) || new Map();
//     const newDesktop = desktopDataMap.get(url);
    
//     if (newDesktop) {
//       mergedDesktopData.set(url, newDesktop);
//     } else if (historicalDesktop.size > 0) {
//       const firstDate = Array.from(historicalDesktop.keys())[0];
//       mergedDesktopData.set(url, historicalDesktop.get(firstDate));
//     }
//   });
  
  // 4. Create brand new Mobile sheet (no merge conflicts!)
  console.log(`✏️ Building Mobile sheet with ${allMobileDates.length + 1} dates (chronological order)...`);
  const mobileSheet = outputWorkbook.addWorksheet('Mobile');
  mobileSheet.getColumn('A').width = 28;
  buildSheetFromScratch(mobileSheet, mergedMobileData, allMobileDates, CURRENT_DATE);
  
  // 5. Create brand new Desktop sheet (no merge conflicts!)
  console.log(`✏️ Building Desktop sheet with ${allDesktopDates.length + 1} dates (chronological order)...`);
  const desktopSheet = outputWorkbook.addWorksheet('Desktop');
  desktopSheet.getColumn('A').width = 28;
  buildSheetFromScratch(desktopSheet, mergedDesktopData, allDesktopDates, CURRENT_DATE);

  // Save output file
  await outputWorkbook.xlsx.writeFile(OUTPUT_FILE);
  
  console.log(`\n✅✅✅ SUCCESS! ✅✅✅`);
  console.log(`\n📁 Output: ${OUTPUT_FILE}`);
  console.log(`   • InputSheet: ${validUrls.length} URLs validated`);
  console.log(`   • Mobile: ${mergedMobileData.size} URLs with ${allMobileDates.length + 1} chronological dates`);
  console.log(`   • Desktop: ${mergedDesktopData.size} URLs with ${allDesktopDates.length + 1} chronological dates`);
  console.log(`\n💡 How it works:`);
  console.log(`   • Reads historical data from existing file`);
  console.log(`   • Merges new data WITHOUT modifying existing merges`);
  console.log(`   • Creates brand new sheets with proper chronological order`);
  console.log(`   • Each URL appears in ONE section with all dates side-by-side`);
  console.log(`\n📊 Open in Excel/Google Sheets → data displays perfectly!`);
}

// Execute
generatePageSpeedReport().catch(error => {
  console.error('\n💥 FATAL ERROR:', error.message);
  console.error('\nCommon fixes:');
  console.error('1. Check .env file has valid PSI_API_KEY');
  console.error('2. Ensure URLs in input.xlsx have NO trailing spaces');
  console.error('3. Verify Google Cloud API quota hasn\'t been exceeded');
  if (error.response) {
    console.error('4. API Error:', error.response.status, error.response.data?.error?.message || '');
  }
  if (error.stack) console.error('\nStack trace:', error.stack.substring(0, 500));
  process.exit(1);
});