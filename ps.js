require('dotenv').config();
const ExcelJS = require('exceljs');
const axios = require('axios');
const fs = require('fs').promises;

// Configuration - FIXED TRAILING SPACES!
const INPUT_FILE = 'input.xlsx';
const OUTPUT_FILE = 'pagespeed_metrics.xlsx';
const API_KEY = process.env.PSI_API_KEY;
const PSI_BASE_URL = 'https://www.googleapis.com/pagespeedonline/v5/runPagespeed'; // ✅ NO TRAILING SPACES
const CATEGORIES = ['performance', 'accessibility', 'best-practices', 'seo'];
const RATE_LIMIT_DELAY = 350;
const TIMEOUT = 30000;
const CURRENT_DATE = new Date().toLocaleDateString('en-US', { 
  month: 'numeric', 
  day: 'numeric', 
  year: 'numeric' 
});
// const CURRENT_DATE = new Date("1/30/2026").toLocaleDateString('en-US', { 
//   month: 'numeric', 
//   day: 'numeric', 
//   year: 'numeric' 
// });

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

// Rebuild sheet with proper structure (avoids merge detection issues)
async function rebuildSheet(workbook, sheetName, urlDataMap, currentDate) {
  // Get or create sheet
  let sheet = workbook.getWorksheet(sheetName);
  if (sheet) workbook.removeWorksheet(sheet.id);
  sheet = workbook.addWorksheet(sheetName);
  
  // Set consistent column width
  sheet.getColumn('A').width = 28;
  
  // Metrics configuration
  const metrics = [
    { label: 'Score', key: 'score', isScore: true },
    { label: 'First Contentful Paint', key: 'firstContentfulPaint' },
    { label: 'Speed Index', key: 'speedIndex' },
    { label: 'Time to Interactive', key: 'timeToInteractive' },
    { label: 'Total Blocking Time', key: 'totalBlockingTime' },
    { label: 'Largest Contentful Paint', key: 'largestContentfulPaint' },
    { label: 'Cumulative Layout Shift', key: 'cumulativeLayoutShift' },
    { label: 'First Input Delay', key: 'firstInputDelay' },
    { label: 'Performance Score', key: 'performanceScore', isScore: true },
    { label: 'Accessibility Score', key: 'accessibilityScore', isScore: true },
    { label: 'Best Practices Score', key: 'bestPracticesScore', isScore: true },
    { label: 'SEO Score', key: 'seoScore', isScore: true }
  ];

  // Collect all dates (existing + new)
  const allDates = [currentDate];
  
  // Start writing data
  let currentRow = 1;
  
  for (const [url, data] of urlDataMap.entries()) {
    // URL header row - MERGE PROPERLY ACROSS ALL DATE COLUMNS
    const dateCount = allDates.length;
    const endCol = getColumnLetter(1 + dateCount); // A + dateCount columns
    
    // Set URL value FIRST
    sheet.getCell(`A${currentRow}`).value = url.trim();
    
    // THEN merge (critical order for Excel compatibility)
    sheet.mergeCells(`A${currentRow}:${endCol}${currentRow}`);
    
    // Style merged cell
    sheet.getCell(`A${currentRow}`).font = { 
      size: 12, 
      bold: true,
      color: { argb: 'FF0066CC' },
      underline: true
    };
    sheet.getCell(`A${currentRow}`).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE7F3FF' }
    };
    sheet.getCell(`A${currentRow}`).alignment = { vertical: 'middle', horizontal: 'left' };
    sheet.getRow(currentRow).height = 22;
    currentRow++;
    
    // Category row
    sheet.getCell(`A${currentRow}`).value = 'Category';
    sheet.getCell(`A${currentRow}`).font = { bold: true };
    sheet.getCell(`A${currentRow}`).alignment = { vertical: 'middle' };
    
    // Date headers
    allDates.forEach((date, idx) => {
      const col = getColumnLetter(2 + idx); // B, C, D...
      sheet.getCell(`${col}${currentRow}`).value = date;
      sheet.getCell(`${col}${currentRow}`).font = { bold: true, color: { argb: 'FFFFFFFF' } };
      sheet.getCell(`${col}${currentRow}`).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF4472C4' }
      };
      sheet.getCell(`${col}${currentRow}`).alignment = { horizontal: 'center', vertical: 'middle' };
      sheet.getColumn(col).width = 13;
    });
    sheet.getRow(currentRow).height = 20;
    currentRow++;
    
    // Metric rows
    metrics.forEach(metric => {
      // Metric label
      sheet.getCell(`A${currentRow}`).value = metric.label;
      sheet.getCell(`A${currentRow}`).font = { bold: true };
      sheet.getCell(`A${currentRow}`).alignment = { vertical: 'middle' };
      
      // Metric values for each date
      allDates.forEach((date, idx) => {
        const col = getColumnLetter(2 + idx);
        const value = (date === currentDate && data) 
          ? (metric.isScore ? (data[metric.key] ?? 'N/A') : (data[metric.key] ?? 'N/A'))
          : 'N/A';
        
        sheet.getCell(`${col}${currentRow}`).value = value;
        sheet.getCell(`${col}${currentRow}`).alignment = { horizontal: 'center', vertical: 'middle' };
        
        // Style score metrics
        if (metric.isScore) {
          sheet.getCell(`${col}${currentRow}`).fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFFCE4D6' }
          };
        }
      });
      currentRow++;
    });
    
    // Blank row separator
    currentRow++;
  }
  
  // Freeze header rows for easy scrolling
  sheet.views = [{ state: 'frozen', ySplit: 2 }];
  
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

  // Create output workbook with 3 sheets
  const outputWorkbook = new ExcelJS.Workbook();
  
  // 1. InputSheet (copy from input workbook)
  const outputInputSheet = outputWorkbook.addWorksheet('InputSheet');
  inputSheet.eachRow((row, rowNumber) => {
    row.eachCell((cell, colNumber) => {
      const newCell = outputInputSheet.getCell(rowNumber, colNumber);
      newCell.value = cell.value.hyperlink;
      if (cell.font) newCell.font = { ...cell.font };
      if (cell.fill) newCell.fill = { ...cell.fill };
    });
  });
  
  // 2. Mobile sheet - REBUILT PROPERLY (no merge detection issues)
  console.log('\n✏️ Building Mobile sheet...');
  await rebuildSheet(outputWorkbook, 'Mobile', mobileDataMap, CURRENT_DATE);
  
  // 3. Desktop sheet - REBUILT PROPERLY
  console.log('✏️ Building Desktop sheet...');
  await rebuildSheet(outputWorkbook, 'Desktop', desktopDataMap, CURRENT_DATE);

  // Save with proper commit
  await outputWorkbook.xlsx.writeFile(OUTPUT_FILE);
  
  console.log(`\n✅✅✅ SUCCESS! ✅✅✅`);
  console.log(`\n📁 Output: ${OUTPUT_FILE}`);
  console.log(`   • InputSheet: ${validUrls.length} URLs validated`);
  console.log(`   • Mobile: Metrics organized by date (columns = dates, rows = metrics)`);
  console.log(`   • Desktop: Same structure for desktop metrics`);
  console.log(`\n💡 Tips:`);
  console.log(`   • Open in Excel/Google Sheets → data will display correctly`);
  console.log(`   • Run daily to add new date columns automatically`);
  console.log(`   • Score metrics have light orange background`);
}

// Execute
generatePageSpeedReport().catch(error => {
  console.error('\n💥 FATAL ERROR:', error.message);
  console.error('\nCommon fixes:');
  console.error('1. Check .env file has valid PSI_API_KEY');
  console.error('2. Ensure URLs in input.xlsx have NO trailing spaces');
  console.error('3. Verify Google Cloud API quota hasn\'t been exceeded');
  if (error.stack) console.error('\nStack trace:', error.stack.substring(0, 500));
  process.exit(1);
});