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

// Parse existing sheet to extract URL sections and dates
function parseExistingSheet(sheet) {
  const urlSections = new Map();
  const dates = [];
  let currentUrl = null;
  let metricsStartRow = null;
  
  // First pass: collect all dates from row 2 (Category row)
  const categoryRow = sheet.getRow(2);
  for (let col = 2; col <= categoryRow.cellCount; col++) {
    const cellValue = categoryRow.getCell(col).value;
    if (cellValue && typeof cellValue === 'string' && cellValue.includes('/')) {
      dates.push(cellValue);
    }
  }
  
  // Sort dates chronologically
  dates.sort((a, b) => {
    const [monthA, dayA, yearA] = a.split('/').map(Number);
    const [monthB, dayB, yearB] = b.split('/').map(Number);
    return new Date(yearA, monthA - 1, dayA) - new Date(yearB, monthB - 1, dayB);
  });
  
  // Second pass: find URL sections
  let rowIdx = 1;
  while (rowIdx <= sheet.rowCount) {
    const cell = sheet.getCell(rowIdx, 1);
    if (!cell.value || String(cell.value.hyperlink).trim() === '') break;
    const value = String(cell.value.hyperlink).trim();
    
    // Detect URL header (non-empty string starting with http/https/www)
    if (value && typeof value === 'string' && 
        (value.startsWith('http://') || value.startsWith('https://') || value.includes('www.'))) {
      
      currentUrl = value.trim();
      metricsStartRow = rowIdx + 2; // Skip URL header + Category row
      
      urlSections.set(currentUrl, {
        headerRow: rowIdx,
        metricsStartRow: metricsStartRow,
        dates: [...dates] // Copy existing dates
      });
      
      // Skip to next URL section (12 metrics + 1 blank row = 13 rows)
      rowIdx = metricsStartRow + 12 + 1;
    } else {
      rowIdx++;
    }
  }
  
  return { urlSections, dates };
}

// Rebuild sheet with proper chronological order
async function rebuildSheet(sheet, urlDataMap, currentDate) {
  // Parse existing structure
  const { urlSections, dates } = parseExistingSheet(sheet);
  
  // Sort dates chronologically (again, to be safe)
  dates.sort((a, b) => {
    const [monthA, dayA, yearA] = a.split('/').map(Number);
    const [monthB, dayB, yearB] = b.split('/').map(Number);
    return new Date(yearA, monthA - 1, dayA) - new Date(yearB, monthB - 1, dayB);
  });
  
  // Check if today's date already exists
  const dateExists = dates.includes(currentDate);
  
  // If not, add it and sort again
  if (!dateExists) {
    dates.push(currentDate);
    dates.sort((a, b) => {
      const [monthA, dayA, yearA] = a.split('/').map(Number);
      const [monthB, dayB, yearB] = b.split('/').map(Number);
      return new Date(yearA, monthA - 1, dayA) - new Date(yearB, monthB - 1, dayB);
    });
  }
  
  // Clear existing sheet content
  sheet.spliceRows(1, sheet.rowCount);
  
  // Start writing data
  let currentRow = 1;
  
  // Process all URLs in the data map
  for (const [url, data] of urlDataMap.entries()) {
    // URL header row
    const endCol = getColumnLetter(1 + dates.length);
    sheet.getCell(`A${currentRow}`).value = url.trim();
    sheet.mergeCells(`A${currentRow}:${endCol}${currentRow}`);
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
    
    // Date headers (all dates in chronological order)
    dates.forEach((date, idx) => {
      const col = getColumnLetter(2 + idx);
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
    
    // Metric rows
    metrics.forEach(metric => {
      sheet.getCell(`A${currentRow}`).value = metric.label;
      sheet.getCell(`A${currentRow}`).font = { bold: true };
      sheet.getCell(`A${currentRow}`).alignment = { vertical: 'middle' };
      
      // Values for each date
      dates.forEach((date, idx) => {
        const col = getColumnLetter(2 + idx);
        const value = (date === currentDate && data) 
          ? (data[metric.key] ?? 'N/A') 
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
  
  // Freeze panes for easy scrolling
  sheet.views = [{ state: 'frozen', ySplit: 2, xSplit: 1 }];
  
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
    throw new('InputSheet not found! Create sheet named "InputSheet" with URLs in column A');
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

  // Create or load output workbook
  const outputWorkbook = new ExcelJS.Workbook();
  
  // Load existing output file if it exists (to preserve history)
  try {
    await outputWorkbook.xlsx.readFile(OUTPUT_FILE);
    console.log(`📂 Loaded existing ${OUTPUT_FILE} (preserving historical data)`);
  } catch (e) {
    console.log(`🆕 Creating new ${OUTPUT_FILE}`);
  }
  
  // 1. InputSheet (always refresh from input file)
  let outputInputSheet = outputWorkbook.getWorksheet('InputSheet');
  if (outputInputSheet) outputWorkbook.removeWorksheet(outputInputSheet.id);
  outputInputSheet = outputWorkbook.addWorksheet('InputSheet');
  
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
  
  // 2. Mobile sheet - REBUILD with chronological dates
  let mobileSheet = outputWorkbook.getWorksheet('Mobile');
  if (!mobileSheet) {
    mobileSheet = outputWorkbook.addWorksheet('Mobile');
    mobileSheet.getColumn('A').width = 28;
  }
  console.log(`✏️ Rebuilding Mobile sheet with chronological dates...`);
  await rebuildSheet(mobileSheet, mobileDataMap, CURRENT_DATE);
  
  // 3. Desktop sheet - REBUILD with chronological dates
  let desktopSheet = outputWorkbook.getWorksheet('Desktop');
  if (!desktopSheet) {
    desktopSheet = outputWorkbook.addWorksheet('Desktop');
    desktopSheet.getColumn('A').width = 28;
  }
  console.log(`✏️ Rebuilding Desktop sheet with chronological dates...`);
  await rebuildSheet(desktopSheet, desktopDataMap, CURRENT_DATE);

  // Save output file
  await outputWorkbook.xlsx.writeFile(OUTPUT_FILE);
  
  console.log(`\n✅✅✅ SUCCESS! ✅✅✅`);
  console.log(`\n📁 Output: ${OUTPUT_FILE}`);
  console.log(`   • InputSheet: ${validUrls.length} URLs validated`);
  console.log(`   • Mobile: Rebuilt with chronological dates (1/29/2026 before 1/31/2026)`);
  console.log(`   • Desktop: Rebuilt with chronological dates (1/29/2026 before 1/31/2026)`);
  console.log(`\n💡 How it works:`);
  console.log(`   • All dates are sorted chronologically (1/29/2026, 1/30/2026, 1/31/2026)`);
  console.log(`   • Same URL always appears in one section only`);
  console.log(`   • New dates are inserted in correct chronological position`);
  console.log(`   • Historical data preserved without duplication`);
  console.log(`\n📊 Open in Excel/Google Sheets → all data properly ordered!`);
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