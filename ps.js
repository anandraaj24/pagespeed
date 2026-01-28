require('dotenv').config();
const ExcelJS = require('exceljs');
const axios = require('axios');
const fs = require('fs').promises;

// Configuration.
const INPUT_FILE = 'input.xlsx';
const OUTPUT_FILE = 'pagespeed_results.xlsx';
const API_KEY = process.env.PSI_API_KEY;
const PSI_BASE_URL = 'https://www.googleapis.com/pagespeedonline/v5/runPagespeed';
const CATEGORIES = ['performance', 'accessibility', 'best-practices', 'seo'];
const RATE_LIMIT_DELAY = 350; // ms between API calls (stay under 5 req/sec quota)
const TIMEOUT = 30000; // 30 seconds

// Validate environment.
if (!API_KEY) {
  console.error('ERROR: PSI_API_KEY not found in environment variables!');
  console.error('Create a .env file with: PSI_API_KEY=your_api_key_here');
  process.exit(1);
}

// Build PageSpeed API URL.
function buildPsiUrl(strategy, url) {
  const categoryParams = CATEGORIES.map(cat => `&category=${encodeURIComponent(cat)}`).join('');
  return `${PSI_BASE_URL}?url=${encodeURIComponent(url)}&key=${API_KEY}&strategy=${strategy}${categoryParams}`;
}

// Get HTTP status without following redirects.
async function getStatusCode(url) {
  try {
    const response = await axios.get(url, {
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

// Fetch and parse PageSpeed data.
async function fetchPageSpeedData(strategy, url) {
  const apiUrl = buildPsiUrl(strategy, url);
  
  try {
    const response = await axios.get(apiUrl);
    const lhr = response.data.lighthouseResult;
    
    if (!lhr) {
      throw new Error('Missing lighthouseResult in API response');
    }

    const audits = lhr.audits;
    const cats = lhr.categories;
    
    return {
      url,
      score: (cats.performance?.score ?? 0) * 100,
      firstContentfulPaint: audits['first-contentful-paint']?.displayValue || 'N/A',
      speedIndex: audits['speed-index']?.displayValue || 'N/A',
      timeToInteractive: audits.interactive?.displayValue || 'N/A',
      totalBlockingTime: audits['total-blocking-time']?.displayValue || 'N/A',
      largestContentfulPaint: audits['largest-contentful-paint']?.displayValue || 'N/A',
      cumulativeLayoutShift: audits['cumulative-layout-shift']?.displayValue || 'N/A',
      firstInputDelay: audits['max-potential-fid']?.displayValue || 'N/A',
      performanceScore: (cats.performance?.score ?? 0) * 100,
      accessibilityScore: (cats.accessibility?.score ?? 0) * 100,
      bestPracticesScore: (cats['best-practices']?.score ?? 0) * 100,
      seoScore: (cats.seo?.score ?? 0) * 100
    };
  } catch (error) {
    const msg = error.response 
      ? `API ${error.response.status}: ${JSON.stringify(error.response.data)}` 
      : error.message;
    throw new Error(`PSI fetch failed (${strategy}): ${msg}`);
  }
}

// Simple rate limiter.
function delay(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

// Main processing function.
async function generatePageSpeedReport() {
  console.log('🚀 Starting PageSpeed analysis...');
  
  // Validate input file.
  try {
    await fs.access(INPUT_FILE);
  } catch {
    throw new Error(`Input file "${INPUT_FILE}" not found! Create an Excel file with "InputSheet" containing URLs in column A (starting row 2)`);
  }

  // Initialize workbook.
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(INPUT_FILE);
  
  // Get or create InputSheet.
  let inputSheet = workbook.getWorksheet('InputSheet');
  if (!inputSheet) {
    throw new Error('InputSheet not found in input.xlsx! Create a sheet named "InputSheet" with URLs in column A');
  }

  // Prepare status column.
  inputSheet.getCell('B1').value = 'Status';
  inputSheet.getCell('B1').font = { bold: true, color: { argb: 'FF000000' } };

  // Collect URLs to process.
  const validUrls = [];
  let rowIdx = 2;
  
  while (true) {
    const cell = inputSheet.getCell(`A${rowIdx}`);
    // console.log(cell.value)
    if (!cell.value || String(cell.value.hyperlink).trim() === '') break;
    
    const url = String(cell.value.hyperlink).trim();
    console.log(`🔍 Checking URL: ${url}`);
    const status = await getStatusCode(url);
    const statusCell = inputSheet.getCell(`B${rowIdx}`);
    
    statusCell.value = status;
    
    if (status === '200' || status === '301') {
      validUrls.push({ url, inputRow: rowIdx });
      statusCell.font = { color: { argb: 'FF008000' } }; // Green.
    } else {
      statusCell.font = { color: { argb: 'FFFF0000' } }; // Red.
      console.warn(`⚠️ Skipping ${url} (Status: ${status})`);
    }
    
    rowIdx++;
    await delay(100); // Gentle rate limit for status checks.
  }

  console.log(`✅ Found ${validUrls.length} valid URLs out of ${rowIdx - 2} total`);

  // Remove existing result sheets.
  ['Mobile', 'Desktop'].forEach(sheetName => {
    const sheet = workbook.getWorksheet(sheetName);
    if (sheet) workbook.removeWorksheet(sheet.id);
  });

  // Create result sheets with headers.
  const createSheet = (name) => {
    const sheet = workbook.addWorksheet(name);
    sheet.getRow(1).values = [
      'URL', 'Score', 'First Contentful Paint', 'Speed Index', 'Time to Interactive',
      'Total Blocking Time', 'Largest Contentful Paint', 'Cumulative Layout Shift',
      'First Input Delay', 'Performance Score', 'Accessibility Score',
      'Best Practices Score', 'SEO Score'
    ];
    sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    sheet.getRow(1).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: name === 'Mobile' ? 'FF3F51B5' : 'FF2196F3' }
    };
    sheet.columns = [{ width: 35 }, { width: 8 }, { width: 12 }, { width: 12 }, { width: 12 },
                    { width: 12 }, { width: 12 }, { width: 12 }, { width: 12 },
                    { width: 8 }, { width: 8 }, { width: 8 }, { width: 8 }];
    return sheet;
  };

  const mobileSheet = createSheet('Mobile');
  const desktopSheet = createSheet('Desktop');
  let resultRow = 2;

  // Process valid URLs.
  for (const { url, inputRow } of validUrls) {
    console.log(`\n📡 Processing: ${url}`);
    let mobileData = null;
    let desktopData = null;
    let hasError = false;

    // Fetch mobile data.
    try {
      mobileData = await fetchPageSpeedData('mobile', url);
      console.log(`📱 Mobile score: ${mobileData.score.toFixed(0)}%`);
    } catch (err) {
      console.error(`❌ Mobile failed: ${err.message}`);
      hasError = true;
    }
    await delay(RATE_LIMIT_DELAY);

    // Fetch desktop data.
    try {
      desktopData = await fetchPageSpeedData('desktop', url);
      console.log(`💻 Desktop score: ${desktopData.score.toFixed(0)}%`);
    } catch (err) {
      console.error(`❌ Desktop failed: ${err.message}`);
      hasError = true;
    }
    await delay(RATE_LIMIT_DELAY);

    // Write mobile results.
    if (mobileData) {
      mobileSheet.getRow(resultRow).values = Object.values(mobileData);
    } else {
      mobileSheet.getCell(`A${resultRow}`).value = url;
      mobileSheet.getCell(`A${resultRow}`).font = { color: { argb: 'FFFF0000' }, italic: true };
      hasError = true;
    }

    // Write desktop results.
    if (desktopData) {
      desktopSheet.getRow(resultRow).values = Object.values(desktopData);
    } else {
      desktopSheet.getCell(`A${resultRow}`).value = url;
      desktopSheet.getCell(`A${resultRow}`).font = { color: { argb: 'FFFF0000' }, italic: true };
      hasError = true;
    }

    // Highlight failed rows in input sheet.
    if (hasError) {
      inputSheet.getCell(`A${inputRow}`).font = { color: { argb: 'FFFF9900' }, bold: true };
    }
    
    resultRow++;
  }

  // Finalize and save.
  await workbook.xlsx.writeFile(OUTPUT_FILE);
  console.log(`\n✅ Report saved to "${OUTPUT_FILE}"`);
  console.log(`   - InputSheet: Status updated (green=valid, red=invalid, orange=PSI error)`);
  console.log(`   - Mobile/Desktop sheets: ${validUrls.length} URLs processed`);
  console.log(`\n💡 Pro Tip: Open Excel > Data > Refresh All to update formatting`);
}

// Execute with error handling.
generatePageSpeedReport()
  .catch(error => {
    console.error('\n💥 CRITICAL ERROR:', error.message);
    if (error.stack) console.error(error.stack);
    process.exit(1);
  });