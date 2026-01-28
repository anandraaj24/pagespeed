## Setup & Usage Guide

### 1. Prerequisites
```bash
npm install exceljs axios dotenv
```

### 2. Create `.env` file
```env
PSI_API_KEY=your_google_cloud_api_key_here
```
*(Get API key from [Google Cloud Console](https://console.cloud.google.com/apis/credentials) with PageSpeed Insights API enabled)*

### 3. Prepare Input File (`input.xlsx`)
- Create Excel file with sheet named **`InputSheet`**
- Column A (starting row 2): List of URLs to test
- Row 1 can contain header (e.g., "URLs")
- Example:
  | A | B |
  |---|---|
  | **URLs** | **Status** |
  | https://example.com | |
  | https://google.com | |

### 4. Run the script
```bash
node pagespeed-report.js
```

### 5. Output File (`pagespeed_results.xlsx`)
Contains three sheets:
1. **InputSheet** (updated):
   - Column B: HTTP status codes
   - Green text = Valid (200/301)
   - Red text = Invalid status
   - Orange URL text = PSI processing error
   
2. **Mobile**:
   - All mobile metrics with blue header
   - Failed URLs shown in red italic
   
3. **Desktop**:
   - All desktop metrics with darker blue header
   - Failed URLs shown in red italic

## Key Features

✅ **Accurate Status Checking**  
- Doesn't follow redirects (matches Apps Script behavior)
- Handles timeouts/network errors gracefully

✅ **PSI API Best Practices**  
- Automatic rate limiting (350ms between calls)
- Full error diagnostics in console
- Handles missing audit values safely
- 30-second timeout per request

✅ **Professional Excel Output**  
- Color-coded headers (Mobile=indigo, Desktop=blue)
- Optimized column widths
- Status indicators with color semantics
- Bold headers with white text on colored background
- Failed entries highlighted in red italic

✅ **Robust Error Handling**  
- Input validation with clear error messages
- Separate mobile/desktop error handling (unlike original script)
- Environment variable validation
- Detailed console logging during processing

✅ **Security & Maintenance**  
- API key never hardcoded (uses `.env`)
- No Google Drive dependencies
- Clear separation of concerns
- Type-safe value extraction with fallbacks

## Important Notes

⚠️ **API Quotas**: Free tier allows 25,000 requests/day and 5 requests/second. The 350ms delay stays safely under limits. For large batches:
- Add `?quotaUser=custom_id` to API requests
- Implement exponential backoff for 429 errors (not included for brevity)

⚠️ **Metric Names**: Uses exact audit IDs from Lighthouse v9+ (current PSI version). If metrics change in future API versions, update audit keys in `fetchPageSpeedData`.

⚠️ **Excel Formatting**: Some Excel clients require "Refresh All" (Data tab) to apply styles immediately after opening.

💡 **Pro Enhancement**: For enterprise use, add:
- Retry logic for transient errors
- JSON response archiving to local folder
- CSV fallback export option
- Progress bar using `cli-progress` package