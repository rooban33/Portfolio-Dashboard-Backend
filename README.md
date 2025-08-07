# Portfolio Management API

A Node.js Express API for managing and analyzing investment portfolio data from Excel files. This API provides comprehensive portfolio analytics including performance metrics, allocation analysis, and individual holdings information.

## Features

- Portfolio summary with key metrics
- Performance tracking with rolling returns calculation
- Asset allocation analysis by sector and market cap
- Individual stock holdings management
- Benchmark comparison (Portfolio vs Nifty 50 vs Gold)

## Installation

```bash
npm install express cors xlsx
```

## Prerequisites

- Node.js installed on your system
- An Excel file named `Data.xlsx` in the project root directory

## Excel File Structure

The API expects an Excel file with the following sheets (by index):
- **Sheet 0**: Individual Holdings
- **Sheet 1**: Performance Timeline Data
- **Sheet 2**: Portfolio Summary Metrics
- **Sheet 3**: Sector Allocation
- **Sheet 4**: Market Cap Allocation
- **Sheet 5**: Top/Worst Performers

## API Endpoints

### 1. Health Check
```
GET /
```
Returns API status and platform information.

### 2. Portfolio Summary
```
GET /api/portfolio/summary
```
Returns comprehensive portfolio overview including:
- Total portfolio value
- Total invested amount
- Total gain/loss (absolute and percentage)
- Diversification score
- Risk level
- Top and worst performing stocks

### 3. Performance Analysis
```
GET /api/portfolio/performance
```
Returns performance data with timeline and rolling returns comparison.

**Response includes:**
- Complete timeline data (portfolio, Nifty 50, gold prices)
- Rolling returns for 1 month, 3 months, and 1 year
- Benchmark comparison data

### 4. Asset Allocation
```
GET /api/portfolio/allocation
```
Returns portfolio allocation breakdown by:
- Sector distribution
- Market cap classification

### 5. Individual Holdings
```
GET /api/portfolio/holdings
```
Returns detailed information for each stock holding including current value, gains/losses, and performance metrics.

## Calculation Logic

### Rolling Returns Calculation

The API implements a sophisticated rolling returns calculation using the `returnsHelper` function:

```javascript
function returnsHelper(timeline, gap)
```

**Logic:**
1. **Rolling Window Approach**: For each possible investment period in the dataset, calculates the return percentage
2. **Gap Parameter**: Defines the time period (1 = 1 month, 2 = 3 months, etc.)
3. **Return Formula**: `((End Value - Start Value) / Start Value) * 100`
4. **Average Calculation**: Takes the mean of all possible rolling period returns

**Example for 1-month returns:**
- If you have 12 months of data, it calculates returns for months (1→2, 2→3, 3→4, ..., 11→12)
- Takes the average of all these 11 return calculations
- This provides a more stable and representative return metric than simple point-to-point calculation

### Date Conversion Logic

Excel dates are stored as serial numbers. The API converts them using:
```javascript
const excelDateToJSDate = (serial) => {
    const utc_days = Math.floor(serial - 25569);
    const utc_value = utc_days * 86400;
    return new Date(utc_value * 1000);
};
```

### Performance Metrics

- **1 Month & 3 Month Returns**: Calculated using rolling returns methodology
- **1 Year Returns**: Direct percentage calculation from the Excel data
- **Gain/Loss Percentage**: Automatically converted from decimal to percentage format
- **Price Precision**: All price-related fields rounded to 2 decimal places

### Data Transformation

The API uses a flexible column mapping system that transforms Excel column names to consistent API field names:

```javascript
const columns = [
    {key: 'Excel Column Name', header: 'apiFieldName'},
    // ...
];
```

This ensures consistent output regardless of Excel file formatting variations.

## Server Configuration

- **Port**: 3001 (configurable via PORT variable)
- **CORS**: Enabled for cross-origin requests
- **Host**: Binds to '0.0.0.0' for external access
- **Body Parser**: JSON parsing enabled

## Usage Example

```bash
# Start the server
node server.js

# Test endpoints
curl http://localhost:3001/
curl http://localhost:3001/api/portfolio/summary
curl http://localhost:3001/api/portfolio/performance
```

## Error Handling

The API assumes proper Excel file structure. Ensure your Excel file contains all required sheets and columns as expected by the transformation logic.

## Technical Notes

- Uses `xlsx` library for Excel file processing
- Implements functional programming patterns for data transformation
- Optimized for performance with single file read on startup
- All financial calculations maintain appropriate precision