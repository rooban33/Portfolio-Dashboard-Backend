const express = require('express');
const cors = require('cors');
const fs = require('fs');

const app = express();
const PORT = 3001;

app.use(cors());
app.use(express.json());

// Check if Excel file exists before loading
let workbook;
const XLSX = require('xlsx');

try {
    if (!fs.existsSync('./Data.xlsx')) {
        throw new Error('Data.xlsx file not found');
    }
    workbook = XLSX.readFile('./Data.xlsx');
    console.log('Excel file loaded successfully');
} catch (error) {
    console.error('Error loading Excel file:', error.message);
    process.exit(1);
}

const checkRequest = async (req, res, next) => {
    try {
        const clientIP = req.ip || req.connection.remoteAddress || req.socket.remoteAddress;
        const cleanIP = clientIP.replace('::ffff:', '');
        console.log(`Request form ${cleanIP} to the endPoint ${req.originalUrl}`);
        return next();
    } catch (error) {
        console.error('Error in checkRequest middleware:', error.message);
        return next();
    }
}

app.use(checkRequest)

app.get('/api/portfolio/summary', (req, res) => {
    try {
        const columns = [
            {key:'totalValue',header:'Total Portfolio Value'},
            {key:'Total Invested Amount', header:'totalInvested'},
            {key:'Total Gain/Loss',header:'totalGainLoss'},
            {key:'Total Gain/Loss %',header:'totalGainLossPercent'},
            {key:'Diversification Score',header:'diversificationScore'},
            {key:'Risk Level',header:'riskLevel'}
        ]

        if (!workbook.SheetNames[2]) {
            return res.status(500).json({ error: 'Required sheet not found in Excel file' });
        }

        const sheetName1 = workbook.SheetNames[2]; 
        const worksheet1 = workbook.Sheets[sheetName1];
        const jsonData1 = XLSX.utils.sheet_to_json(worksheet1);

        const summary = jsonData1.reduce((acc, row) => {
            const co = columns.find(col => col.key === row['Metric']);
            if (co) {
                acc[co.header] = row['Value'];
            }
            return acc;
        }, {});

        if (!workbook.SheetNames[5]) {
            return res.status(500).json({ error: 'Performance sheet not found in Excel file' });
        }

        const sheetName2 = workbook.SheetNames[5]; 
        const worksheet2 = workbook.Sheets[sheetName2];
        const jsonData2 = XLSX.utils.sheet_to_json(worksheet2);

        if (jsonData2.length >= 2) {
            summary['topPerformer'] = {
                'symbol': jsonData2[0]['Symbol'] || 'N/A',
                'name': jsonData2[0]['Company Name'] || 'N/A',
                'gainPercent': Number((jsonData2[0]['Performance'] * 100).toFixed(1)) || 0
            }
            summary['worstPerformer'] = {
                'symbol': jsonData2[1]['Symbol'] || 'N/A',
                'name': jsonData2[1]['Company Name'] || 'N/A',
                'gainPercent': Number((jsonData2[1]['Performance'] * 100).toFixed(1)) || 0
            }
        }

        res.json(summary);
    } catch (error) {
        console.error('Error in /api/portfolio/summary:', error.message);
        res.status(500).json({ error: 'Failed to fetch portfolio summary' });
    }
})

function returnsHelper(timeline, gap) {
    try {
        let sumPortfolio = 0, sumGold = 0, sumNifty = 0;
        let i = 0, j = gap;

        while (j < timeline.length) {
            const portfolioChange = ((timeline[j]['portfolio'] - timeline[i]['portfolio']) * 100 / timeline[i]['portfolio']);
            const goldChange = ((timeline[j]['gold'] - timeline[i]['gold']) * 100 / timeline[i]['gold']);
            const niftyChange = ((timeline[j]['nifty50'] - timeline[i]['nifty50']) * 100 / timeline[i]['nifty50']);
            
            if (!isNaN(portfolioChange)) sumPortfolio += portfolioChange;
            if (!isNaN(goldChange)) sumGold += goldChange;
            if (!isNaN(niftyChange)) sumNifty += niftyChange;
            
            i++;
            j++;
        }

        const count = timeline.length - gap;
        return {
            portfolio: count > 0 ? Number((sumPortfolio / count).toFixed(1)) : 0,
            gold: count > 0 ? Number((sumGold / count).toFixed(1)) : 0,
            nifty: count > 0 ? Number((sumNifty / count).toFixed(1)) : 0
        };
    } catch (error) {
        console.error('Error in returnsHelper:', error.message);
        return { portfolio: 0, gold: 0, nifty: 0 };
    }
}

app.get('/api/portfolio/performance', (req, res) => {
    try {
        if (!workbook.SheetNames[1]) {
            return res.status(500).json({ error: 'Performance data sheet not found' });
        }

        const sheetName1 = workbook.SheetNames[1]; 
        const worksheet1 = workbook.Sheets[sheetName1];
        const jsonData1 = XLSX.utils.sheet_to_json(worksheet1);

        const excelDateToJSDate = (serial) => {
            const utc_days = Math.floor(serial - 25569);
            const utc_value = utc_days * 86400;
            return new Date(utc_value * 1000);
        };

        const timeline = jsonData1.map(row => {
            const transformedRow = {};
            try {
                transformedRow['date'] = excelDateToJSDate(row['Date']).toISOString().split('T')[0];
            } catch (dateError) {
                transformedRow['date'] = new Date().toISOString().split('T')[0]; // fallback to today
            }
            transformedRow['portfolio'] = row['Portfolio Value (₹)'] || 0;
            transformedRow['nifty50'] = row['Nifty 50'] || 0;
            transformedRow['gold'] = row['Gold (₹/10g)'] || 0;
            return transformedRow;
        });

        const result_1_month = returnsHelper(timeline, 1);
        const result_3_month = returnsHelper(timeline, 2);
        
        const port_1 = result_1_month.portfolio;
        const gold_1 = result_1_month.gold;
        const nifty_1 = result_1_month.nifty;
        
        const port_3 = result_3_month.portfolio;
        const gold_3 = result_3_month.gold;
        const nifty_3 = result_3_month.nifty;

        // Check if index 11 exists before accessing
        const port_y = jsonData1[11] ? Number((jsonData1[11]['Portfolio Return %'] * 100).toFixed(1)) : 0;
        const gold_y = jsonData1[11] ? Number((jsonData1[11]['Gold Return %'] * 100).toFixed(1)) : 0;
        const nifty_y = jsonData1[11] ? Number((jsonData1[11]['Nifty 50 Return %'] * 100).toFixed(1)) : 0;

        res.json({
            "timeline": timeline,
            "returns": {
                "portfolio": {
                    "1month": port_1,
                    "3months": port_3,
                    "1year": port_y
                },
                "nifty50": {
                    "1month": nifty_1,
                    "3months": nifty_3,
                    "1year": nifty_y
                },
                "gold": {
                    "1month": gold_1,
                    "3months": gold_3,
                    "1year": gold_y
                }
            }
        });
    } catch (error) {
        console.error('Error in /api/portfolio/performance:', error.message);
        res.status(500).json({ error: 'Failed to fetch portfolio performance' });
    }
})

function transformHelper(sheet, keyColumn) {
    try {
        const jsonData = XLSX.utils.sheet_to_json(sheet);

        return jsonData.map(row => {
            return {
                [row[keyColumn] || 'Unknown']: {
                    value: row['Value (₹)'] || 0,
                    percentage: Number(((row['Percentage'] || 0) * 100).toFixed(1))
                }
            };
        });
    } catch (error) {
        console.error('Error in transformHelper:', error.message);
        return [];
    }
}

app.get('/api/portfolio/allocation', (req, res) => {
    try {
        if (!workbook.SheetNames[3] || !workbook.SheetNames[4]) {
            return res.status(500).json({ error: 'Allocation data sheets not found' });
        }

        const sheetName1 = workbook.SheetNames[3]; 
        const worksheet1 = workbook.Sheets[sheetName1];

        const sheetName2 = workbook.SheetNames[4]; 
        const worksheet2 = workbook.Sheets[sheetName2];

        const transformedData1 = transformHelper(worksheet1, 'Sector');
        const transformedData2 = transformHelper(worksheet2, 'Market Cap');

        res.json({
            "BySector": transformedData1,
            "byMarketCap": transformedData2
        });
    } catch (error) {
        console.error('Error in /api/portfolio/allocation:', error.message);
        res.status(500).json({ error: 'Failed to fetch portfolio allocation' });
    }
})

app.get('/api/portfolio/holdings', (req, res) => {
    try {
        const columns = [
            {key:'Symbol',header:'symbol'},
            {key:'Company Name', header:'name'},
            {key:'Quantity',header:'quantity'},
            {key:'Avg Price ₹',header:'avgPrice'},
            {key:'Current Price (₹)',header:'currentPrice'},
            {key:'Sector',header:'sector'},
            {key:'Market Cap',header:'marketCap'},
            {key:'Value ₹',header:'value'},
            {key:'Gain/Loss (₹)',header:'gainLoss'},
            {key:'Gain/Loss %',header:'gainLossPercent'}
        ]

        if (!workbook.SheetNames[0]) {
            return res.status(500).json({ error: 'Holdings data sheet not found' });
        }

        const sheetName = workbook.SheetNames[0]; 
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet);

        const transformedData = jsonData.map(row => {
            const transformedRow = {};
            columns.forEach(col => {
                let value = row[col.key] || 0;
                
                if ('gainLossPercent' === col.header) {
                    value = value * 100;
                    value = Number(value.toFixed(1));
                }
                if (['avgPrice', 'currentPrice', 'value', 'gainLoss'].includes(col.header)) {
                    value = Number(value.toFixed(2));
                }
                transformedRow[col.header] = value;
            });
            return transformedRow;
        });

        res.json(transformedData);
    } catch (error) {
        console.error('Error in /api/portfolio/holdings:', error.message);
        res.status(500).json({ error: 'Failed to fetch portfolio holdings' });
    }
})

app.get('/', (req, res) => {
    try {
        res.json({
            status: 'OK',
            message: 'API Working fine',
            platform: process.platform
        })
    } catch (error) {
        console.error('Error in root endpoint:', error.message);
        res.status(500).json({ error: 'Server error' });
    }
})

// Global error handler
app.use((error, req, res, next) => {
    console.error('Unhandled error:', error.message);
    res.status(500).json({ error: 'Internal server error' });
});

// Handle 404 routes
app.use((req, res) => {
    res.status(404).json({ error: 'Route not found' });
});

app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on port ${PORT}`);
})