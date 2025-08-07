const express = require('express');
const cors = require('cors');

const app = express();
const PORT = 3001;


app.use(cors());
app.use(express.json());

const XLSX = require('xlsx');
const workbook = XLSX.readFile('./Data.xlsx');

const checkRequest = async (req, res, next) => {
    const clientIP = req.ip || req.connection.remoteAddress || req.socket.remoteAddress;
    const cleanIP = clientIP.replace('::ffff:', '');
    console.log(`Request form ${cleanIP} to the endPoint ${req.originalUrl}`);
    return next();
}

app.use(checkRequest)

app.get('/api/portfolio/summary',(req,res)=>{

    const columns = [
        {key:'totalValue',header:'Total Portfolio Value'},
        {key:'Total Invested Amount', header:'totalInvested'},
        {key:'Total Gain/Loss',header:'totalGainLoss'},
        {key:'Total Gain/Loss %',header:'totalGainLossPercent'},
        {key:'Diversification Score',header:'diversificationScore'},
        {key:'Risk Level',header:'riskLevel'}
    ]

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

    const sheetName2 = workbook.SheetNames[5]; 
    const worksheet2 = workbook.Sheets[sheetName2];

    const jsonData2 = XLSX.utils.sheet_to_json(worksheet2);

     summary['topPerformer']={
        'symbol':jsonData2[0]['Symbol'],
        'name':jsonData2[0]['Company Name'],
        'gainPercent':Number((jsonData2[0]['Performance']*100).toFixed(1))
    }
    summary['worstPerformer']={
        'symbol':jsonData2[1]['Symbol'],
        'name':jsonData2[1]['Company Name'],
        'gainPercent':Number((jsonData2[1]['Performance']*100).toFixed(1))
    }

    res.send(summary);

})

function returnsHelper(timeline, gap) {
    let sumPortfolio = 0, sumGold = 0, sumNifty = 0;
    let i = 0, j = gap;

    while (j < timeline.length) {
        sumPortfolio += ((timeline[j]['portfolio'] - timeline[i]['portfolio']) * 100 / timeline[i]['portfolio']);
        sumGold += ((timeline[j]['gold'] - timeline[i]['gold']) * 100 / timeline[i]['gold']);
        sumNifty += ((timeline[j]['nifty50'] - timeline[i]['nifty50']) * 100 / timeline[i]['nifty50']);
        i++;
        j++;
    }

    const count = timeline.length - gap;
    return {
        portfolio: Number((sumPortfolio / count).toFixed(1)),
        gold: Number((sumGold / count).toFixed(1)),
        nifty: Number((sumNifty / count).toFixed(1))
    };
}

app.get('/api/portfolio/performance',(req,res)=>{

    const sheetName1 = workbook.SheetNames[1]; 
    const worksheet1 = workbook.Sheets[sheetName1];

    const jsonData1 = XLSX.utils.sheet_to_json(worksheet1);

    let portfolioSum=0,goldSum=0,niftySum=0;

    const excelDateToJSDate = (serial) => {
        const utc_days = Math.floor(serial - 25569);
        const utc_value = utc_days * 86400;
        return new Date(utc_value * 1000);
    };


    const timeline = jsonData1.map(row => {
        const transformedRow = {};
        transformedRow['date']=transformedRow['date'] = excelDateToJSDate(row['Date']).toISOString().split('T')[0];        ;
        transformedRow['portfolio']=row['Portfolio Value (₹)'];
        transformedRow['nifty50']=row['Nifty 50'];
        transformedRow['gold']=row['Gold (₹/10g)'];
        return transformedRow;
    });

    //I'm calculating the rolling returns by taking all the possible invetstment and returns in the dataset and taking avg of the returns.

    const result_1_month = returnsHelper(timeline, 1);
    const result_3_month = returnsHelper(timeline, 2);
    
    const port_1 = result_1_month.portfolio;
    const gold_1 = result_1_month.gold;
    const nifty_1 = result_1_month.nifty;
    
    const port_3 = result_3_month.portfolio;
    const gold_3 = result_3_month.gold;
    const nifty_3 = result_3_month.nifty;

    //for a year
    const port_y=Number((jsonData1[11]['Portfolio Return %']*100).toFixed(1));
    const gold_y=Number((jsonData1[11]['Gold Return %']*100).toFixed(1));
    const nifty_y=Number((jsonData1[11]['Nifty 50 Return %']*100).toFixed(1));

    res.json({
        "timeline":timeline,
        "returns":{
            "portfolio":{
                "1month":port_1,
                "3months":port_3,
                "1year": port_y
            },
            "nifty50":{
                "1month":nifty_1,
                "3months":nifty_3,
                "1year": nifty_y
            },
            "gold":{
                "1month":gold_1,
                "3months":gold_3,
                "1year": gold_y
            }
        }
    });
})

function transformHelper(sheet, keyColumn) {
    const jsonData = XLSX.utils.sheet_to_json(sheet);

    return jsonData.map(row => {
        return {
            [row[keyColumn]]: {
                value: row['Value (₹)'],
                percentage: Number((row['Percentage'] * 100).toFixed(1))
            }
        };
    });
}


app.get('/api/portfolio/allocation',(req,res)=>{

    const sheetName1 = workbook.SheetNames[3]; 
    const worksheet1 = workbook.Sheets[sheetName1];


    const sheetName2 = workbook.SheetNames[4]; 
    const worksheet2 = workbook.Sheets[sheetName2];

    const transformedData1 = transformHelper(worksheet1, 'Sector');
    const transformedData2 = transformHelper(worksheet2, 'Market Cap');

    res.json({
        "BySector":transformedData1,
        "byMarketCap":transformedData2
    });
})



app.get('/api/portfolio/holdings',(req,res)=>{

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
    const sheetName = workbook.SheetNames[0]; 
    const worksheet = workbook.Sheets[sheetName];

    const jsonData = XLSX.utils.sheet_to_json(worksheet);

    const transformedData = jsonData.map(row => {
        const transformedRow = {};
        columns.forEach(col => {
            transformedRow[col.header] = row[col.key];
            let value = row[col.key];
            if('gainLossPercent'===col.header)
            {
                value=value*100;
                value = Number(value.toFixed(1));
            }
            if (['avgPrice', 'currentPrice', 'value', 'gainLoss'].includes(col.header)) {
                value = Number(value.toFixed(2));
            }
            transformedRow[col.header] = value;
        });
        return transformedRow;
    });

    res.send(transformedData);
})

app.get('/',(req,res)=>{
    res.json({
        status:'OK',
        message:'API Working fine',
        platform:process.platform
    })
})

app.listen(PORT,'0.0.0.0',()=>{

    console.log(`Server running on port ${PORT}`);
})