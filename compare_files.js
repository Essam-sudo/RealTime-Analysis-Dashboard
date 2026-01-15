const XLSX = require('xlsx');

const analyze = (files) => {
    files.forEach(f => {
        try {
            console.log(`\n=== APAZLYZING: ${f} ===`);
            const wb = XLSX.readFile(`d:/RealTime Analysis Dashboard/${f}`);
            console.log(`Sheets: ${wb.SheetNames.join(', ')}`);

            const ws = wb.Sheets[wb.SheetNames[0]]; // Check first sheet
            const data = XLSX.utils.sheet_to_json(ws, { header: 1 });

            // Look for date in first few rows
            let dateFound = "No evident date";
            for (let i = 0; i < 5; i++) {
                if (data[i]) console.log(`Row ${i}:`, JSON.stringify(data[i]).substring(0, 150));
                // Simple heuristic for date string
                if (data[i]) {
                    const rowStr = JSON.stringify(data[i]);
                    if (rowStr.match(/\d{4}-\d{2}-\d{2}/) || rowStr.match(/\d{1,2}\/\d{1,2}\/\d{4}/)) {
                        dateFound = "Potential Date detected in Row " + i;
                    }
                }
            }
            console.log(`Date Check: ${dateFound}`);

            // Get some value stats
            // Assume header is row 0 or 1. Let's try to find "M2 Leads"
            const headers = data.find(r => r && r.some(c => c && c.toString().includes('M2 Leads')));
            if (headers) {
                const hIndex = data.indexOf(headers);
                const colIndex = headers.findIndex(c => c.toString().includes('M2 Leads'));
                // Sum up a reliable column
                let sum = 0;
                for (let j = hIndex + 1; j < data.length; j++) {
                    if (data[j] && data[j][colIndex]) {
                        sum += parseFloat(data[j][colIndex]) || 0;
                    }
                }
                console.log(`Total M2 Leads: ${sum}`);
            } else {
                console.log("Could not find M2 Leads column for comparison.");
            }

        } catch (e) {
            console.error(`Error reading ${f}: ${e.message}`);
        }
    });
};

analyze([
    'sales_pool_analysis_report(6).xlsx',
    'sales_pool_analysis_report(9).xlsx',
    'Jordan_Data_Coverage_Rate(1).xlsx',
    'Jordan_Data_Coverage_Rate(3).xlsx',
    'Egypt_Data_Coverage_Rate(1).xlsx' // Check this one too if it exists
]);
