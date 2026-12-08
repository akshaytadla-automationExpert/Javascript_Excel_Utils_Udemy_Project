const excelJs = require('exceljs');

const workbook = new excelJs.Workbook();
workbook.xlsx.readFile("C:/Users/hp/Downloads/exceldownloadTest.xlsx").then(function(){
    const worksheet = workbook.getWorksheet('Sheet1');
    worksheet.eachRow( (row, rowNumber)  => 
    {
        row.eachCell( (cell, colNumber) => {
            console.log(cell.value);
        }  )
    });
});




