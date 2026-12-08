const excelJs = require('exceljs');

async function excelTest(){
    const workbook = new excelJs.Workbook();
    await workbook.xlsx.readFile("C:/Users/hp/Downloads/exceldownloadTest.xlsx");
    const worksheet = workbook.getWorksheet('Sheet1');
    worksheet.eachRow( (row, rowNumber)  => 
    {
        row.eachCell( (cell, colNumber) => {
            console.log(cell.value);
        }  )
    });
}

excelTest();