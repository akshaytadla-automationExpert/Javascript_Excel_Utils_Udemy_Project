const excelJs = require('exceljs');

async function excelTest(){
    const workbook = new excelJs.Workbook();
    await workbook.xlsx.readFile("C:/Users/hp/Downloads/exceldownloadTest.xlsx");
    const worksheet = workbook.getWorksheet('Sheet1');
    worksheet.eachRow( (row, rowNumber)  => 
    {
        row.eachCell( (cell, colNumber) => {
            if(cell.value === 'Apple'){
                console.log(rowNumber);
                console.log(colNumber);
            }
        })
    });

    const cell = worksheet.getCell(3,2);
    cell.value = "iPhone";
    await workbook.xlsx.writeFile("C:/Users/hp/Downloads/exceldownloadTest.xlsx");
    



}

excelTest();