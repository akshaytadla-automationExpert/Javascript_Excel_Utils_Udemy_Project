const excelJs = require('exceljs');

async function excelTest(){
    let output = {row:-1, column:-1};
    const workbook = new excelJs.Workbook();
    await workbook.xlsx.readFile("C:/Users/hp/Downloads/exceldownloadTest.xlsx");
    const worksheet = workbook.getWorksheet('Sheet1');
    worksheet.eachRow( (row, rowNumber)  => 
    {
        row.eachCell( (cell, colNumber) => {
            if(cell.value === 'Banana'){
                output.row = rowNumber;
                output.column = colNumber;                
            }
        })
    });

    const cell = worksheet.getCell(output.row,output.column);
    cell.value = "Republic";
    await workbook.xlsx.writeFile("C:/Users/hp/Downloads/exceldownloadTest.xlsx");
    



}

excelTest();