const ExcelJs = require('exceljs');

const workbook = new ExcelJs.Workbook(); 
workbook.xlsx.readFile("")
const worksheet = workbook.getWorksheet('Sheet 1');
worksheet.eachRow( (row,rowNumber) =>
{
    row.eachCell( (cell,columnNumber) => {
        console.log(cell.value);
    })
})

