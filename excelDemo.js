const ExcelJs = require('exceljs');

async function excelTest() {
    let output = { row: -1, column: -1 }
    const workbook = new ExcelJs.Workbook();
    await workbook.xlsx.readFile("C:/Users/AyBhat/Desktop/ExcelJS/exceldownloadTest.xlsx")
    const worksheet = workbook.getWorksheet('Sheet1');

    worksheet.eachRow((row, rowNumber) => {
        row.eachCell((cell, colNumber) => {
            if (cell.value === "Banana") {
                output.row = rowNumber;
                output.column = colNumber;
            }
        })
    })

    const cell = worksheet.getCell(output.row, output.column);
    cell.value = "Minion";
    await workbook.xlsx.writeFile("C:/Users/AyBhat/Desktop/ExcelJS/exceldownloadTest.xlsx")
}
excelTest();