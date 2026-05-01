using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;
using Aspose.Words;
using System.IO;
using System.Text.RegularExpressions;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Excel;

namespace _8.SpitExcelToPdf
{
    internal class Program
    {
        static private string folderPath = @"Input";
        static private string pathOutput = @"Output";

        class RowData
        {
            public int Row { get; set; }
            public string Name { get; set; }
        }

        static void Main(string[] args)
        {
            Console.WriteLine("Start Program generate output pdf");

            Console.WriteLine($"Find file excel in folder {folderPath}");
            string[] excelFiles = Directory
                .GetFiles(folderPath, "*.xlsx")
                .Where(file => !Path.GetFileName(file).StartsWith("~$"))
                .ToArray();


            if (excelFiles.Length > 0)
            {
                foreach (string pathExcel in excelFiles)
                {
                    Console.WriteLine($"File found {pathExcel}");
                }
            }
            else
            {
                Console.WriteLine($"File not found");
                Console.WriteLine($"Enter to exit");
                Console.ReadKey();
                return;
            }


            if (excelFiles.Length > 0)
            {
                foreach (string pathExcel in excelFiles)
                {
                    Console.WriteLine($"Start process file : {pathExcel}");
                    string exeDirectory = AppDomain.CurrentDomain.BaseDirectory;
                    var excelApp = new Excel.Application();
                    var workbook = excelApp.Workbooks.Open(Path.Combine(exeDirectory, pathExcel));

                    foreach (Excel.Worksheet sheet in workbook.Sheets)
                    {
                        Console.WriteLine($"Get all full names from column E and store them in a list variable.");
                        List<RowData> allRows = new List<RowData>();
                        int row = 3;
                        while (true)
                        {
                            var cell = (Excel.Range)sheet.Cells[row, 1];
                            if (cell == null || cell.Value2 == null || string.IsNullOrWhiteSpace(cell.Text))
                            {
                                Console.WriteLine($"Exit get all full names");
                                break;
                            }
                            else
                            {
                                Console.WriteLine($"Row {row} has data.");
                                var fullName = (sheet.Cells[row, 5] as Excel.Range).Value2;
                                Console.WriteLine($"  - Full name : {fullName}");
                                Console.WriteLine($"Get full name row {row}");
                                allRows.Add(new RowData
                                {
                                    Row = row,
                                    Name = fullName.ToString().Replace("  ", " ").Trim()
                                });
                            }

                            Console.WriteLine($"Next row");
                            row++;
                        }


                        Console.WriteLine($"Start process sheet : {sheet.Name}");
                        while (allRows.Count > 0)
                        {
                            Console.WriteLine($"Hide all rows except the heading");
                            int maxRow = sheet.UsedRange.Rows.Count;
                            sheet.Range[$"{1}:{maxRow}"].EntireRow.Hidden = true;
                            ((Excel.Range)sheet.Rows[1]).Hidden = false;
                            ((Excel.Range)sheet.Rows[2]).Hidden = false;

                            Console.WriteLine($"Filter row : {allRows[0].Row}, name : {allRows[0].Name}");
                            string currentName = allRows[0].Name;
                            var group = allRows.Where(r => r.Name == currentName).ToList();

                            Console.WriteLine($"Unhide rows that the filter.");
                            foreach (var item in group)
                            {
                                Console.WriteLine($"  - Row {item.Row}");
                                ((Excel.Range)sheet.Rows[item.Row]).Hidden = false;
                            }

                            Console.WriteLine($"Specify the PDF file path");
                            string nameFolder = Path.GetFileNameWithoutExtension(pathExcel);
                            string nameSup = sheet.Range[$"C{allRows[0].Row}"].Value.Trim();
                            nameSup = char.ToUpper(nameSup[0]) + nameSup.Substring(1).ToLower();
                            string nameFile = "Mr." + nameSup;
                            nameSup = sheet.Range[$"D{allRows[0].Row}"].Value.Trim();
                            nameSup = char.ToUpper(nameSup[0]) + nameSup.Substring(1).ToLower();
                            nameFile += " " + nameSup;


                            string folderPath = Path.Combine(exeDirectory, pathOutput, nameFolder, sheet.Name, nameFile);
                            Console.WriteLine($"Path folder = {folderPath}");
                            if (!Directory.Exists(folderPath))
                            {
                                Console.WriteLine($"Create folder {folderPath}");
                                Directory.CreateDirectory(folderPath);
                            }

                            string pdfPath = Path.Combine(folderPath, $"{nameFile}.pdf");
                            Console.WriteLine($"Path pdf = {pdfPath}");

                            Console.WriteLine($"Export to pdf");
                            sheet.ExportAsFixedFormat(
                                Excel.XlFixedFormatType.xlTypePDF,
                                pdfPath,
                                Excel.XlFixedFormatQuality.xlQualityStandard,
                                IncludeDocProperties: true,
                                IgnorePrintAreas: false,
                                OpenAfterPublish: false
                            );

                            Console.WriteLine($"Export to excel");
                            string excelPath = Path.Combine(folderPath, $"{nameFile}.xlsx");
                            workbook.SaveAs(excelPath,
                                XlFileFormat.xlOpenXMLWorkbook,
                                AccessMode: XlSaveAsAccessMode.xlNoChange
                            );

                            Console.WriteLine($"Remove completed items from the list.");
                            allRows.RemoveAll(r => r.Name == currentName);

                            Console.WriteLine($"Process next row");
                        }

                    }


                    Console.WriteLine($"Close workbook and excel");
                    workbook.Close(false);
                    excelApp.Quit();
                    Marshal.ReleaseComObject(workbook);
                    Marshal.ReleaseComObject(excelApp);

                    Console.WriteLine($"Delete file excel input");
                    File.Delete(pathExcel);
                }
            }

            Console.WriteLine($"Enter to exit");
            Console.ReadKey();

        }
    }
}
