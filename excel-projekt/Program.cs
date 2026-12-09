using ClosedXML.Excel;

using var workbook = new XLWorkbook();

namespace Bemenet
{
    class Beolvas
    {

    }
}

string tanarnev;
// új munkalap
var worksheet = workbook.Worksheets.Add("Tanár");

worksheet.Cell("A3").Value = "Név:";
worksheet.Cell("B3").Value = "Pityi Palkó";

worksheet.Cell("A5").Value = "Oktató neve";
worksheet.Cell("B5").Value = "Osztály és csoport";
worksheet.Cell("C5").Value = "Tantárgy";
worksheet.Cell("D5").Value = "ellátott órák száma";
worksheet.Cell("E5").Value = "Időpontja";

var filename = $"{tanarnev}.xlsx";
workbook.SaveAs(filename);