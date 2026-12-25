using OpenExcelSdk.Tests._50_Common;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OpenExcelSdk.Tests;

[TestClass]
public class GetCellValueAsStringTests : TestBase
{
    [TestMethod]
    public void GetCellValueAsString()
    {
        ExcelProcessor proc = new ExcelProcessor();

        string filename = PathFiles + "GetCellValueAsString.xlsx";
        ExcelFile excelFile = proc.OpenExcelFile(filename);

        ExcelSheet excelSheet = proc.GetSheetAt(excelFile, 0);
        string value;

        value = proc.GetCellValueAsString(excelSheet, "B2");
        Assert.AreEqual("hello", value);

        value = proc.GetCellValueAsString(excelSheet, "B3");
        Assert.AreEqual("12", value);

        value = proc.GetCellValueAsString(excelSheet, "B4");
        Assert.AreEqual("34,56", value);

        //27/12/2026
        value = proc.GetCellValueAsString(excelSheet, "B5");
        Assert.AreEqual("27/12/2026", value);

        // 12:34:56
        value = proc.GetCellValueAsString(excelSheet, "B6");
        Assert.AreEqual("12:34:56", value);

        // 11:45
        value = proc.GetCellValueAsString(excelSheet, "B7");
        Assert.AreEqual("11:45", value);

        // 23/10/2026 12:34:00
        value = proc.GetCellValueAsString(excelSheet, "B8");
        Assert.AreEqual("23/10/2026 12:34:00", value);
    }
}
