using System;
using System.Data;
using System.IO;
using DuckDB.NET.Data;
using ClosedXML.Excel;

class Program
{
    static void Main()
    {
        var inputPath  = @"C:\Users\kayod\Desktop\SalesProducts_TestWorkbook.xlsx";
        var outputPath = Path.Combine(
            Path.GetDirectoryName(inputPath)!,
            "SalesProducts_TestWorkbook_UPDATED.xlsx"
        );

        var llmSql = @"
SELECT
  s.OrderID,
  p.Name,
  p.Category,
  s.Qty,
  s.UnitPrice,
  s.OrderDate,
  s.Qty * s.UnitPrice AS LineTotal,
  CASE WHEN s.Qty >= 10 
       THEN (s.Qty * s.UnitPrice) * 0.95 
       ELSE s.Qty * s.UnitPrice 
  END AS LineTotalDiscounted
FROM Sales s
LEFT JOIN Products p USING (ProductID)
";

        // STEP 1: Run the SQL and get the result as a DataTable
        DataTable resultTable = new DataTable();

        using (var conn = new DuckDBConnection("Data Source=:memory:"))
        {
            conn.Open();
            using var cmd = conn.CreateCommand();

            cmd.CommandText = "INSTALL excel; LOAD excel;";
            cmd.ExecuteNonQuery();

            var escIn = inputPath.Replace("'", "''");

            cmd.CommandText = $@"
                CREATE TABLE Sales AS
                SELECT * FROM read_xlsx('{escIn}', sheet='Sales', header=true);

                CREATE TABLE Products AS
                SELECT * FROM read_xlsx('{escIn}', sheet='Products', header=true);
            ";
            cmd.ExecuteNonQuery();

            cmd.CommandText = llmSql;
            using var reader = cmd.ExecuteReader();
            resultTable.Load(reader);
        }

        // STEP 2: Copy original workbook
        File.Copy(inputPath, outputPath, overwrite: true);

        // STEP 3: Append resultTable as a new sheet with ClosedXML
        using (var wb = new XLWorkbook(outputPath))
        {
            var ws = wb.AddWorksheet("Sales_with_Discounts");
            ws.Cell(1, 1).InsertTable(resultTable, "Sales_with_Discounts", true);
            wb.Save();
        }

        Console.WriteLine($"✅ Created updated workbook: {outputPath}");
        Console.WriteLine("👉 All original sheets kept, Sales_with_Discounts added.");
    }
}
